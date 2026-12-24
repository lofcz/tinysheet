/**
 * Undo/redo history.
 *
 * Every state change goes through {@link produceWithHistory}: the recipe runs
 * on an immer draft of the whole context and the patches touching the
 * workbook (`luckysheetfile`) become one undo step. Undo and redo apply the
 * recorded (inverse) patches, then {@link syncContextAfterHistory} copies the
 * sheet state that the context mirrors (`ctx.config`, filters, images) back
 * from the restored sheet and the formula cache / dependency graph is
 * refreshed.
 *
 * Steps recorded inside {@link withUndoGroup} share a group id and are undone
 * and redone together, so multi-step operations (insert rows then paste, a
 * dialog applying several changes, ...) are a single Ctrl+Z.
 */
import _ from "lodash";
import produce, {
  applyPatches,
  enablePatches,
  Patch,
  produceWithPatches,
} from "immer";
import { getFlowdata } from "../context";
import type { Context } from "../context";
import type {
  CellMatrix,
  CellWithRowAndCol,
  GlobalCache,
  History,
  Sheet,
} from "../types";
import { getSheetIndex } from "../utils";
import {
  filterPatch,
  inverseRowColOptions,
  PatchOptions,
} from "../utils/patch";
import { createFilterOptions } from "./filter";
import { endCopiedRange } from "./copiedRange";
import {
  DataSession,
  prepareChunkedSheets,
  publicDataPatches,
  reconcileChunkedSheets,
  runDataSession,
} from "./rowStore";
import { latestRow } from "./rowWrites";
import { invalidateSpillAnchors } from "./spillIndex";
import { deferRecalculation, getCalcMode } from "./calculation";
import { expandCellData } from "./sheetLoad";
import { peekCell } from "./dependencyGraph";
import { hasPendingRecalc, recalcEpoch } from "./recalcScheduler";
import { execFunctionGroup, groupValuesRefresh } from "./formula";

enablePatches();
export type HistoryOptions = PatchOptions & {
  /** apply the change without recording an undo step */
  noHistory?: boolean;
  /** log the raw patches to the console */
  logPatch?: boolean;
};

/**
 * Runs `recipe` on a draft of `ctx` in a data session, so chunked sheet
 * matrices (rowStore.ts) resolve to the draft, and returns the result with
 * every changed sheet's matrix view brought up to date, and the patches and
 * inverse patches with public paths.
 */
function produceInSessionWithPatches(
  base: Context,
  recipe: (draft: Context) => void
): [Context, Patch[], Patch[]] {
  const ctx = prepareChunkedSheets(base);
  const session = new DataSession(null);
  const [produced, patches, inversePatches] = produceWithPatches(
    ctx,
    (draft: Context) => {
      session.root = draft;
      runDataSession(session, () => {
        recipe(draft);
      });
    }
  );
  const result = reconcileChunkedSheets(ctx, produced, session);
  return [
    result,
    publicDataPatches(patches, ctx, result, true),
    publicDataPatches(inversePatches, ctx, result, false),
  ];
}

/** Like produceInSessionWithPatches, without the patches. */
function produceInSession(
  base: Context,
  recipe: (draft: Context) => void
): Context {
  const ctx = prepareChunkedSheets(base);
  const session = new DataSession(null);
  const produced = produce(ctx, (draft: Context) => {
    session.root = draft;
    runDataSession(session, () => {
      recipe(draft);
    });
  });
  return reconcileChunkedSheets(ctx, produced, session);
}

function produceNoPatches(ctx: Context, recipe: (draft: Context) => void) {
  return produceInSession(ctx, recipe);
}

/**
 * `immer.produce` for contexts: use it (rather than immer directly) for any
 * update of a context, so the cells of chunked (large) sheets can be edited
 * (see rowStore.ts).
 */
export function produceContext(
  ctx: Context,
  recipe: (draft: Context) => void
): Context {
  return produceInSession(ctx, recipe);
}

type RowPatches = Map<number, Map<number, Patch[]>>;

/**
 * Takes the patches that only replace a row, put other cells in it, or make
 * it longer or shorter, out of `patches`, by sheet and row. immer walks from
 * the root of the state for every patch, which for a sorted long list or an
 * inserted column takes many seconds.
 */
function splitRowPatches(patches: Patch[]) {
  const rows: RowPatches = new Map();
  // where other patches change the rows, or the inside of a cell
  const sheets = new Set<unknown>();
  const inside = new Set<string>();
  const replaced = new Set<string>();
  const changed = new Set<string>();
  let sheetsMove = false;
  const isRow = ({ op, path, value }: Patch) =>
    path.length === 4 &&
    path[2] === "data" &&
    typeof path[3] === "number" &&
    op === "replace" &&
    Array.isArray(value) &&
    Object.isFrozen(value);
  const isOfRow = (patch: Patch) => {
    const { op, path, value } = patch;
    if (path[0] !== "luckysheetfile") return false;
    if (path.length !== 5 || path[2] !== "data") return isRow(patch);
    if (path[4] === "length") return op === "replace";
    return (
      typeof path[4] === "number" &&
      op !== "remove" &&
      (value === null || Object.isFrozen(value))
    );
  };
  const rowKey = ({ path }: Patch) => `${path[1]},${path[3]}`;
  patches.forEach((patch) => {
    const { path } = patch;
    if (path[0] !== "luckysheetfile") return;
    if (isOfRow(patch)) {
      // a row replaced and changed: in the order of the patches
      const key = rowKey(patch);
      if (replaced.has(key)) inside.add(key);
      if (isRow(patch)) {
        if (changed.has(key)) inside.add(key);
        replaced.add(key);
      } else changed.add(key);
    } else if (path.length < 3) sheetsMove = true;
    else if (path[2] === "data" && path.length < 5) sheets.add(path[1]);
    else if (path[2] === "data") inside.add(rowKey(patch));
  });
  if (sheetsMove) return { rows, rest: patches };
  const rest = patches.filter((patch) => {
    const [, index, , r] = patch.path as number[];
    if (!isOfRow(patch) || sheets.has(index) || inside.has(rowKey(patch))) {
      return true;
    }
    let ofSheet = rows.get(index);
    if (!ofSheet) rows.set(index, (ofSheet = new Map()));
    const ofRow = ofSheet.get(r);
    if (ofRow) ofRow.push(patch);
    else ofSheet.set(r, [patch]);
    return false;
  });
  return { rows, rest };
}

function patchRow(from: CellMatrix[number], patches: Patch[]) {
  let row = [...from];
  patches.forEach(({ op, path, value }) => {
    const c = path[4] as number;
    if (path.length === 4) row = value;
    else if (path[4] === "length") row.length = value;
    else if (op === "add") row.splice(c, 0, value);
    else row[c] = value;
  });
  return row;
}

/**
 * `immer.applyPatches` for contexts: applies patches with public paths
 * (`["luckysheetfile", i, "data", r, c]`), to chunked sheets too.
 */
export function applyContextPatches(ctx: Context, patches: Patch[]): Context {
  if (patches.length === 0) return ctx;
  const { rows, rest } = splitRowPatches(patches);
  return produceInSession(ctx, (draft) => {
    applyPatches(draft, rest);
    rows.forEach((ofSheet, index) => {
      const data = draft.luckysheetfile[index].data!;
      ofSheet.forEach((ofRow, r) => {
        data[r] = patchRow(latestRow(data, r)!, ofRow);
      });
    });
  });
}

type HistoryHost = GlobalCache | Pick<Context, "getRefs">;

function cacheOf(host: HistoryHost): GlobalCache | undefined {
  if ((host as GlobalCache).undoList) return host as GlobalCache;
  const refs = (host as Pick<Context, "getRefs">).getRefs?.();
  return refs?.globalCache;
}

let nextGroupId = 1;

/**
 * Imperative form of {@link withUndoGroup}: starts (or joins) an undo group
 * and returns the function that ends it. Every begin must be paired with
 * exactly one call of the returned function.
 */
export function beginUndoGroup(host: HistoryHost): () => void {
  const cache = cacheOf(host);
  if (!cache) return () => {};
  if (!cache.undoGroup) {
    cache.undoGroup = { id: nextGroupId, depth: 0 };
    nextGroupId += 1;
  }
  const group = cache.undoGroup;
  group.depth += 1;
  let ended = false;
  return () => {
    if (ended) return;
    ended = true;
    group.depth -= 1;
    if (group.depth <= 0 && cache.undoGroup === group) {
      cache.undoGroup = undefined;
    }
  };
}

/**
 * Runs `fn` so that every undo step recorded while it runs (including the
 * steps of `setContext` calls it makes, even though React applies them
 * later) is undone and redone as one step. Groups nest: the outermost group
 * wins. Accepts the context (or the draft inside a recipe) or the global
 * cache.
 */
export function withUndoGroup<T>(host: HistoryHost, fn: () => T): T {
  const end = beginUndoGroup(host);
  try {
    return fn();
  } finally {
    end();
  }
}

/** Id of the undo group being recorded, if any (see {@link withUndoGroup}). */
export function currentUndoGroup(host: HistoryHost): number | undefined {
  return cacheOf(host)?.undoGroup?.id;
}

function dataToCelldata(data: CellMatrix | undefined) {
  const cellData: CellWithRowAndCol[] = [];
  if (!data) return cellData;
  for (let row = 0; row < data.length; row += 1) {
    for (let col = 0; col < data[row]?.length; col += 1) {
      if (data[row][col] != null) {
        cellData.push({ r: row, c: col, v: data[row][col] });
      }
    }
  }
  return cellData;
}

/** A deep copy of a sheet with its cells as `celldata` (no `data`). */
function sheetWithCelldata(sheet: Sheet): Sheet {
  const { data, ...rest } = sheet;
  const value = _.cloneDeep(rest) as Sheet;
  // (a sheet that was not shown yet has its cells in `celldata` only)
  if (data?.length) {
    value.celldata = _.cloneDeep(dataToCelldata(data));
    value.row = data.length;
    value.column = data[0].length;
  }
  return value;
}

const isSheetPatch = ({ path }: Patch) =>
  path[0] === "luckysheetfile" && typeof path[1] === "number";

/** The sheets a step added: their places and ids. */
function addedSheets({ patches }: History) {
  return patches
    .filter((p) => p.op === "add" && p.path.length === 2 && isSheetPatch(p))
    .map((p) => ({ index: p.path[1] as number, id: p.value?.id as string }));
}

/** Where the sheet at `index` after a step was before it; null: nowhere. */
function indexBefore(step: History, index: number) {
  const deleted = step.options?.deletedSheet?.index;
  if (deleted != null) return index >= deleted ? index + 1 : index;
  const added = addedSheets(step);
  if (added.some((sheet) => sheet.index === index)) return null;
  return index - added.filter((sheet) => sheet.index < index).length;
}

/** Where the sheet at `index` before a step was after it; null: nowhere. */
function indexAfter(step: History, index: number) {
  const deleted = step.options?.deletedSheet?.index;
  if (deleted === index) return null;
  if (deleted != null) return index > deleted ? index - 1 : index;
  return addedSheets(step).reduce(
    (at, sheet) => (sheet.index <= at ? at + 1 : at),
    index
  );
}

/** Patches for the workbook without the sheet `id`, which was at `index`. */
function patchesWithoutSheet(patches: Patch[], index: number, id: string) {
  return patches.flatMap((p): Patch[] => {
    if (p.path[0] !== "luckysheetfile") return [p];
    if (p.path.length === 1 && Array.isArray(p.value)) {
      return [{ ...p, value: p.value.filter((s: Sheet) => s.id !== id) }];
    }
    if (p.path[1] === "length") return [{ ...p, value: p.value - 1 }];
    const at = p.path[1] as number;
    if (at === index) return [];
    if (at < index) return [p];
    return [{ ...p, path: ["luckysheetfile", at - 1, ...p.path.slice(2)] }];
  });
}

/**
 * The steps of `list` (the last one is the next to be undone or redone)
 * without a sheet that is gone, now at `index`.
 */
function stepsWithoutSheet(
  list: History[],
  type: "undo" | "redo",
  index: number,
  id: string
) {
  let now: number | null = index;
  const kept: History[] = [];
  for (let i = list.length - 1; i >= 0; i -= 1) {
    const step = list[i];
    if (now == null) {
      kept.push(step);
      continue;
    }
    const other: number | null =
      type === "undo" ? indexBefore(step, now) : indexAfter(step, now);
    // the step added or deleted this sheet itself
    if (other != null) {
      const [before, after] = type === "undo" ? [other, now] : [now, other];
      const deleted = step.options?.deletedSheet;
      step.patches = patchesWithoutSheet(step.patches, before, id);
      if (!deleted) {
        step.inversePatches = patchesWithoutSheet(
          step.inversePatches,
          after,
          id
        );
      } else if (deleted.index! > before) {
        step.options = {
          ...step.options,
          deletedSheet: { ...deleted, index: deleted.index! - 1 },
        };
      }
      if (step.patches.length > 0 || step.inversePatches.length > 0) {
        kept.push(step);
      }
    }
    now = other;
  }
  return kept.reverse();
}

/**
 * Takes sheets that no longer exist (deleted by a collaborator) out of the
 * undo and redo steps and re-indexes the others.
 */
export function pruneHistoryForRemovedSheets(
  cache: GlobalCache,
  before: Context,
  after: Context
) {
  const left = new Set(after.luckysheetfile.map((sheet) => sheet.id));
  for (let i = before.luckysheetfile.length - 1; i >= 0; i -= 1) {
    const id = before.luckysheetfile[i].id!;
    if (left.has(id)) continue;
    cache.undoList = stepsWithoutSheet(cache.undoList, "undo", i, id);
    cache.redoList = stepsWithoutSheet(cache.redoList, "redo", i, id);
  }
}

/** What deleting a sheet changed in another one. */
type SheetChange = {
  id: string;
  path: (string | number)[];
  before: unknown;
  after: unknown;
};

/** What the deletion of a sheet changed in the others (their references). */
const deletionChanges = new WeakMap<History, SheetChange[]>();

/** The matrix of a sheet whose cells are still in `celldata`. */
const sheetCells = (ctx: Context, sheet: Sheet) =>
  expandCellData(sheet, ctx.defaultrowNum || 1, ctx.defaultcolumnNum || 1);

function changesOfOtherSheets(before: Context, after: Context) {
  const out: SheetChange[] = [];
  after.luckysheetfile.forEach((sheet) => {
    const old = before.luckysheetfile.find((s) => s.id === sheet.id);
    if (!old || old === sheet) return;
    const note = (path: SheetChange["path"], a: unknown, b: unknown) => {
      if (a !== b) out.push({ id: sheet.id!, path, before: a, after: b });
    };
    const to = sheet.data;
    // opened by the step: its cells were the same in `celldata`
    const opened = !old.data?.length && !!old.celldata && !!to?.length;
    const from = opened ? sheetCells(before, old) : old.data;
    if (from?.length && from !== to && from.length === to?.length) {
      for (let r = 0; r < from.length; r += 1) {
        const row = from[r];
        const next = to[r];
        if (row === next) continue;
        for (let c = 0; c < next.length; c += 1) {
          if (!opened || !_.isEqual(row[c] ?? null, next[c] ?? null)) {
            note(["data", r, c], row[c], next[c]);
          }
        }
      }
    } else note(["data"], from, to);
    _.union(Object.keys(old), Object.keys(sheet)).forEach((key) => {
      // (the order of the sheets is set as they are now)
      if (["data", "order", "luckysheet_select_save"].includes(key)) return;
      if (opened && key === "celldata") return;
      note([key], old[key as keyof Sheet], sheet[key as keyof Sheet]);
    });
  });
  return out;
}

function patchesOfChanges(
  ctx: Context,
  changes: SheetChange[] | undefined,
  side: "before" | "after"
) {
  return (changes ?? []).flatMap((change): Patch[] => {
    const index = getSheetIndex(ctx, change.id);
    if (index == null) return [];
    // the sheet has been shown since: its cells are in `data`
    if (change.path[0] === "celldata" && ctx.luckysheetfile[index].data?.length)
      return [];
    const path = ["luckysheetfile", index, ...change.path];
    const value = change[side];
    return [
      value === undefined
        ? { op: "remove", path }
        : { op: "replace", path, value },
    ];
  });
}

/** Moves the sheets from `order` on by `by`, but for the sheet `id`. */
function reorderPatches(
  ctx: Context,
  id: string,
  order: number,
  by: 1 | -1
): Patch[] {
  return ctx.luckysheetfile.flatMap((sheet, index): Patch[] =>
    sheet.id !== id && (sheet.order as number) >= order
      ? [
          {
            op: "replace",
            path: ["luckysheetfile", index, "order"],
            value: (sheet.order as number) + by,
          },
        ]
      : []
  );
}

function removeSheetPatches(ctx: Context, ids: string[]): Patch[] {
  return ids
    .map((id) => getSheetIndex(ctx, id))
    .filter((index): index is number => index != null)
    .sort((a, b) => b - a)
    .map((index) => ({ op: "remove", path: ["luckysheetfile", index] }));
}

/** The matrices of sheets that came back as `celldata` and are written to. */
function loadPatchedSheets(ctx: Context, patches: Patch[]) {
  const indexes = _.uniq(
    patches
      .filter((p) => p.path[2] === "data" && p.path.length > 3)
      .map((p) => p.path[1] as number)
  ).filter((index) => {
    const sheet = ctx.luckysheetfile[index];
    return sheet != null && !sheet.data?.length;
  });
  if (indexes.length === 0) return ctx;
  return produceInSession(ctx, (draft) => {
    indexes.forEach((index) => {
      const sheet = draft.luckysheetfile[index];
      sheet.data = sheetCells(ctx, sheet);
      delete sheet.celldata;
    });
  });
}

/**
 * `ctx.config` is a working copy of the current sheet's `config` and code
 * often assigns one draft to both (`sheet.config = cfg; ctx.config = cfg`).
 * Immer then records the changes under whichever path it finalizes first; if
 * that is `config`, the workbook patches miss them. Re-target those patches
 * to the sheet so the change is undoable.
 */
function recoverSharedConfigPatches(
  before: Context,
  result: Context,
  filteredPatches: Patch[],
  filteredInversePatches: Patch[]
) {
  const idx = getSheetIndex(result, result.currentSheetId);
  if (idx == null) return;
  const sheetId = result.luckysheetfile[idx]?.id;
  const beforeIdx = getSheetIndex(before, sheetId as string);
  if (beforeIdx == null) return;
  const oldConfig = before.luckysheetfile[beforeIdx]?.config;
  const newConfig = result.luckysheetfile[idx]?.config;
  // unchanged, or not shared with ctx.config (then immer saw it directly)
  if (oldConfig === newConfig || result.config !== newConfig) return;
  const isSheetConfig = (p: Patch) =>
    p.path[0] === "luckysheetfile" &&
    p.path[1] === idx &&
    p.path[2] === "config";
  if (filteredPatches.some(isSheetConfig)) return;
  filteredPatches.push({
    op: "replace",
    path: ["luckysheetfile", idx, "config"],
    value: newConfig,
  });
  filteredInversePatches.push({
    op: "replace",
    path: ["luckysheetfile", idx, "config"],
    value: oldConfig,
  });
}

export type HistoryStepResult = {
  context: Context;
  /** undo steps applied, with the patches/options to broadcast */
  applied: { history: History; patches: Patch[]; options?: PatchOptions }[];
};

/** Steps whose recalculation was time-sliced (see recalcScheduler.ts). */
const slicedSteps = new WeakSet<History>();

/**
 * The step's patches hold only the part of its recalculation that ran in
 * the update itself (the rest ran later, outside of the history), or another
 * recalculation is still queued: recalculate what depends on the cells the
 * undo/redo restored, so formula values match their inputs again. With manual
 * calculation the values are as old as the step: they wait for F9.
 */
function recalcAfterHistory(
  ctx: Context,
  history: History,
  patches: Patch[],
  applied: HistoryStepResult["applied"]
): Context {
  const isManual = getCalcMode(ctx) === "manual";
  if (!slicedSteps.has(history) && !hasPendingRecalc(ctx) && !isManual) {
    return ctx;
  }
  const cells: { r: number; c: number; i: string }[] = [];
  let everything = false;
  patches.forEach(({ path, value }) => {
    if (path[0] !== "luckysheetfile" || path[2] !== "data") return;
    const id = ctx.luckysheetfile[path[1] as number]?.id;
    if (id == null) return;
    if (typeof path[3] !== "number") {
      everything = true;
    } else if (typeof path[4] === "number") {
      if (isManual && path.length > 5 && path[5] !== "v" && path[5] !== "f") {
        return;
      }
      cells.push({ r: path[3], c: path[4], i: id });
    } else {
      const n = Array.isArray(value) ? value.length : 0;
      for (let c = 0; c < n; c += 1) cells.push({ r: path[3], c, i: id });
    }
  });
  if (!everything && cells.length === 0) return ctx;
  if (isManual) {
    return produceNoPatches(ctx, (draft) =>
      deferRecalculation(
        draft,
        cells.map(({ r, c, i }) => ({ r, c, id: i })),
        // an old result of a formula is calculated again as well
        everything ||
          cells.some(
            ({ r, c, i }) => peekCell(getFlowdata(draft, i), r, c)?.f != null
          )
      )
    );
  }
  const [next, recalcPatches] = produceInSessionWithPatches(ctx, (draft) => {
    if (!draft.groupValuesRefreshData) draft.groupValuesRefreshData = [];
    const fc = draft.formulaCache;
    fc.execFunctionExist = everything
      ? undefined
      : _.uniqBy(cells, (x) => `${x.r}_${x.c}_${x.i}`);
    execFunctionGroup(
      draft,
      null as any,
      null as any,
      null,
      draft.currentSheetId,
      undefined,
      everything
    );
    groupValuesRefresh(draft);
    fc.execFunctionGlobalData = null;
  });
  const workbookPatches = filterPatch(recalcPatches);
  if (workbookPatches.length > 0) {
    applied.push({ history, patches: workbookPatches });
  }
  return next;
}

/** Keeps the sheet a step deletes, as it is in `ctx`, to bring it back. */
function noteDeletedSheet(ctx: Context, step: History, index: number) {
  const sheet = ctx.luckysheetfile[index];
  const value = sheetWithCelldata(sheet);
  value.status = 0;
  step.options = {
    ...step.options,
    deletedSheet: { id: sheet.id!, index, value },
  };
  step.inversePatches = [{ op: "add", path: ["luckysheetfile", index], value }];
}

export type ProduceResult = {
  result: Context;
  /** the recorded undo step, when the change was recorded */
  recorded?: History;
  /** raw immer patches of the change */
  patches: Patch[];
};

/**
 * Applies `recipe` to `ctx` and records the workbook changes it made as one
 * undo step in `cache` (clearing the redo list). `group` tags the step (see
 * {@link withUndoGroup}); by default the group active in `cache` is used.
 */
export function produceWithHistory(
  ctx: Context,
  recipe: (draft: Context) => void,
  options: HistoryOptions,
  cache: GlobalCache,
  group: number | undefined = cache.undoGroup?.id
): ProduceResult {
  const epoch = recalcEpoch();
  const [result, patches, inversePatches] = produceInSessionWithPatches(
    ctx,
    recipe
  );
  // the update queued part of its recalculation (time slicing)
  const sliced = recalcEpoch() !== epoch;
  if (patches.length === 0 || options.noHistory) {
    if (result.luckysheetfile?.length < ctx.luckysheetfile?.length) {
      pruneHistoryForRemovedSheets(cache, ctx, result);
    }
    return { result, patches };
  }
  if (options.logPatch) {
    // eslint-disable-next-line no-console
    console.info("patch", patches);
  }
  const filteredPatches = filterPatch(patches);
  const filteredInversePatches = filterPatch(inversePatches);
  recoverSharedConfigPatches(
    ctx,
    result,
    filteredPatches,
    filteredInversePatches
  );
  if (filteredInversePatches.length === 0) return { result, patches };

  options.id = ctx.currentSheetId;
  if (options.addSheetOp) {
    options.addSheet = {
      id: result.luckysheetfile[result.luckysheetfile.length - 1]?.id,
    };
  }
  const recorded: History = {
    patches: filteredPatches,
    inversePatches: filteredInversePatches,
    options,
  };
  if (group != null) recorded.group = group;
  if (sliced) slicedSteps.add(recorded);
  if (options.deleteSheetOp) {
    const { id } = options.deleteSheetOp;
    const index = getSheetIndex(ctx, id);
    if (index != null && getSheetIndex(result, id) == null) {
      noteDeletedSheet(ctx, recorded, index);
      deletionChanges.set(recorded, changesOfOtherSheets(ctx, result));
    }
  }
  cache.undoList.push(recorded);
  cache.redoList = [];
  return { result, recorded, patches };
}

/** Sheet indexes (in `luckysheetfile`) touched by `patches`, per field. */
function touchedSheetFields(patches: Patch[]) {
  const touched = new Map<number, Set<string>>();
  let structural = false;
  patches.forEach((p) => {
    if (p.path[0] !== "luckysheetfile") return;
    if (p.path.length <= 2) {
      structural = true;
      return;
    }
    const idx = p.path[1] as number;
    if (!touched.has(idx)) touched.set(idx, new Set());
    touched.get(idx)!.add(String(p.path[2]));
  });
  return { touched, structural };
}

/**
 * After undo/redo: copies the sheet state that the context keeps a working
 * copy of (config, filter, images) from the current sheet, and makes sure
 * the current sheet still exists.
 */
export function syncContextAfterHistory(
  ctx: Context,
  patches: Patch[],
  full = false
) {
  if (
    getSheetIndex(ctx, ctx.currentSheetId) == null &&
    ctx.luckysheetfile.length > 0
  ) {
    const visible = _.sortBy(
      ctx.luckysheetfile.filter((s) => s.hide !== 1),
      (s) => s.order ?? 0
    );
    ctx.currentSheetId = (visible[0] ?? ctx.luckysheetfile[0]).id!;
  }
  const index = getSheetIndex(ctx, ctx.currentSheetId);
  if (index == null) return;
  const sheet = ctx.luckysheetfile[index];
  const { touched, structural } = touchedSheetFields(patches);
  const fields = touched.get(index);
  if (!full && !structural && !fields) return;
  const has = (f: string) => full || structural || !!fields?.has(f);
  if (has("config")) ctx.config = sheet.config ?? {};
  if (has("images")) ctx.insertedImgs = sheet.images;
  if (has("filter") || has("filter_select")) {
    ctx.luckysheet_filter_save = sheet.filter_select;
    ctx.filter = sheet.filter || {};
    try {
      createFilterOptions(ctx, sheet.filter_select, undefined, sheet.filter);
    } catch (e) {
      // geometry not ready (e.g. headless): the UI re-creates it
      ctx.filterOptions = undefined;
    }
  }
}

/**
 * When undo or redo removed or hid the active sheet (an added, unhidden or
 * hidden sheet), the sheet that was active when the change was made is shown
 * again, or else the first visible sheet.
 */
function keepShownSheet(ctx: Context, history: History) {
  const index = getSheetIndex(ctx, ctx.currentSheetId);
  if (index != null && ctx.luckysheetfile[index].hide !== 1) return;
  const visible = (i: number | null | undefined): i is number =>
    i != null && ctx.luckysheetfile[i].hide !== 1;
  let next: number | null | undefined = getSheetIndex(
    ctx,
    history.options?.id ?? ""
  );
  if (!visible(next)) {
    const first = _.sortBy(
      ctx.luckysheetfile.filter((s) => s.hide !== 1),
      (s) => Number(s.order ?? 0)
    )[0];
    next = first ? getSheetIndex(ctx, first.id!) : undefined;
  }
  if (!visible(next)) return;
  const sheet = ctx.luckysheetfile[next];
  ctx.currentSheetId = sheet.id!;
  ctx.zoomRatio = sheet.zoomRatio || 1;
}

/**
 * Like Excel, undo and redo show the sheet the change was made on. Returns
 * true when the current sheet changed.
 */
function showHistorySheet(ctx: Context, history: History, patches: Patch[]) {
  const o = history.options;
  const id = o?.id;
  if (!id || id === ctx.currentSheetId || o?.addSheetOp || o?.deleteSheetOp)
    return false;
  const index = getSheetIndex(ctx, id);
  if (index == null || ctx.luckysheetfile[index].hide === 1) return false;
  if (!touchedSheetFields(patches).touched.has(index)) return false;
  if (ctx.sheetScrollRecord) {
    ctx.sheetScrollRecord[ctx.currentSheetId] = {
      scrollLeft: ctx.scrollLeft,
      scrollTop: ctx.scrollTop,
      luckysheet_select_status: ctx.luckysheet_select_status,
      luckysheet_select_save: ctx.luckysheet_select_save,
      luckysheet_selection_range: ctx.luckysheet_selection_range,
    };
  }
  ctx.dataVerificationDropDownList = false;
  ctx.currentSheetId = id;
  ctx.zoomRatio = ctx.luckysheetfile[index].zoomRatio || 1;
  return true;
}

function refreshFormulaCache(
  ctx: Context,
  history: History,
  type: "undo" | "redo",
  options: PatchOptions | undefined
) {
  // restored cells may hold spill anchors the anchor index does not know
  invalidateSpillAnchors(ctx);
  if (
    options?.deleteRowColOp ||
    options?.insertRowColOp ||
    options?.restoreDeletedCells ||
    history.options?.deleteRowColOp ||
    history.options?.insertRowColOp
  ) {
    ctx.formulaCache.formulaCellInfoMap = null;
  } else {
    ctx.formulaCache.updateFormulaCache(ctx, history, type);
  }
}

/**
 * Removes the last step (and the steps of its group) from `list`, most
 * recent first.
 */
export function popHistoryGroup(list: History[]): History[] {
  const top = list.pop();
  if (!top) return [];
  const steps = [top];
  if (top.group != null) {
    while (list.length > 0 && list[list.length - 1].group === top.group) {
      steps.push(list.pop()!);
    }
  }
  return steps;
}

/** Undo and Redo end a copy or cut (Excel): its cells may be others now. */
function endCopy(draft: Context) {
  if (draft.luckysheet_copy_save || draft.luckysheet_paste_iscut) {
    endCopiedRange(draft);
    // the Format Painter paints what was copied
    draft.luckysheetPaintModelOn = false;
    draft.luckysheetPaintSingle = false;
  }
}

/**
 * Applies the inverse patches of `steps` (most recent first, as returned by
 * {@link popHistoryGroup}) without touching the undo/redo lists.
 */
export function applyUndoSteps(
  ctx: Context,
  steps: History[]
): HistoryStepResult {
  let context = ctx;
  const applied: HistoryStepResult["applied"] = [];
  // most recent first
  steps.forEach((history) => {
    const before = context;
    let inverse = history.inversePatches;
    // what only this workbook has to do: collaborators delete sheets by id
    let own: Patch[] = [];
    let restored: Patch[] = [];
    const deleted = history.options?.deletedSheet;
    if (deleted) {
      // the deleted sheet comes back to its place in the list, which the
      // steps before it refer to
      const index = Math.min(deleted.index!, before.luckysheetfile.length);
      inverse = [{ ...inverse[0], path: ["luckysheetfile", index] }];
      context = applyContextPatches(context, inverse);
      const order = deleted.value?.order as number;
      const reorder = reorderPatches(context, deleted.id!, order, 1);
      restored = patchesOfChanges(
        context,
        deletionChanges.get(history),
        "before"
      );
      // the other sheet may have been deleted and brought back since
      context = loadPatchedSheets(context, restored);
      context = applyContextPatches(context, [...reorder, ...restored]);
      inverse = [...inverse, ...reorder];
    } else {
      const added = addedSheets(history).map(({ id }) => id);
      if (added.length > 0) {
        // others may have added sheets since
        inverse = inverse.filter(({ path }) => path[1] !== "length");
        own = removeSheetPatches(before, added);
      }
      context = loadPatchedSheets(context, inverse);
      context = applyContextPatches(context, [...inverse, ...own]);
    }
    const all = [...inverse, ...restored, ...own];
    const inversedOptions = inverseRowColOptions(history.options);
    if (inversedOptions?.insertRowColOp) {
      inversedOptions.restoreDeletedCells = true;
    }
    if (history.options?.addSheetOp && inversedOptions) {
      const index = getSheetIndex(before, history.options.addSheet!.id!);
      if (index != null) {
        const value = sheetWithCelldata(before.luckysheetfile[index]);
        inversedOptions.addSheet = {
          id: history.options.addSheet!.id,
          index,
          value,
        };
      }
    }
    context = produceNoPatches(context, (draft) => {
      keepShownSheet(draft, history);
      endCopy(draft);
      const switched = showHistorySheet(draft, history, all);
      syncContextAfterHistory(draft, all, switched);
    });
    refreshFormulaCache(
      context,
      { ...history, inversePatches: all },
      "undo",
      inversedOptions
    );
    applied.push({
      history,
      patches: inverse,
      options: inversedOptions,
    });
    if (restored.length > 0) applied.push({ history, patches: restored });
    context = recalcAfterHistory(context, history, all, applied);
  });
  return { context, applied };
}

/**
 * Undoes the last undo step (or group of steps) in `cache`, moving it to the
 * redo list. Returns null when there is nothing to undo.
 */
export function undoHistory(
  ctx: Context,
  cache: GlobalCache
): HistoryStepResult | null {
  const steps = popHistoryGroup(cache.undoList);
  if (steps.length === 0) return null;
  cache.redoList.push(...steps);
  return applyUndoSteps(ctx, steps);
}

/**
 * Re-applies the patches of `steps` (oldest first, as returned by
 * {@link popHistoryGroup} on the redo list) without touching the lists.
 */
export function applyRedoSteps(
  ctx: Context,
  steps: History[]
): HistoryStepResult {
  let context = ctx;
  const applied: HistoryStepResult["applied"] = [];
  steps.forEach((history) => {
    let { patches } = history;
    const id = history.options?.deletedSheet?.id;
    if (id != null) {
      const index = getSheetIndex(context, id);
      if (index == null) return;
      noteDeletedSheet(context, history, index);
      patches = [
        ...patchesOfChanges(context, deletionChanges.get(history), "after"),
        ...reorderPatches(
          context,
          id,
          context.luckysheetfile[index].order as number,
          -1
        ),
        ...removeSheetPatches(context, [id]),
      ];
    }
    context = loadPatchedSheets(context, patches);
    context = applyContextPatches(context, patches);
    context = produceNoPatches(context, (draft) => {
      keepShownSheet(draft, history);
      endCopy(draft);
      const switched = showHistorySheet(draft, history, patches);
      syncContextAfterHistory(draft, patches, switched);
    });
    refreshFormulaCache(
      context,
      { ...history, patches },
      "redo",
      history.options
    );
    applied.push({
      history,
      patches: history.patches,
      options: history.options,
    });
    context = recalcAfterHistory(context, history, patches, applied);
  });
  return { context, applied };
}

/**
 * Redoes the last undone step (or group of steps). Returns null when there
 * is nothing to redo.
 */
export function redoHistory(
  ctx: Context,
  cache: GlobalCache
): HistoryStepResult | null {
  const steps = popHistoryGroup(cache.redoList);
  if (steps.length === 0) return null;
  cache.undoList.push(...steps);
  return applyRedoSteps(ctx, steps);
}
