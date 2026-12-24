import _ from "lodash";
import { moveHiddenButtons } from "./filterButtons";
import {
  checkDeleteRowCol,
  checkPivotReports,
  checkProtection,
} from "./protection";
import { Context } from "../context";
import { Cell, CellMatrix, Sheet, SheetConfig } from "../types";
import { getSheetIndex } from "../utils";
import {
  adjustReferences,
  MAX_COLUMNS,
  MAX_ROWS,
  recalcAfterStructuralChange,
} from "./refAdjust";
import { checkDataTables } from "./dataTableMoves";
import { peek } from "./dependencyGraph";
import { adjustFrozenForDelete, adjustFrozenForInsert } from "./freeze";
// eslint-disable-next-line import/no-cycle
import { onSpillStructureChange, spillAnchorsOf } from "./spill";
// names, tables, charts and notes follow structural changes through the
// reference adjusters registered by modelSync (run by adjustReferences)
import "./modelSync";
import { refreshFilterFormulas } from "./filter";
import { rowsHiddenByFilter, skippedRanges } from "./filteredRows";
import { formatsOf } from "./merge";
import { inheritedSize, insertionInherits } from "./sheetGeometry";
// eslint-disable-next-line import/no-cycle
import { borderTypesOfPart, syncLiveFilter } from "./moveCells";
import { filterOwnedRows } from "./tables";
import { keepCFFormulas } from "./cfManage";
import { groupValuesRefresh } from "./formula";
import { latestRow, replaceRow } from "./rowWrites";
import {
  deletionOf,
  insertionAt,
  LineChange,
  LineDeletion,
  LineInsertion,
  lineAfter,
  newLines,
  nextLineLeft,
  oneByOne,
  spanAfter,
} from "./lineChanges";

type Axis = "row" | "column";
type AdvancedFilter = NonNullable<Sheet["advancedFilter"]>;

type AddedLine = {
  /** where the new line is */
  at: number;
  /** the line it goes before, as numbered before the insertion */
  place: number;
  /** it takes after the line before it */
  inherits: boolean;
};

/** Which new lines take after a line, by that line. */
function heirsOf(added: AddedLine[]) {
  const heirs = new Map<number, number[]>();
  added.forEach(({ at, place, inherits }) => {
    if (!inherits) return;
    const known = heirs.get(place - 1);
    if (known) known.push(at);
    else heirs.set(place - 1, [at]);
  });
  return heirs;
}

/**
 * The borders after rows or columns were inserted. Ranges around them grow;
 * the new ones take the borders of the line they take after, each right after
 * those it copies: later entries win.
 */
function bordersAfterInsertion(
  borderInfo: any[] | undefined,
  axis: Axis,
  change: LineChange,
  heirs: Map<number, number[]>
) {
  if (!borderInfo?.length) return borderInfo;
  const index = axis === "row" ? "row_index" : "col_index";
  const out: any[] = [];
  borderInfo.forEach((entry) => {
    if (entry.rangeType === "cell") {
      const { value } = entry;
      const line = value[index];
      const placed = (i: number) => ({
        ...entry,
        value: { ...value, [index]: i },
      });
      const next = lineAfter(change, line)!;
      out.push(next === line ? entry : placed(next));
      heirs.get(line)?.forEach((i) => out.push(placed(i)));
      return;
    }
    if (entry.rangeType !== "range") return;
    const add = (borderType: string, range: any[]) =>
      out.push({
        rangeType: "range",
        borderType,
        style: entry.style,
        color: entry.color,
        range,
      });
    add(
      entry.borderType,
      entry.range.map((range: any) => ({
        row: range.row,
        column: range.column,
        [axis]: spanAfter(change, range[axis]),
      }))
    );
    entry.range.forEach((range: any) => {
      const end = range[axis][1];
      const lines = heirs.get(end);
      if (!lines) return;
      const whole = { row: range.row, column: range.column };
      const last = { ...whole, [axis]: [end, end] };
      borderTypesOfPart(entry.borderType, whole, last).forEach((borderType) =>
        add(
          borderType,
          lines.map((i) => ({ ...whole, [axis]: [i, i] }))
        )
      );
    });
  });
  return out;
}

/**
 * The borders left when rows or columns are deleted. An edge goes with the
 * cells it was drawn on: an outline without its last row has no bottom.
 */
function bordersAfterDeletion(
  borderInfo: any[] | undefined,
  axis: Axis,
  deletion: LineDeletion
) {
  if (!borderInfo?.length) return borderInfo;
  const change = { ...deletion, type: "delete" } as const;
  const index = axis === "row" ? "row_index" : "col_index";
  const out: any[] = [];
  borderInfo.forEach((entry) => {
    if (entry.rangeType === "cell") {
      const line = entry.value[index];
      const next = lineAfter(change, line);
      if (next === line) out.push(entry);
      else if (next != null) {
        out.push({ ...entry, value: { ...entry.value, [index]: next } });
      }
      return;
    }
    if (entry.rangeType !== "range") return;
    const byType = new Map<string, any[]>();
    entry.range.forEach((range: any) => {
      const whole = { row: range.row, column: range.column };
      const [from, to] = whole[axis];
      const kept = [
        nextLineLeft(deletion, from, 1),
        nextLineLeft(deletion, to, -1),
      ];
      if (kept[0] > kept[1]) return;
      const next = { ...whole, [axis]: spanAfter(change, [from, to]) };
      const types =
        kept[0] !== from || kept[1] !== to
          ? borderTypesOfPart(entry.borderType, whole, {
              ...whole,
              [axis]: kept,
            })
          : [entry.borderType];
      types.forEach((type) => {
        const ranges = byType.get(type);
        if (ranges) ranges.push(next);
        else byType.set(type, [next]);
      });
    });
    byType.forEach((range, borderType) =>
      out.push({
        rangeType: "range",
        borderType,
        style: entry.style,
        color: entry.color,
        range,
      })
    );
  });
  return out;
}

/** An in-place advanced filter after a structural change; none without list. */
function moveAdvancedFilter(
  file: Sheet,
  axis: Axis,
  move: (span: [number, number]) => [number, number] | null
) {
  const state = file.advancedFilter;
  if (!state) return;
  const span = move(state.list[axis]);
  if (!span) {
    delete file.advancedFilter;
    return;
  }
  const next: AdvancedFilter = {
    list: { ...state.list, [axis]: span },
    hidden: state.hidden,
  };
  if (axis === "row") {
    next.hidden = state.hidden.flatMap((r) => move([r, r])?.[0] ?? []);
  }
  file.advancedFilter = next;
}

/**
 * The rows of a span without those a filter hides, as whole spans: what Excel
 * deletes when rows of a filtered list are deleted.
 */
export function visibleRowSpans(
  ctx: Context,
  start: number,
  end: number,
  sheetId: string = ctx.currentSheetId
): [number, number][] {
  const hidden = rowsHiddenByFilter(ctx, sheetId);
  return skippedRanges(
    { row: [start, end], column: [0, 0] },
    (r) => !hidden(r)
  ).map(({ row }) => row);
}

const refreshLocalMergeData = (merge_new: Record<string, any>, file: Sheet) => {
  Object.entries(merge_new).forEach(([, v]) => {
    const { r, c, rs, cs } = v as {
      r: number;
      c: number;
      rs: number;
      cs: number;
    };

    for (let i = r; i < r + rs; i += 1) {
      for (let j = c; j < c + cs; j += 1) {
        if (file?.data?.[i]?.[j]) {
          file.data[i][j] = { ...file.data[i][j], mc: { r, c } };
        }
      }
    }

    if (file?.data?.[r]?.[c]) {
      file.data[r][c] = { ...file.data[r][c], mc: { r, c, rs, cs } };
    }
  });
};

/** A new cell between two others, with the formats of the first (Excel). */
function newCellBetween(
  before: Cell | null | undefined,
  after: Cell | null | undefined
): Cell | null {
  const formats = before ? formatsOf(before) : {};
  if (before?.sourceBorder) formats.sourceBorder = before.sourceBorder;
  // refreshLocalMergeData marks the cells of a merged area that exist
  const { mc } = after ?? {};
  const joins = mc && mc.r === before?.mc?.r && mc.c === before.mc.c;
  return joins || !_.isEmpty(formats) ? formats : null;
}

/** A map by row or column after a structural change. */
function moveLineKeys<T>(
  map: Record<string, T> | undefined | null,
  change: LineChange
) {
  const next: Record<string, T> = {};
  _.forEach(map, (value, key) => {
    const at = lineAfter(change, Number(key));
    if (at != null) next[at] = value;
  });
  return next;
}

/** A map by cell (`r_c`) after a structural change. */
function moveCellKeys<T>(
  map: Record<string, T> | undefined | null,
  axis: Axis,
  change: LineChange
) {
  const next: Record<string, T> = {};
  _.forEach(map, (value, key) => {
    const [r, c] = key.split("_").map(Number);
    const at = lineAfter(change, axis === "row" ? r : c);
    if (at != null) next[axis === "row" ? `${at}_${c}` : `${r}_${at}`] = value;
  });
  return next;
}

/** The merged areas after a structural change; areas left without cells go. */
function moveMerges(
  merge: SheetConfig["merge"],
  axis: Axis,
  change: LineChange
) {
  const next: NonNullable<SheetConfig["merge"]> = {};
  _.forEach(merge, (mc) => {
    let { r, c, rs, cs } = mc;
    const span = spanAfter(
      change,
      axis === "row" ? [r, r + rs - 1] : [c, c + cs - 1]
    );
    if (!span) return;
    if (axis === "row") {
      [r] = span;
      rs = span[1] - r + 1;
    } else {
      [c] = span;
      cs = span[1] - c + 1;
    }
    next[`${r}_${c}`] = { r, c, rs, cs };
  });
  return next;
}

/** The calcChain entries of a sheet after a structural change. */
function moveCalcChain(
  calcChain: Sheet["calcChain"],
  axis: Axis,
  change: LineChange
) {
  const key = axis === "row" ? "r" : "c";
  return (calcChain ?? []).flatMap((calc: any) => {
    const at = lineAfter(change, calc[key]);
    return at == null ? [] : [{ ..._.cloneDeep(calc), [key]: at }];
  });
}

/**
 * The AutoFilter of a sheet after a structural change; null when it has none
 * or its header row (or every column) is deleted.
 */
function moveFilter(file: Sheet, axis: Axis, change: LineChange) {
  const { filter_select: range, filter } = file;
  if (_.isEmpty(range) || range == null) return null;
  const none = { filter_select: undefined, filter: undefined };
  const row = range.row as [number, number];
  const column = range.column as [number, number];
  if (axis === "row" && lineAfter(change, row[0]) == null) return none;
  const span = spanAfter(change, axis === "row" ? row : column);
  if (!span) return none;
  const next = { row, column, [axis]: span };
  let columns: Record<string, any> | undefined;
  _.forEach(filter, (item, key) => {
    const cindex =
      axis === "column" ? lineAfter(change, item.cindex) : item.cindex;
    if (cindex == null) return;
    const moved = _.cloneDeep(item);
    columns ??= {};
    if (axis === "row") {
      moved.rowhidden = moveLineKeys(item.rowhidden, change);
      [moved.str, moved.edr] = next.row;
      columns[key] = moved;
      return;
    }
    moved.cindex = cindex;
    [moved.stc, moved.edc] = next.column;
    columns[cindex - next.column[0]] = moved;
  });
  return {
    filter_select: moveHiddenButtons(range, next, (c) =>
      axis === "column" ? lineAfter(change, c) : c
    ),
    filter: columns,
  };
}

/** The ranges of rules after a structural change; without cells they go. */
function moveRanges(ranges: any[], axis: Axis, change: LineChange) {
  return ranges.flatMap((range) => {
    const span = spanAfter(change, [range[axis][0], range[axis][1]]);
    return span
      ? [{ row: [...range.row], column: [...range.column], [axis]: span }]
      : [];
  });
}

/** Conditional formats and alternating colours after a structural change. */
function moveFormatRules(file: Sheet, axis: Axis, change: LineChange) {
  file.luckysheet_conditionformat_save = (
    file.luckysheet_conditionformat_save ?? []
  ).flatMap((rule: any) => {
    const cellrange = moveRanges(rule.cellrange, axis, change);
    return cellrange.length > 0 ? [{ ...rule, cellrange }] : [];
  });
  file.luckysheet_alternateformat_save = (
    file.luckysheet_alternateformat_save ?? []
  ).flatMap((item: any) => {
    const [cellrange] = moveRanges([item.cellrange], axis, change);
    return cellrange ? [{ ...item, cellrange }] : [];
  });
}

const LINE_MAPS = {
  row: ["rowlen", "rowReadOnly", "customHeight", "rowhidden"],
  column: ["columnlen", "colReadOnly", "customWidth", "colhidden"],
} as const;

/** Sizes, hidden and read-only rows or columns after a structural change. */
function moveLineSettings(cfg: SheetConfig, axis: Axis, change: LineChange) {
  LINE_MAPS[axis].forEach((key) => {
    if (cfg[key] != null) cfg[key] = moveLineKeys<any>(cfg[key], change);
  });
}

/**
 * Puts `rows` (from `from` on) in place of all rows from there. Rows of a
 * draft stay writable: they are read through it.
 */
function replaceRowsFrom(d: CellMatrix, from: number, rows: CellMatrix) {
  d.length = from;
  // an engine takes only so many arguments
  _.chunk(rows, 10000).forEach((some) => d.push(...some));
}

/**
 * Inserts rows or columns and moves everything on the sheet and all that
 * refers to it, in one pass. Returns whether it was done.
 */
function insertLines(
  ctx: Context,
  id: string,
  type: Axis,
  insertion: LineInsertion,
  options: { applied?: boolean; inherits?: boolean } = {}
) {
  // results still to be written go to the cells before those move
  groupValuesRefresh(ctx);
  const file = ctx.luckysheetfile[getSheetIndex(ctx, id)!];
  const d = file.data!;
  // spill anchors as they are before the change (see onSpillStructureChange)
  const spillAnchors = spillAnchorsOf(ctx, id);
  const cfg = file.config || {};
  const { count } = insertion;

  if (type === "row" && d.length + count > MAX_ROWS) {
    throw new Error("maxExceeded");
  }

  if (type === "column" && d[0] && d[0].length + count > MAX_COLUMNS) {
    throw new Error("maxExceeded");
  }

  const change = {
    ...insertion,
    type: "insert",
    sheetId: id,
    axis: type,
  } as const;
  if (!options.applied && !checkDataTables(ctx, change)) return false;

  // new lines take the formats, sizes, borders and validation of the one
  // before them (Excel), unless they only extend the sheet
  const inheriting = _.memoize(
    (index: number) =>
      (!!options.inherits && index > 0) ||
      insertionInherits(ctx, { sheetId: id, axis: type, index })
  );
  const added: AddedLine[] = newLines(change).map((line) => ({
    ...line,
    inherits: inheriting(line.place),
  }));
  const heirs = heirsOf(added);
  const sizeOf = _.memoize((index: number) =>
    inheritedSize(ctx, { sheetId: id, axis: type, index }, inheriting(index))
  );
  const sizes = added.map(({ place }) => sizeOf(place));

  const grow = (span: [number, number]) => spanAfter(change, span);
  moveAdvancedFilter(file, type, grow);
  if (cfg.cellReadOnly) {
    cfg.cellReadOnly = moveCellKeys(cfg.cellReadOnly, type, change);
  }
  const merge = moveMerges(cfg.merge, type, change);
  cfg.merge = merge;

  adjustReferences(ctx, change);
  file.calcChain = moveCalcChain(file.calcChain, type, change);

  // rows hidden by the filter are in cfg.rowhidden, which moves below
  // (adding their new positions here would shift them twice)
  const filter = moveFilter(file, type, change);
  moveFormatRules(file, type, change);

  // frozen panes stay on the same rows/columns
  oneByOne(change).forEach((one) =>
    adjustFrozenForInsert(file, type, one.index, one.count)
  );

  const rules = file.dataVerification;
  const validation = moveCellKeys(rules, type, change);
  if (heirs.size > 0) {
    _.forEach(rules, (item, key) => {
      const [r, c] = key.split("_").map(Number);
      heirs.get(type === "row" ? r : c)?.forEach((at) => {
        validation[type === "row" ? `${at}_${c}` : `${r}_${at}`] = _.omit(
          item,
          "checked"
        ) as typeof item;
      });
    });
  }
  file.dataVerification = validation;
  file.hyperlink = moveCellKeys(file.hyperlink, type, change);

  moveLineSettings(cfg, type, change);
  cfg.borderInfo = bordersAfterInsertion(cfg.borderInfo, type, change, heirs);

  if (type === "row") {
    const width = d[0].length;
    const cellsAt = _.memoize((place: number) => {
      const before = peek(d[place - 1]);
      const after = d[place] && peek(d[place]);
      return _.times(width, (c) =>
        newCellBetween(peek(before[c]), after && peek(after[c]))
      );
    });
    const rows: CellMatrix = added.map(({ place, inherits }) =>
      inherits
        ? _.cloneDeep(cellsAt(place))
        : new Array<Cell | null>(width).fill(null)
    );
    if (change.places) {
      const from = change.index;
      const all: CellMatrix = [];
      let next = 0;
      for (let r = from; r <= d.length; r += 1) {
        for (; next < added.length && added[next].place === r; next += 1) {
          all.push(rows[next]);
        }
        if (r < d.length) all.push(d[r]);
      }
      replaceRowsFrom(d, from, all);
    } else {
      // an engine takes only so many arguments
      _.chunk(rows, 10000).forEach((some, i) =>
        d.splice(change.index + i * 10000, 0, ...some)
      );
    }
    file.row = d.length;
  } else {
    for (let r = 0; r < d.length; r += 1) {
      const latest = latestRow(d, r)!;
      const row: (Cell | null)[] = [];
      let next = 0;
      for (let c = 0; c <= latest.length; c += 1) {
        for (; next < added.length && added[next].place === c; next += 1) {
          row.push(
            added[next].inherits
              ? newCellBetween(peek(latest[c - 1]), peek(latest[c]))
              : null
          );
        }
        if (c < latest.length) row.push(latest[c]);
      }
      replaceRow(d, r, row);
    }
    file.column = d[0]?.length;
  }

  if (sizes.some((size) => size != null)) {
    const [lens, custom] =
      type === "row"
        ? (["rowlen", "customHeight"] as const)
        : (["columnlen", "customWidth"] as const);
    const len: Record<string, number> = { ...cfg[lens] };
    const byHand: Record<string, any> = { ...cfg[custom] };
    added.forEach(({ at, place }, i) => {
      if (sizes[i] == null) return;
      len[at] = sizes[i]!;
      const set = cfg[custom]?.[lineAfter(change, place - 1)!];
      if (set) byHand[at] = set;
    });
    cfg[lens] = len;
    if (!_.isEmpty(byHand)) cfg[custom] = byHand;
  }

  file.config = cfg;
  if (filter) {
    file.filter = filter.filter;
    file.filter_select = filter.filter_select;
    syncLiveFilter(ctx, file);
  }
  if (file.id === ctx.currentSheetId) ctx.config = cfg;
  refreshLocalMergeData(merge, file);
  recalcAfterStructuralChange(ctx);
  onSpillStructureChange(
    ctx,
    id,
    { ...insertion, type, insert: true },
    spillAnchors
  );
  return true;
}

export function insertRowCol(
  ctx: Context,
  op: {
    type: "row" | "column";
    index: number;
    count: number;
    direction: "lefttop" | "rightbottom";
    id: string;
  },
  changeSelection: boolean = true,
  /** already done by another editor: what is allowed here does not matter */
  applied: boolean = false
) {
  const { type, index, direction } = op;
  const id = op.id || ctx.currentSheetId;
  // the first new row or column
  const first = direction === "rightbottom" ? index + 1 : index;

  const insertAction = type === "row" ? "insertRows" : "insertColumns";
  if (!applied && !checkProtection(ctx, insertAction, null, id)) return;
  const following =
    type === "row"
      ? { row: [first, Infinity], column: [0, Infinity] }
      : { row: [0, Infinity], column: [first, Infinity] };
  if (
    !applied &&
    !checkPivotReports(ctx, [following], id, { sheetId: id, range: following })
  ) {
    return;
  }

  const curOrder = getSheetIndex(ctx, id);
  if (curOrder == null) return;
  const file = ctx.luckysheetfile[curOrder];
  if (!file?.data) return;

  if (changeSelection && !applied) {
    const lines =
      type === "row" ? file.config?.rowReadOnly : file.config?.colReadOnly;
    if (lines?.[index]) throw new Error("readOnly");
  }

  const count = Math.floor(op.count);
  if (!(count > 0)) return;
  if (!insertLines(ctx, id, type, { index: first, count }, { applied })) return;

  if (changeSelection) {
    const lines = [first, first + count - 1];
    const range =
      type === "row"
        ? [{ row: lines, column: [0, file.data[0].length - 1] }]
        : [{ row: [0, file.data.length - 1], column: lines }];
    file.luckysheet_select_save = range;
    if (file.id === ctx.currentSheetId) ctx.luckysheet_select_save = range;
  }
}

/**
 * Inserts a row before each of `places` (rows as numbered before, ascending;
 * the same one can come several times) in one structural change. Every row
 * takes after the one before it. For commands that have checked what is
 * allowed. Returns whether it was done.
 */
export function insertRowsAt(ctx: Context, places: number[], id: string) {
  if (places.length === 0) return true;
  return insertLines(ctx, id, "row", insertionAt(places), { inherits: true });
}

/** Whether rows or columns are read-only or hold read-only cells. */
function holdsReadOnly(
  cfg: SheetConfig,
  axis: Axis,
  start: number,
  end: number
) {
  const inside = (value: unknown, i: number) =>
    !!value && i >= start && i <= end;
  const lines = axis === "row" ? cfg.rowReadOnly : cfg.colReadOnly;
  return (
    _.some(lines, (value, i) => inside(value, Number(i))) ||
    _.some(cfg.cellReadOnly, (value, key) =>
      inside(value, Number(key.split("_")[axis === "row" ? 0 : 1]))
    )
  );
}

/**
 * The spans to delete one by one when the user deletes entire rows or
 * columns, from the end: rows a filter hides stay (Excel).
 */
export function spansToDelete(
  ctx: Context,
  type: "row" | "column",
  spans: number[][],
  sheetId: string = ctx.currentSheetId
): [number, number][] {
  return spans
    .flatMap(([start, end]): [number, number][] =>
      type === "row"
        ? visibleRowSpans(ctx, start, end, sheetId)
        : [[start, end]]
    )
    .sort((a, b) => b[0] - a[0]);
}

/**
 * Whether all these rows or columns can be deleted, so that a refused span
 * leaves the others as well. Tells about protection; throws Error("readOnly")
 * as deleteRowCol does.
 */
export function canDeleteSpans(
  ctx: Context,
  type: "row" | "column",
  spans: [number, number][],
  sheetId: string = ctx.currentSheetId
) {
  const index = getSheetIndex(ctx, sheetId);
  if (index == null) return false;
  const cfg = ctx.luckysheetfile[index].config ?? {};
  if (spans.some(([a, b]) => holdsReadOnly(cfg, type, a, b))) {
    throw new Error("readOnly");
  }
  return spans.every(
    ([start, end]) =>
      checkDeleteRowCol(ctx, type, start, end, sheetId) &&
      checkDataTables(ctx, { type: "delete", sheetId, axis: type, start, end })
  );
}

/**
 * Whether rows or columns can be inserted at all these spans, so that a
 * refused one leaves the others as well. Tells about protection; throws
 * Error("readOnly") or Error("maxExceeded") as insertRowCol does.
 */
export function canInsertSpans(
  ctx: Context,
  type: "row" | "column",
  spans: [number, number][],
  sheetId: string = ctx.currentSheetId
) {
  const index = getSheetIndex(ctx, sheetId);
  const file = index == null ? null : ctx.luckysheetfile[index];
  const data = file?.data;
  if (!data) return false;
  const lines =
    type === "row" ? file.config?.rowReadOnly : file.config?.colReadOnly;
  if (spans.some(([start]) => lines?.[start])) throw new Error("readOnly");
  const size = type === "row" ? data.length : (data[0]?.length ?? 0);
  if (
    size + _.sumBy(spans, ([start, end]) => end - start + 1) >
    (type === "row" ? MAX_ROWS : MAX_COLUMNS)
  ) {
    throw new Error("maxExceeded");
  }
  const action = type === "row" ? "insertRows" : "insertColumns";
  if (!checkProtection(ctx, action, null, sheetId)) return false;
  return spans.every(([start, end]) => {
    const following =
      type === "row"
        ? { row: [start, Infinity], column: [0, Infinity] }
        : { row: [0, Infinity], column: [start, Infinity] };
    return (
      checkPivotReports(ctx, [following], sheetId, {
        sheetId,
        range: following,
      }) &&
      checkDataTables(ctx, {
        type: "insert",
        sheetId,
        axis: type,
        index: start,
        count: end - start + 1,
      })
    );
  });
}

/**
 * Deletes rows or columns and moves everything on the sheet and all that
 * refers to it, in one pass. Returns whether it was done.
 */
function deleteLines(
  ctx: Context,
  id: string,
  type: Axis,
  deletion: LineDeletion,
  applied = false
) {
  groupValuesRefresh(ctx);
  const file = ctx.luckysheetfile[getSheetIndex(ctx, id)!];
  const d = file.data!;
  const cfg = file.config || {};
  // spill anchors as they are before the change (see onSpillStructureChange)
  const spillAnchors = spillAnchorsOf(ctx, id);
  const change = {
    ...deletion,
    type: "delete",
    sheetId: id,
    axis: type,
  } as const;
  if (!applied && !checkDataTables(ctx, change)) return false;

  const merge = moveMerges(cfg.merge, type, change);
  // one remaining cell is no merge
  const unmerged = _.filter(merge, (mc) => mc.rs === 1 && mc.cs === 1);
  unmerged.forEach((mc) => delete merge[`${mc.r}_${mc.c}`]);
  cfg.merge = merge;

  const filterRows = Object.keys(filterOwnedRows(file)).map(Number);
  const released = [
    ...filterRows,
    ...(file.advancedFilter?.hidden ?? []),
  ].flatMap((r) => (type === "row" ? (lineAfter(change, r) ?? []) : r));
  moveAdvancedFilter(file, type, (span) => spanAfter(change, span));
  if (cfg.cellReadOnly) {
    cfg.cellReadOnly = moveCellKeys(cfg.cellReadOnly, type, change);
  }

  // ranges shrink, references to deleted cells become #REF!
  const placeCFFormulas = keepCFFormulas(ctx, file, change, type, deletion);
  adjustReferences(ctx, change);
  placeCFFormulas();
  file.calcChain = moveCalcChain(file.calcChain, type, change);

  // rows hidden by the filter are in cfg.rowhidden, which moves below
  // (adding their new positions here would shift them twice)
  const filter = moveFilter(file, type, change);
  moveFormatRules(file, type, change);

  // frozen panes stay on the same rows/columns
  oneByOne(change).forEach(({ start, end }) =>
    adjustFrozenForDelete(file, type, start, end)
  );

  file.dataVerification = moveCellKeys(file.dataVerification, type, change);
  file.hyperlink = moveCellKeys(file.hyperlink, type, change);
  moveLineSettings(cfg, type, change);
  cfg.borderInfo = bordersAfterDeletion(cfg.borderInfo, type, deletion);

  const spans = oneByOne(change).map(
    ({ start, end }) => [start, end - start + 1] as const
  );
  if (type === "row") {
    if (_.sumBy(spans, ([, n]) => n) === d.length) {
      // a sheet always has rows: with all of them deleted it is empty
      const width = d[0].length;
      for (let r = 0; r < d.length; r += 1) d[r] = _.times(width, () => null);
    } else if (deletion.spans) {
      const rows: CellMatrix = [];
      for (let r = deletion.start; r < d.length; r += 1) {
        if (lineAfter(change, r) != null) rows.push(d[r]);
      }
      replaceRowsFrom(d, deletion.start, rows);
    } else {
      d.splice(deletion.start, spans[0][1]);
    }
    file.row = d.length;
  } else {
    const width = d[0]?.length;
    const all = _.sumBy(spans, ([, n]) => n) === width;
    for (let r = 0; r < d.length; r += 1) {
      if (all) d[r] = _.times(width, () => null);
      else {
        const left = latestRow(d, r)!.filter(
          (_cell, c) => lineAfter(change, c) != null
        );
        replaceRow(d, r, left);
      }
    }
    file.column = d[0]?.length;
  }

  if (id === ctx.currentSheetId) ctx.luckysheet_select_save = undefined;

  file.config = cfg;
  if (filter) {
    file.filter = filter.filter;
    file.filter_select = filter.filter_select;
  }
  // rows are shown again when the filter that hid them went with its cells
  const kept = filterOwnedRows(file);
  file.advancedFilter?.hidden.forEach((r) => {
    kept[r] = 0;
  });
  released.forEach((r) => {
    if (cfg.rowhidden && kept[r] == null) delete cfg.rowhidden[r];
  });
  if (filter) syncLiveFilter(ctx, file);

  refreshLocalMergeData(merge, file);
  unmerged.forEach(({ r, c }) => {
    if (d[r]?.[c]?.mc) d[r][c] = _.omit(d[r][c], "mc") as Cell;
  });
  if (file.id === ctx.currentSheetId) ctx.config = cfg;
  recalcAfterStructuralChange(ctx);
  onSpillStructureChange(
    ctx,
    id,
    { ...deletion, type, insert: false },
    spillAnchors
  );
  return true;
}

export function deleteRowCol(
  ctx: Context,
  op: {
    type: "row" | "column";
    start: number;
    end: number;
    id?: string;
  },
  /** already done by another editor: what is allowed here does not matter */
  applied: boolean = false
) {
  const { type } = op;
  const id = op.id || ctx.currentSheetId;

  if (!applied && !checkDeleteRowCol(ctx, type, op.start, op.end, id)) return;

  const curOrder = getSheetIndex(ctx, id);
  if (curOrder == null) return;
  const file = ctx.luckysheetfile[curOrder];
  if (!file) return;
  if (!applied && holdsReadOnly(file.config || {}, type, op.start, op.end)) {
    throw new Error("readOnly");
  }

  const d = file.data;
  if (!d) return;
  // (rows and columns that are not there cannot be deleted)
  const start = Math.max(op.start, 0);
  const end = Math.min(op.end, (type === "row" ? d.length : d[0].length) - 1);
  if (start > end) return;
  deleteLines(ctx, id, type, { start, end }, applied);
}

/**
 * Deletes `rows` (ascending) in one structural change. For commands that have
 * checked what is allowed. Returns whether it was done.
 */
export function deleteRowsAt(ctx: Context, rows: number[], id: string) {
  if (rows.length === 0) return true;
  return deleteLines(ctx, id, "row", deletionOf(rows));
}

export function computeRowlenArr(ctx: Context, rowHeight: number, cfg: any) {
  const rowlenArr = [];
  let rh_height = 0;

  for (let i = 0; i < rowHeight; i += 1) {
    let rowlen = ctx.defaultrowlen;

    if (cfg.rowlen != null && cfg.rowlen[i] != null) {
      rowlen = cfg.rowlen[i];
    }

    if (cfg.rowhidden != null && cfg.rowhidden[i] != null) {
      rowlen = cfg.rowhidden[i];
      rowlenArr.push(rh_height);
      continue;
    } else {
      rh_height += rowlen + 1;
    }

    rowlenArr.push(rh_height);
  }

  return rowlenArr;
}

function setSelectionHidden(ctx: Context, type: string, hidden: boolean) {
  const selection = ctx.luckysheet_select_save;
  if (!selection) return "noMulti";
  if (
    ctx.allowEdit === false ||
    !checkProtection(ctx, type === "row" ? "formatRows" : "formatColumns")
  ) {
    return "protected";
  }
  // Unhide shows what was hidden by hand, not what a filter hides (Excel)
  const filtered = type === "row" ? rowsHiddenByFilter(ctx) : () => false;
  const key = type === "row" ? "rowhidden" : "colhidden";
  const map = ctx.config[key] ?? {};
  selection.forEach((range) => {
    const [start, end] = type === "row" ? range.row : range.column;
    for (let i = start; i <= end; i += 1) {
      if (hidden) map[i] = 0;
      else if (!filtered(i)) delete map[i];
    }
  });
  ctx.config[key] = map;
  const index = getSheetIndex(ctx, ctx.currentSheetId) as number;
  ctx.luckysheetfile[index].config = ctx.config;
  if (type === "row") refreshFilterFormulas(ctx);
  return "";
}

/** Hides the selected rows or columns; they stay selected, like in Excel. */
export function hideSelected(ctx: Context, type: string) {
  return setSelectionHidden(ctx, type, true);
}

export function showSelected(ctx: Context, type: string) {
  return setSelectionHidden(ctx, type, false);
}

/** Whether the active cell is in a hidden row or column. */
export function isShowHidenCR(ctx: Context): boolean {
  const active = _.last(ctx.luckysheet_select_save);
  if (!active) return false;
  const { rowhidden, colhidden } = ctx.config;
  return (
    rowhidden?.[active.row_focus ?? active.row[0]] != null ||
    colhidden?.[active.column_focus ?? active.column[0]] != null
  );
}

export function hideCRCount(ctx: Context, type: string): number {
  let count = 1;
  if (!ctx.luckysheet_select_save) return 0;
  const section = ctx.luckysheet_select_save[0];
  const rowhidden = ctx.config.rowhidden ?? {};
  const colhidden = ctx.config.colhidden ?? {};
  if (type === "ArrowUp" || type === "ArrowDown") {
    const rowArr = Object.keys(rowhidden);
    if (type === "ArrowUp") {
      let row = section.row[0] - 1;
      const rowIndex = rowArr.indexOf(row.toString());
      for (let i = rowIndex; i >= 0; i -= 1) {
        if (parseInt(rowArr[i], 10) === row) {
          count += 1;
          row -= 1;
        } else {
          return count;
        }
      }
    } else {
      let row = section.row[0] + 1;
      const rowIndex = rowArr.indexOf(`${row}`);
      for (let i = rowIndex; i < rowArr.length; i += 1) {
        if (parseInt(rowArr[i], 10) === row) {
          count += 1;
          row += 1;
        } else {
          return count;
        }
      }
    }
  } else if (type === "ArrowLeft" || type === "ArrowRight") {
    const columnArr = Object.keys(colhidden);
    if (type === "ArrowLeft") {
      let column = section.column[0] - 1;
      const columnIndex = columnArr.indexOf(column.toString());
      for (let i = columnIndex; i >= 0; i -= 1) {
        if (parseInt(columnArr[i], 10) === column) {
          count += 1;
          column -= 1;
        } else {
          return count;
        }
      }
    } else {
      let column = section.column[0] + 1;
      const columnIndex = columnArr.indexOf(`${column}`);
      for (let i = columnIndex; i < columnArr.length; i += 1) {
        if (parseInt(columnArr[i], 10) === column) {
          count += 1;
          column += 1;
        } else {
          return count;
        }
      }
    }
  }

  return count;
}
