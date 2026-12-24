/* eslint-disable max-classes-per-file */
import { produce } from "immer";
import type { Context } from "../context";
import type {
  CellMatrix,
  FormulaCellInfo,
  FormulaCellInfoMap,
  FormulaDependency,
  Sheet,
} from "../types";
// eslint-disable-next-line import/no-cycle
import { expandCellData } from "./sheetLoad";

/**
 * Incremental dependency graph used by the recalculation engine.
 *
 * Nodes are formula cells, keyed like `formulaCellInfoMap` (`r{r}c{c}i{id}`).
 * The graph keeps a reverse index "cell -> formulas that read it":
 *
 * - single-cell references live in a per-sheet `Map<cellIndex, Set<key>>`;
 * - multi-cell ranges are de-duplicated (`SUM(A1:A5000)` referenced by 10k
 *   formulas is stored once) and registered in fixed-size row/column buckets,
 *   so finding the ranges that contain a cell costs one bucket lookup plus a
 *   containment test on the few ranges in it. Very large ranges (whole
 *   columns, huge blocks) go to a short per-sheet list scanned linearly.
 *
 * Recalculation walks this index from the changed cells (dirty-set
 * propagation), orders the affected formulas topologically with an iterative
 * DFS, and reports formulas that sit on a cycle instead of looping forever.
 *
 * This module is pure data-structure code: it knows nothing about the
 * context, parsing or evaluation (see formulaHelper.ts for the glue).
 */

const DRAFT_STATE = Symbol.for("immer-state");
const PEEK_VIEW = Symbol.for("tinysheet.peekView");

let stateKeys: { base: string; copy: string } | null = null;

/**
 * Names of immer's draft-state fields holding the base and the copy:
 * `base_`/`copy_` in immer's development build, mangled (`t`/`o` in 9.x)
 * in the production build bundlers use, so they are found by probing once.
 */
function draftStateKeys() {
  if (stateKeys) return stateKeys;
  const keys = { base: "base_", copy: "copy_" };
  const child = {};
  const base = { child };
  produce(base, (draft: any) => {
    const state = draft[DRAFT_STATE];
    draft.probe = 1;
    Object.keys(state).forEach((k) => {
      const v = state[k];
      if (v === base) keys.base = k;
      else if (
        v &&
        typeof v === "object" &&
        v !== draft &&
        v.probe === 1 &&
        v.child === child
      ) {
        keys.copy = k;
      }
    });
  });
  stateKeys = keys;
  return keys;
}

/**
 * Latest value of a possibly-immer-draft object, *without* creating child
 * drafts. Reading a big sheet through a draft creates a proxy per row/cell
 * touched (and makes the final produce() walk them); formula evaluation only
 * reads, so it peeks at the draft's current copy (or its base) instead.
 * The result is READ-ONLY: never write through it. Falls back to the value
 * itself for plain objects or an unknown immer version.
 */
export function peek<T>(value: T): T {
  if (value == null || typeof value !== "object") return value;
  const state = (value as any)[DRAFT_STATE];
  if (state == null || typeof state !== "object") {
    // chunked sheet matrices (rowStore.ts) have a draft-free view
    return (value as any)[PEEK_VIEW] ?? value;
  }
  const keys = draftStateKeys();
  const latest = state[keys.copy] ?? state[keys.base];
  return latest == null ? value : latest;
}

/** Read-only cell lookup that does not create immer drafts. */
const READ_CELL = Symbol.for("tinysheet.readCell");
export function peekCell(data: any, r: number, c: number) {
  // (chunked matrices, rowStore.ts, are no drafts and read cells themselves)
  const read = data?.[READ_CELL];
  return read ? read(r, c) : peek(peek(peek(data)?.[r])?.[c]);
}

/* Draft-free, memoised sheet lookups */

const sheetIndexCache = new Map<string, number>();
const sheetNameCache = new Map<string, number>();

/**
 * `getSheetIndex` with a validated memo: the remembered position is checked
 * against the current sheet list, so reordering/deleting sheets is safe.
 */
export function getSheetIndexCached(ctx: Context, id: string | undefined) {
  if (id == null) return null;
  const files = peek(peek(ctx).luckysheetfile);
  if (!files) return null;
  const cached = sheetIndexCache.get(id);
  if (cached != null && peek(files[cached])?.id === id) return cached;
  for (let i = 0; i < files.length; i += 1) {
    if (peek(files[i])?.id === id) {
      sheetIndexCache.set(id, i);
      return i;
    }
  }
  return null;
}

/** Sheet id by name; sheet names are compared ignoring case, as in Excel. */
export function getSheetIdByNameCached(ctx: Context, name: string) {
  const files = peek(peek(ctx).luckysheetfile);
  if (!files) return null;
  const lower = name.toLowerCase();
  const cached = sheetNameCache.get(name);
  if (cached != null && peek(files[cached])?.name?.toLowerCase() === lower) {
    return peek(files[cached]).id;
  }
  for (let i = 0; i < files.length; i += 1) {
    const file = peek(files[i]);
    if (file?.name?.toLowerCase() === lower) {
      sheetNameCache.set(name, i);
      return file.id;
    }
  }
  return null;
}

/** READ-ONLY worksheets (no chart sheets) in tab order, hidden ones included. */
export function worksheetsInTabOrder(ctx: Context): Sheet[] {
  const files = (peek(peek(ctx).luckysheetfile) as Sheet[]) ?? [];
  const sheets = files.map((f, i) => {
    const sheet = peek(f);
    return { sheet, i, order: Number(sheet?.order ?? i) };
  });
  sheets.sort((a, b) => a.order - b.order || a.i - b.i);
  return sheets.map((s) => s.sheet).filter((s) => s && !s.chartSheet);
}

/**
 * The worksheets of the 3-D reference `first:last!`: every one between the
 * two in tab order, both included, whichever of them comes first. Null when
 * one of them is no worksheet.
 */
export function sheetSpan(
  ctx: Context,
  first: string,
  last: string
): Sheet[] | null {
  const sheets = worksheetsInTabOrder(ctx);
  const at = (name: string) => {
    const lower = name.toLowerCase();
    return sheets.findIndex((s) => s.name?.toLowerCase() === lower);
  };
  const a = at(first);
  const b = at(last);
  if (a < 0 || b < 0) return null;
  return sheets.slice(Math.min(a, b), Math.max(a, b) + 1);
}

/** READ-ONLY view of a sheet (see `peek`). */
export function peekSheet(ctx: Context, id: string | undefined) {
  const idx = getSheetIndexCached(ctx, id);
  if (idx == null) return null;
  return peek(peek(peek(ctx).luckysheetfile)[idx]);
}

const pendingMatrices = new WeakMap<
  object,
  { count: number; data: CellMatrix }
>();

/**
 * READ-ONLY view of a sheet's cell matrix (see `peek`). A sheet that was not
 * opened yet has its cells in `celldata` only; formulas read them all the
 * same.
 */
export function getSheetDataCached(ctx: Context, id: string | undefined) {
  const sheet = peekSheet(ctx, id);
  const data = peek(sheet?.data);
  if (!sheet || (data?.length ?? 0) > 0) return data;
  const celldata = peek(sheet.celldata);
  if (!celldata?.length) return data;
  const known = pendingMatrices.get(celldata);
  if (known?.count === celldata.length) return known.data;
  const matrix = expandCellData(sheet, ctx.defaultrowNum, ctx.defaultcolumnNum);
  pendingMatrices.set(celldata, { count: celldata.length, data: matrix });
  return matrix;
}

/** Column stride of the numeric cell index (`r * COL_STRIDE + c`). */
export const COL_STRIDE = 1 << 20;

const ROW_BLOCK = 64;
const COL_BLOCK = 16;
const BUCKET_STRIDE = COL_STRIDE / COL_BLOCK;
/** Ranges spanning more buckets than this are kept in the `large` list. */
const MAX_BUCKETS_PER_RANGE = 256;

export const SHEET_NONE = 0;
/** Only formulas that may depend on other sheets (or are volatile) are indexed. */
export const SHEET_CROSS = 1;
/** Every formula of the sheet is indexed. */
export const SHEET_FULL = 2;
export type SheetState = 0 | 1 | 2;

const VOLATILE_RE =
  /(?:^|[^A-Za-z0-9_.]|_xlfn\.)(?:NOW|TODAY|RAND|RANDBETWEEN|RANDARRAY|OFFSET|INDIRECT|CELL|SUBTOTAL)\s*\(/i;

/**
 * Volatile functions are recalculated on every recalculation pass, like in
 * Excel. OFFSET and INDIRECT are included because their precedents cannot be
 * known statically, CELL and SUBTOTAL because they read formats / hidden rows
 * (same list as formulaFunctions.isVolatileFormula, plus NOW/TODAY/RAND*).
 */
export function isVolatileFormula(f: string) {
  return VOLATILE_RE.test(f);
}

/**
 * Whether a formula can read cells of another sheet (or must be indexed for
 * another reason). Formulas without a sheet qualifier only read their own
 * sheet, so they are irrelevant when other sheets change.
 */
export function isCrossSheetCandidate(f: string) {
  return f.indexOf("!") > -1 || isVolatileFormula(f);
}

export function formulaKey(r: number, c: number, id: string) {
  return `r${r}c${c}i${id}`;
}

export function cellIndex(r: number, c: number) {
  return r * COL_STRIDE + c;
}

type RangeEntry = {
  r0: number;
  r1: number;
  c0: number;
  c1: number;
  rangeKey: string;
  formulas: Set<string>;
  /** bucket ids this range is registered in, or null when in `large` */
  buckets: number[] | null;
};

class SheetDependencies {
  /** single-cell readers; a plain key while there is only one (saves GC) */
  cells = new Map<number, string | Set<string>>();

  ranges = new Map<string, RangeEntry>();

  buckets = new Map<number, RangeEntry[]>();

  large: RangeEntry[] = [];

  /** formula nodes located in this sheet */
  nodes = new Set<string>();

  add(dep: FormulaDependency, key: string) {
    const [r0, r1] = dep.row;
    const [c0, c1] = dep.column;
    if (r0 === r1 && c0 === c1) {
      const idx = cellIndex(r0, c0);
      const cur = this.cells.get(idx);
      if (cur === undefined) {
        this.cells.set(idx, key);
      } else if (typeof cur === "string") {
        if (cur !== key) this.cells.set(idx, new Set([cur, key]));
      } else {
        cur.add(key);
      }
      return;
    }
    const rangeKey = `${r0}_${r1}_${c0}_${c1}`;
    let entry = this.ranges.get(rangeKey);
    if (!entry) {
      entry = { r0, r1, c0, c1, rangeKey, formulas: new Set(), buckets: null };
      const rb0 = Math.floor(r0 / ROW_BLOCK);
      const rb1 = Math.floor(r1 / ROW_BLOCK);
      const cb0 = Math.floor(c0 / COL_BLOCK);
      const cb1 = Math.floor(c1 / COL_BLOCK);
      if ((rb1 - rb0 + 1) * (cb1 - cb0 + 1) > MAX_BUCKETS_PER_RANGE) {
        this.large.push(entry);
      } else {
        entry.buckets = [];
        for (let rb = rb0; rb <= rb1; rb += 1) {
          for (let cb = cb0; cb <= cb1; cb += 1) {
            const b = rb * BUCKET_STRIDE + cb;
            entry.buckets.push(b);
            const list = this.buckets.get(b);
            if (list) list.push(entry);
            else this.buckets.set(b, [entry]);
          }
        }
      }
      this.ranges.set(rangeKey, entry);
    }
    entry.formulas.add(key);
  }

  remove(dep: FormulaDependency, key: string) {
    const [r0, r1] = dep.row;
    const [c0, c1] = dep.column;
    if (r0 === r1 && c0 === c1) {
      const idx = cellIndex(r0, c0);
      const cur = this.cells.get(idx);
      if (cur === key) {
        this.cells.delete(idx);
      } else if (cur !== undefined && typeof cur !== "string") {
        cur.delete(key);
        if (cur.size === 1) this.cells.set(idx, cur.values().next().value!);
      }
      return;
    }
    const rangeKey = `${r0}_${r1}_${c0}_${c1}`;
    const entry = this.ranges.get(rangeKey);
    if (!entry) return;
    entry.formulas.delete(key);
    if (entry.formulas.size > 0) return;
    this.ranges.delete(rangeKey);
    if (entry.buckets == null) {
      this.large = this.large.filter((e) => e !== entry);
      return;
    }
    for (let i = 0; i < entry.buckets.length; i += 1) {
      const b = entry.buckets[i];
      const list = this.buckets.get(b);
      if (list) {
        const pos = list.indexOf(entry);
        if (pos > -1) list.splice(pos, 1);
        if (list.length === 0) this.buckets.delete(b);
      }
    }
  }

  /** Calls `fn` for every formula key that reads cell (r, c). May repeat keys. */
  forEachDependent(r: number, c: number, fn: (key: string) => void) {
    const cur = this.cells.get(cellIndex(r, c));
    if (typeof cur === "string") fn(cur);
    else if (cur !== undefined) cur.forEach((k) => fn(k));
    const list = this.buckets.get(
      Math.floor(r / ROW_BLOCK) * BUCKET_STRIDE + Math.floor(c / COL_BLOCK)
    );
    if (list) {
      for (let i = 0; i < list.length; i += 1) {
        const e = list[i];
        if (r >= e.r0 && r <= e.r1 && c >= e.c0 && c <= e.c1) {
          e.formulas.forEach(fn);
        }
      }
    }
    for (let i = 0; i < this.large.length; i += 1) {
      const e = this.large[i];
      if (r >= e.r0 && r <= e.r1 && c >= e.c0 && c <= e.c1) {
        e.formulas.forEach(fn);
      }
    }
  }
}

function readsValue(
  deps: FormulaDependency[],
  id: string,
  r: number,
  c: number
) {
  return deps.some(
    ({ sheetId, row, column, spillArea }) =>
      !spillArea &&
      sheetId === id &&
      r >= row[0] &&
      r <= row[1] &&
      c >= column[0] &&
      c <= column[1]
  );
}

export type RecalcOrder = {
  /** formula keys in evaluation order (precedents first) */
  order: string[];
  /** formula keys found on a reference cycle */
  cyclic: Set<string>;
  /** whether the edited cell reads one of the formulas */
  reachesOrigin: boolean;
};

export class DependencyGraph {
  /**
   * The `formulaCache.formulaCellInfoMap` object current when the graph was
   * created. It only serves as an invalidation token: code that sets
   * `formulaCellInfoMap = null` (row/column ops, undo) forces a rebuild.
   */
  token: FormulaCellInfoMap;

  /** formula nodes by key */
  nodes = new Map<string, FormulaCellInfo>();

  /** sheet ids + names at build time; a change means rename/add/delete */
  signature: string;

  sheets = new Map<string, SheetDependencies>();

  sheetState = new Map<string, SheetState>();

  volatile = new Set<string>();
  /** How often the running recalculation has put formulas in a later place. */
  reorderings = 0;

  /** formula keys detected on a reference cycle by the latest passes */
  circular = new Set<string>();

  /**
   * Per sheet: cell indexes present in the sheet's calcChain, and the
   * calcChain length when the set was last in sync (used to detect outside
   * replacement of the array).
   */
  chain = new Map<string, { cells: Set<number>; length: number }>();

  constructor(token: FormulaCellInfoMap, signature: string) {
    this.token = token;
    this.signature = signature;
  }

  getState(sheetId: string): SheetState {
    return this.sheetState.get(sheetId) ?? SHEET_NONE;
  }

  private sheet(sheetId: string) {
    let s = this.sheets.get(sheetId);
    if (!s) {
      s = new SheetDependencies();
      this.sheets.set(sheetId, s);
    }
    return s;
  }

  hasNode(key: string) {
    return this.nodes.has(key);
  }

  /** `volatile` defaults to testing the formula text (isVolatileFormula). */
  setNode(info: FormulaCellInfo, volatile?: boolean) {
    const { key } = info;
    if (this.nodes.has(key)) this.removeNode(key);
    this.nodes.set(key, info);
    this.sheet(info.id).nodes.add(key);
    const deps = info.formulaDependency;
    for (let i = 0; i < deps.length; i += 1) {
      const dep = deps[i];
      if (dep.sheetId != null) this.sheet(dep.sheetId).add(dep, key);
    }
    if (
      volatile ??
      (info.calc_funcStr.indexOf("(") > -1 &&
        isVolatileFormula(info.calc_funcStr))
    ) {
      this.volatile.add(key);
    }
  }

  removeNode(key: string) {
    const info = this.nodes.get(key);
    if (!info) return;
    this.nodes.delete(key);
    this.sheets.get(info.id)?.nodes.delete(key);
    const deps = info.formulaDependency;
    for (let i = 0; i < deps.length; i += 1) {
      const dep = deps[i];
      if (dep.sheetId != null) this.sheets.get(dep.sheetId)?.remove(dep, key);
    }
    this.volatile.delete(key);
    this.circular.delete(key);
  }

  /** Forget every node of a sheet so it gets rebuilt lazily. */
  invalidateSheet(sheetId: string) {
    const s = this.sheets.get(sheetId);
    if (s) Array.from(s.nodes).forEach((key) => this.removeNode(key));
    this.sheetState.delete(sheetId);
    this.chain.delete(sheetId);
  }

  forEachDependent(
    sheetId: string,
    r: number,
    c: number,
    fn: (key: string) => void
  ) {
    this.sheets.get(sheetId)?.forEachDependent(r, c, fn);
  }

  /**
   * The formulas that read the value of a formula. An array that would spill
   * over it is none of them: a formula blocks it whatever its value is.
   */
  dependentsOfNode(key: string) {
    const info = this.nodes.get(key);
    const out: string[] = [];
    if (!info) return out;
    const { id, r, c } = info;
    this.forEachDependent(id, r, c, (k) => {
      const deps = this.nodes.get(k)?.formulaDependency;
      if (!deps?.some((dep) => dep.spillArea) || readsValue(deps, id, r, c)) {
        out.push(k);
      }
    });
    return out;
  }

  /**
   * Topologically orders every formula reachable from `roots` through the
   * dependents relation. Iterative DFS (no recursion limit on long chains);
   * back edges are ignored, so evaluation always terminates, and the formulas
   * on a cycle are reported in `cyclic`.
   *
   * `beforeVisit(key)` runs before a node's dependents are collected (used to
   * lazily index a sheet on first touch). `origin` is the edited cell itself:
   * it is never re-evaluated; reaching it again means a cycle through it.
   */
  order(
    roots: Iterable<string>,
    beforeVisit?: (key: string) => void,
    origin?: string
  ): RecalcOrder {
    const DONE = 2;
    const ACTIVE = 1;
    const state = new Map<string, number>();
    const post: string[] = [];
    let hasCycle = false;
    let reachesOrigin = false;
    const stackKeys: string[] = [];
    const stackChildren: string[][] = [];
    const stackPos: number[] = [];

    const push = (key: string) => {
      beforeVisit?.(key);
      state.set(key, ACTIVE);
      stackKeys.push(key);
      stackChildren.push(this.dependentsOfNode(key));
      stackPos.push(0);
    };

    const rootIt = roots[Symbol.iterator]();
    for (let next = rootIt.next(); !next.done; next = rootIt.next()) {
      const root = next.value;
      if (root === origin) {
        // the origin reads itself
        hasCycle = true;
      } else if (!state.has(root) && this.nodes.has(root)) {
        push(root);
        while (stackKeys.length > 0) {
          const top = stackKeys.length - 1;
          const children = stackChildren[top];
          if (stackPos[top] < children.length) {
            const child = children[stackPos[top]];
            stackPos[top] += 1;
            const s = state.get(child);
            if (child === origin || s === ACTIVE) {
              hasCycle = true;
              if (child === origin) reachesOrigin = true;
            } else if (s === undefined && this.nodes.has(child)) {
              push(child);
            }
          } else {
            const key = stackKeys.pop()!;
            stackChildren.pop();
            stackPos.pop();
            state.set(key, DONE);
            post.push(key);
          }
        }
      }
    }
    post.reverse();
    return {
      order: post,
      reachesOrigin,
      cyclic: hasCycle
        ? this.cyclicNodes(origin == null ? post : [origin, ...post])
        : new Set<string>(),
    };
  }

  /**
   * The members of `keys` that lie on a cycle among them: strongly connected
   * components of more than one formula, and formulas reading themselves
   * (Tarjan's algorithm, iterative).
   */
  private cyclicNodes(keys: string[]) {
    const cyclic = new Set<string>();
    const members = new Set(keys);
    const index = new Map<string, number>();
    const low = new Map<string, number>();
    const open: string[] = [];
    const isOpen = new Set<string>();
    const path: { key: string; children: string[]; pos: number }[] = [];
    const enter = (key: string) => {
      index.set(key, index.size);
      low.set(key, index.size - 1);
      open.push(key);
      isOpen.add(key);
      path.push({ key, children: this.dependentsOfNode(key), pos: 0 });
    };
    const lower = (key: string, value: number) => {
      if (value < low.get(key)!) low.set(key, value);
    };
    for (let k = 0; k < keys.length; k += 1) {
      if (!index.has(keys[k])) enter(keys[k]);
      while (path.length > 0) {
        const top = path[path.length - 1];
        const { key, children } = top;
        if (top.pos < children.length) {
          const child = children[top.pos];
          top.pos += 1;
          if (child === key) cyclic.add(key);
          else if (members.has(child)) {
            if (!index.has(child)) enter(child);
            else if (isOpen.has(child)) lower(key, index.get(child)!);
          }
        } else {
          path.pop();
          if (path.length > 0) {
            lower(path[path.length - 1].key, low.get(key)!);
          }
          if (low.get(key) === index.get(key)) {
            const alone = open[open.length - 1] === key;
            let member: string;
            do {
              member = open.pop()!;
              isOpen.delete(member);
              if (!alone) cyclic.add(member);
            } while (member !== key);
          }
        }
      }
    }
    return cyclic;
  }
}
