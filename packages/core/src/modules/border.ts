import _ from "lodash";
import { Context, getFlowdata } from "../context";
import { CellMatrix } from "../types";
import { getSheetIndex } from "../utils";
import { peekCell } from "./dependencyGraph";

const borderRowIndexes = new WeakMap<
  any[],
  { rows: Map<number, number[]>; ranges: number[] }
>();

/** Keep original write order (range/cell overrides), but visit only viewport rows. */
function bordersInRows(borderInfo: any[], start: number, end: number) {
  // Mutable recipes and public callers may edit in place. Cache only immutable
  // committed lists; Immer gives any edited list a fresh identity.
  if (!Object.isFrozen(borderInfo) || borderInfo.length < 1000)
    return borderInfo;
  let index = borderRowIndexes.get(borderInfo);
  if (!index) {
    index = { rows: new Map(), ranges: [] };
    borderInfo.forEach((entry, i) => {
      if (entry.rangeType !== "cell") index!.ranges.push(i);
      else {
        const r = entry.value.row_index;
        let entries = index!.rows.get(r);
        if (!entries) {
          entries = [];
          index!.rows.set(r, entries);
        }
        entries.push(i);
      }
    });
    borderRowIndexes.set(borderInfo, index);
  }
  if (end - start + 1 >= index.rows.size) return borderInfo;
  const candidates = index.ranges.slice();
  for (let r = start; r <= end; r += 1) {
    const entries = index.rows.get(r);
    if (entries) entries.forEach((i) => candidates.push(i));
  }
  candidates.sort((a, b) => a - b);
  return candidates.map((i) => borderInfo[i]);
}

type BorderLine = { color: string; style: string | number };
type Side = "l" | "r" | "t" | "b";
type Merge = { r: number; c: number; rs: number; cs: number };
/** The visible borders of a cell; `s` is the diagonal down, `u` the one up. */
type CellBorders = {
  [side in Side]?: BorderLine | null;
} & { [diagonal in "s" | "u"]?: BorderLine & { merge?: Merge } };

/** What lies across each side: row and column offset, and its facing side. */
const ACROSS: Record<Side, [number, number, Side]> = {
  l: [0, -1, "r"],
  r: [0, 1, "l"],
  t: [-1, 0, "b"],
  b: [1, 0, "t"],
};

/** Which edges of a range a border type draws. */
export const BORDER_TYPE_EDGES: Record<
  string,
  { outer: readonly Side[]; rows: boolean; columns: boolean }
> = {
  "border-all": { outer: ["t", "b", "l", "r"], rows: true, columns: true },
  "border-outside": {
    outer: ["t", "b", "l", "r"],
    rows: false,
    columns: false,
  },
  "border-inside": { outer: [], rows: true, columns: true },
  "border-horizontal": { outer: [], rows: true, columns: false },
  "border-vertical": { outer: [], rows: false, columns: true },
  "border-top": { outer: ["t"], rows: false, columns: false },
  "border-bottom": { outer: ["b"], rows: false, columns: false },
  "border-left": { outer: ["l"], rows: false, columns: false },
  "border-right": { outer: ["r"], rows: false, columns: false },
};

/**
 * Finds the merged area of a cell. Imported sheets may only mark the first
 * cell of an area, so the areas themselves are indexed by row on demand.
 */
function mergeLookup(
  data: CellMatrix,
  merges: Record<string, Merge> | undefined,
  rowStart: number,
  rowEnd: number
) {
  let byRow: Map<number, Merge[]> | undefined;
  return (r: number, c: number): Merge | undefined => {
    if (!merges) return undefined;
    const mc = peekCell(data, r, c)?.mc;
    if (mc) return merges[`${mc.r}_${mc.c}`];
    if (!byRow) {
      byRow = new Map();
      const keys = Object.keys(merges);
      for (let i = 0; i < keys.length; i += 1) {
        const m = merges[keys[i]];
        const last = Math.min(m.r + m.rs - 1, rowEnd + 1);
        for (let row = Math.max(m.r, rowStart - 1); row <= last; row += 1) {
          const list = byRow.get(row);
          if (list) list.push(m);
          else byRow.set(row, [m]);
        }
      }
    }
    return byRow.get(r)?.find((m) => c >= m.c && c < m.c + m.cs);
  };
}

export function getBorderInfoComputeRange(
  ctx: Context,
  dataset_row_st: number,
  dataset_row_ed: number,
  dataset_col_st: number,
  dataset_col_ed: number,
  sheetId?: string,
  withHidden = false,
  /** only the lines a cell has itself, not those of the cells next to it */
  own = false
) {
  const computed: Record<string, any> = {};

  let cfg: any;
  let data: CellMatrix | null | undefined;
  if (!sheetId) {
    cfg = ctx.config;
    data = getFlowdata(ctx);
  } else {
    const index = getSheetIndex(ctx, sheetId);
    if (_.isNil(index)) return computed;
    cfg = ctx.luckysheetfile[index].config;
    data = ctx.luckysheetfile[index].data;
  }
  if (!data || !cfg) return computed;

  let { borderInfo } = cfg;

  borderInfo = bordersInRows(borderInfo ?? [], dataset_row_st, dataset_row_ed);
  if (cfg.sourceBorders) {
    const source: any[] = [];
    for (let r = dataset_row_st; r <= dataset_row_ed; r += 1) {
      if (!withHidden && cfg.rowhidden?.[r] != null) continue;
      for (let c = dataset_col_st; c <= dataset_col_ed; c += 1) {
        if (!withHidden && cfg.colhidden?.[c] != null) continue;
        const edges = peekCell(data, r, c)?.sourceBorder;
        if (edges)
          source.push({
            rangeType: "cell",
            value: { ...edges, row_index: r, col_index: c },
          });
      }
    }
    borderInfo = source.concat(borderInfo);
  }
  if (!borderInfo.length) return computed;

  const rowHidden = (r: number) => !withHidden && !_.isNil(cfg.rowhidden?.[r]);
  const inWindow = (r: number, c: number) =>
    r >= dataset_row_st &&
    r <= dataset_row_ed &&
    c >= dataset_col_st &&
    c <= dataset_col_ed;
  const mergeOf = mergeLookup(data, cfg.merge, dataset_row_st, dataset_row_ed);
  /** Whether a side of a cell is an edge: not inside a merged area. */
  const isEdge = (r: number, c: number, side: Side) => {
    const m = mergeOf(r, c);
    if (!m) return true;
    if (side === "l") return c === m.c;
    if (side === "r") return c === m.c + m.cs - 1;
    if (side === "t") return r === m.r;
    return r === m.r + m.rs - 1;
  };
  const entryOf = (r: number, c: number): CellBorders => {
    const key = `${r}_${c}`;
    if (computed[key] === undefined) computed[key] = {};
    return computed[key];
  };
  /** The last line drawn on an edge shows on both cells that share it. */
  const setSide = (r: number, c: number, side: Side, line: BorderLine) => {
    if (!inWindow(r, c) || rowHidden(r) || !isEdge(r, c, side)) return;
    entryOf(r, c)[side] = { ...line };
    const [dr, dc, facing] = ACROSS[side];
    const next = own ? null : computed[`${r + dr}_${c + dc}`];
    if (next && isEdge(r + dr, c + dc, facing)) next[facing] = { ...line };
  };

  for (let i = 0; i < borderInfo.length; i += 1) {
    const { rangeType } = borderInfo[i];

    if (rangeType === "range") {
      const { borderType, color, style } = borderInfo[i];
      const line = { color, style };
      const ranges: any[] = borderInfo[i].range ?? [];

      for (let j = 0; j < ranges.length; j += 1) {
        const [r1, r2] = ranges[j].row;
        const [c1, c2] = ranges[j].column;
        const top = Math.max(r1, dataset_row_st);
        const bottom = Math.min(r2, dataset_row_ed);
        const left = Math.max(c1, dataset_col_st);
        const right = Math.min(c2, dataset_col_ed);

        if (borderType === "border-slash") {
          let r = ranges[j].row_focus ?? r1;
          let c = ranges[j].column_focus ?? c1;
          const m = mergeOf(r, c);
          if (m) {
            // a merged area has one diagonal, kept while it is partly visible
            r = Math.max(m.r, dataset_row_st);
            c = Math.max(m.c, dataset_col_st);
          }
          if (inWindow(r, c) && !rowHidden(r)) {
            entryOf(r, c).s = m ? { ...line, merge: m } : line;
          }
        } else if (top > bottom || left > right) {
          continue;
        } else if (borderType === "border-none") {
          for (let r = top; r <= bottom; r += 1) {
            if (rowHidden(r)) continue;
            for (let c = left; c <= right; c += 1) {
              delete computed[`${r}_${c}`];
              if (r === r1) delete computed[`${r - 1}_${c}`]?.b;
              if (r === r2) delete computed[`${r + 1}_${c}`]?.t;
              if (c === c1) delete computed[`${r}_${c - 1}`]?.r;
              if (c === c2) delete computed[`${r}_${c + 1}`]?.l;
            }
          }
        } else if (BORDER_TYPE_EDGES[borderType]) {
          const { outer, rows, columns } = BORDER_TYPE_EDGES[borderType];
          const draw = (r: number, c: number) => {
            if (r === r1 ? outer.includes("t") : rows) setSide(r, c, "t", line);
            if (r === r2 ? outer.includes("b") : rows) setSide(r, c, "b", line);
            if (c === c1 ? outer.includes("l") : columns)
              setSide(r, c, "l", line);
            if (c === c2 ? outer.includes("r") : columns)
              setSide(r, c, "r", line);
          };
          for (let r = top; r <= bottom; r += 1) {
            if (rows || columns || r === r1 || r === r2) {
              for (let c = left; c <= right; c += 1) draw(r, c);
            } else {
              // only the ends of the row are edges
              if (left === c1) draw(r, c1);
              if (right === c2 && c2 !== c1) draw(r, c2);
            }
          }
        }
      }
    } else if (rangeType === "cell") {
      const { value } = borderInfo[i] as any;
      const r = value.row_index;
      const c = value.col_index;
      if (!inWindow(r, c) || rowHidden(r)) continue;

      const sides = ["l", "r", "t", "b"] as const;
      const diagonals = (["s", "u"] as const).filter(
        (side) => !_.isNil(value[side])
      );
      if (
        diagonals.length === 0 &&
        sides.every((side) => _.isNil(value[side]))
      ) {
        delete computed[`${r}_${c}`];
        continue;
      }
      const entry = entryOf(r, c);
      sides.forEach((side) => {
        const line = value[side];
        if (_.isNil(line) || !isEdge(r, c, side)) entry[side] = null;
        else setSide(r, c, side, { color: line.color, style: line.style });
      });
      if (diagonals.length === 0) continue;
      const m = mergeOf(r, c);
      const first =
        !m ||
        (r === Math.max(m.r, dataset_row_st) &&
          c === Math.max(m.c, dataset_col_st));
      diagonals.forEach((side) => {
        const { color, style } = value[side];
        if (first)
          entry[side] = m ? { color, style, merge: m } : { color, style };
      });
    }
  }

  return computed;
}

/** The borders of every cell of a sheet, those of hidden rows included. */
export function getBorderInfoCompute(
  ctx: Context,
  sheetId?: string,
  own = false
) {
  const index = sheetId === undefined ? null : getSheetIndex(ctx, sheetId);
  const data =
    index == null ? getFlowdata(ctx) : ctx.luckysheetfile[index].data;
  if (!data?.length || (sheetId !== undefined && index == null)) return {};
  return getBorderInfoComputeRange(
    ctx,
    0,
    data.length - 1,
    0,
    data[0].length - 1,
    sheetId,
    true,
    own
  );
}
