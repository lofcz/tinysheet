/**
 * Insert or delete cells, shifting the neighbouring cells (Excel's Insert >
 * Shift cells down / right and Delete > Shift cells up / left).
 *
 * Only the cells in the column band (for up/down) or the row band (for
 * left/right) of the range move. Formulas everywhere are rewritten with the
 * same rules as Excel (see refAdjust.ts), and cell-keyed data follows the
 * cells: merges, data validation, hyperlinks, borders, conditional-format
 * and alternating-colour ranges, the filter range and the calc chain.
 * Defined names, tables, charts and note boxes follow through the reference
 * adjusters (modelSync.ts).
 */
import _ from "lodash";
import { moveHiddenButtons } from "./filterButtons";
import { checkPivotReports, checkProtection } from "./protection";
import type { Context } from "../context";
import { locale } from "../locale";
import type { Cell, Sheet } from "../types";
import { getSheetIndex } from "../utils";
import { keepCFFormulas } from "./cfManage";
import { delFunctionGroup, groupValuesRefresh } from "./formula";
import { formatsOf } from "./merge";
import {
  borderEntriesForCell,
  borderTypesOfPart,
  liveSheetConfig,
} from "./moveCells";
import {
  adjustRangeForChange,
  adjustReferences,
  recalcAfterStructuralChange,
  ReferenceChange,
} from "./refAdjust";
import { expandRowsAndColumns } from "./sheet";
import { getBorderInfoComputeRange } from "./border";
import { checkDataTables } from "./dataTableMoves";
// eslint-disable-next-line import/no-cycle
import { onSpillStructureChange } from "./spill";
import { filterOwnedRows, shiftCellsBreaksTable } from "./tables";
import "./modelSync";

type Rect = { row: [number, number]; column: [number, number] };

type ShiftSpec = {
  insert: boolean;
  /** true: cells move along rows (down/up); false: along columns */
  vertical: boolean;
  range: Rect;
};

/**
 * `rect` after the shift, in the parts it is split into: where each was and
 * where it goes. Only the part inside the shifted band moves (conditional
 * formats and borders, Excel); parts that are deleted disappear.
 */
function shiftParts(
  rect: Rect,
  change: ReferenceChange,
  sheetId: string,
  spec: ShiftSpec
): { from: Rect; to: Rect }[] {
  const whole = [{ from: rect, to: rect }];
  const key = spec.vertical ? "column" : "row";
  const band = spec.range[key];
  const span = rect[key];
  const lo = Math.max(span[0], band[0]);
  const hi = Math.min(span[1], band[1]);
  if (lo > hi) return whole;
  const mid: Rect = { ...rect, [key]: [lo, hi] };
  const moved = adjustRangeForChange(mid, change, sheetId);
  const same = (a: Rect | null) =>
    a != null &&
    a.row[0] === mid.row[0] &&
    a.row[1] === mid.row[1] &&
    a.column[0] === mid.column[0] &&
    a.column[1] === mid.column[1];
  if (same(moved)) return whole;
  const parts: { from: Rect; to: Rect }[] = [];
  const stays = (from: Rect) => parts.push({ from, to: from });
  if (span[0] < band[0]) stays({ ...rect, [key]: [span[0], band[0] - 1] });
  if (moved) parts.push({ from: mid, to: moved });
  if (span[1] > band[1]) stays({ ...rect, [key]: [band[1] + 1, span[1]] });
  return parts;
}

/**
 * The autofilter range follows the shift when it lies in the shifted band
 * (its column filters move with their columns, hidden-row marks with their
 * rows); it is removed when all its cells are deleted.
 */
function shiftFilter(
  ctx: Context,
  file: Sheet,
  change: ReferenceChange,
  spec: ShiftSpec,
  map: (r: number, c: number) => [number, number] | null
) {
  const sel = file.filter_select;
  if (!sel || !sel.row || !sel.column) return;
  const rect: Rect = {
    row: [sel.row[0], sel.row[1]],
    column: [sel.column[0], sel.column[1]],
  };
  const key = spec.vertical ? "column" : "row";
  const band = spec.range[key];
  if (rect[key][0] < band[0] || rect[key][1] > band[1]) return;
  const next = adjustRangeForChange(rect, change, file.id!);
  if (
    next &&
    next.row[0] === rect.row[0] &&
    next.row[1] === rect.row[1] &&
    next.column[0] === rect.column[0] &&
    next.column[1] === rect.column[1]
  ) {
    return;
  }
  if (!next) {
    file.filter_select = undefined;
    file.filter = undefined;
  } else {
    file.filter_select = moveHiddenButtons(
      sel,
      { row: next.row, column: next.column },
      (c) => map(rect.row[0], c)?.[1] ?? null
    );
    if (file.filter) {
      const filter: Record<string, any> = {};
      _.forEach(file.filter, (item) => {
        if (!item) return;
        // a column's position: its header cell
        const to = map(rect.row[0], item.cindex);
        if (!to) return;
        const rowhidden: Record<string, number> = {};
        _.forEach(item.rowhidden, (v, n) => {
          const moved = map(Number(n), item.cindex);
          if (moved) rowhidden[moved[0]] = v as number;
        });
        const cindex = to[1];
        filter[cindex - next.column[0]] = {
          ...item,
          rowhidden: spec.vertical ? rowhidden : item.rowhidden,
          cindex,
          str: next.row[0],
          edr: next.row[1],
          stc: next.column[0],
          edc: next.column[1],
        };
      });
      file.filter = filter;
    }
  }
  if (file.id === ctx.currentSheetId) {
    ctx.luckysheet_filter_save = file.filter_select;
    ctx.filter = file.filter ?? {};
  }
}

/** Where cell (r, c) goes; null when it is deleted. */
function cellMapper(spec: ShiftSpec) {
  const { range, insert, vertical } = spec;
  const [b1, b2] = vertical ? range.column : range.row;
  const [s1, s2] = vertical ? range.row : range.column;
  const n = s2 - s1 + 1;
  return (r: number, c: number): [number, number] | null => {
    const band = vertical ? c : r;
    const pos = vertical ? r : c;
    if (band < b1 || band > b2) return [r, c];
    let next = pos;
    if (insert) {
      if (pos >= s1) next = pos + n;
    } else if (pos >= s1 && pos <= s2) {
      return null;
    } else if (pos > s2) next = pos - n;
    return vertical ? [next, c] : [r, next];
  };
}

/**
 * Whether a merged area straddles the band edge (Excel refuses the shift:
 * "This operation will cause some merged cells to unmerge").
 */
function mergeBlocks(
  merge: Record<string, { r: number; c: number; rs: number; cs: number }>,
  spec: ShiftSpec
) {
  const { range, vertical } = spec;
  const [b1, b2] = vertical ? range.column : range.row;
  const s1 = vertical ? range.row[0] : range.column[0];
  const s2 = vertical ? range.row[1] : range.column[1];
  return _.some(merge, (mc) => {
    const m1 = vertical ? mc.c : mc.r;
    const m2 = vertical ? mc.c + mc.cs - 1 : mc.r + mc.rs - 1;
    const p1 = vertical ? mc.r : mc.c;
    const p2 = vertical ? mc.r + mc.rs - 1 : mc.c + mc.cs - 1;
    const inBand = m1 >= b1 && m2 <= b2;
    const touchesBand = m2 >= b1 && m1 <= b2;
    // affected part of the sheet: the band from the range start onwards
    const affected = p2 >= s1;
    if (!affected || !touchesBand) return false;
    if (!inBand) return true;
    // a merge crossing the start of the range would be split
    if (p1 < s1 && p2 >= s1) return true;
    // deleting part of a merge
    if (!spec.insert && p1 <= s2 && p2 > s2 && p1 >= s1) return true;
    return false;
  });
}

function shiftCells(ctx: Context, sheetId: string, spec: ShiftSpec) {
  const idx = getSheetIndex(ctx, sheetId);
  if (idx == null) return false;
  const file = ctx.luckysheetfile[idx];
  const d = file.data;
  if (!d || d.length === 0) return false;
  const cfg = liveSheetConfig(ctx, sheetId);
  const { vertical, insert } = spec;
  // only the part of the range on the sheet has cells to shift
  const onSheet = ([from, to]: [number, number], size: number) =>
    [from, Math.min(to, size - 1)] as [number, number];
  const range: Rect = {
    row:
      insert && vertical ? spec.range.row : onSheet(spec.range.row, d.length),
    column:
      insert && !vertical
        ? spec.range.column
        : onSheet(spec.range.column, d[0].length),
  };
  if (range.row[0] > range.row[1] || range.column[0] > range.column[1]) {
    return false;
  }
  spec = { ...spec, range };
  if (mergeBlocks(cfg.merge || {}, spec)) throw new Error("partMC");
  // "This operation is not allowed. The operation is attempting to shift
  // cells in a table on your worksheet." (Excel)
  let shift: "down" | "up" | "right" | "left" = insert ? "right" : "left";
  if (vertical) shift = insert ? "down" : "up";
  if (shiftCellsBreaksTable(ctx, sheetId, range, shift)) {
    throw new Error("tableShift");
  }

  const change: ReferenceChange = insert
    ? {
        type: "insertCells",
        sheetId,
        range,
        shift: vertical ? "down" : "right",
      }
    : {
        type: "deleteCells",
        sheetId,
        range,
        shift: vertical ? "up" : "left",
      };
  if (!checkDataTables(ctx, change)) return false;
  // results still to be written go to the cells before those move
  groupValuesRefresh(ctx);

  const [b1, b2] = vertical ? range.column : range.row;
  const [s1, s2] = vertical ? range.row : range.column;
  const n = s2 - s1 + 1;
  const map = cellMapper(spec);

  // make room so that no cell is pushed off the grid
  if (insert) {
    let last = -1;
    for (let b = b1; b <= b2; b += 1) {
      const size = vertical ? d.length : d[0].length;
      for (let p = size - 1; p >= s1; p -= 1) {
        const cell = vertical ? d[p]?.[b] : d[b]?.[p];
        if (cell != null) {
          last = Math.max(last, p);
          break;
        }
      }
    }
    file.sparklineGroups?.forEach(({ sparklines }) =>
      sparklines.forEach(({ r, c }) => {
        const [band, at] = vertical ? [c, r] : [r, c];
        if (band >= b1 && band <= b2 && at >= s1) last = Math.max(last, at);
      })
    );
    Object.keys(file.hyperlink ?? {}).forEach((key) => {
      const [r, c] = key.split("_").map(Number);
      const [band, at] = vertical ? [c, r] : [r, c];
      if (band >= b1 && band <= b2 && at >= s1) last = Math.max(last, at);
    });
    file.dataTables?.forEach(({ range: { row, column } }) => {
      const [band, along] = vertical ? [column, row] : [row, column];
      if (band[1] >= b1 && band[1] <= b2 && along[1] >= s1) {
        last = Math.max(last, along[1]);
      }
    });
    const areas: { row: number[]; column: number[] }[] = (
      file.tables ?? []
    ).map((table) => table.range);
    if (file.filter_select) areas.push(file.filter_select);
    areas.forEach(({ row, column }) => {
      const [band, along] = vertical ? [column, row] : [row, column];
      if (band[0] >= b1 && band[1] <= b2 && along[1] >= s1) {
        last = Math.max(last, along[1]);
      }
    });
    const size = vertical ? d.length : d[0].length;
    const need = Math.max(last + n + 1, s2 + 1) - size;
    if (need > 0) {
      expandRowsAndColumns(d, vertical ? need : 0, vertical ? 0 : need);
    }
  }

  // rules without a cell to push further end at the edge of the sheet, unless
  // they were made to reach beyond it (whole columns)
  const alongKey = vertical ? "row" : "column";
  const edge = (vertical ? d.length : d[0].length) - 1;
  const cutAtEdge = <R extends { row: number[]; column: number[] }>(
    to: R,
    from: { row: number[]; column: number[] }
  ): R | null => {
    const last = Math.max(edge, from[alongKey][1]);
    const [start, end] = to[alongKey];
    if (!insert || end <= last) return to;
    return start > last ? null : { ...to, [alongKey]: [start, last] };
  };

  const placeCFFormulas = insert
    ? undefined
    : keepCFFormulas(
        ctx,
        file,
        change,
        vertical ? "row" : "column",
        { start: s1, end: s2 },
        [b1, b2]
      );
  adjustReferences(ctx, change);
  placeCFFormulas?.();

  // new cells take after the one above or left of them (Excel)
  const inherits = insert && s1 > 0;
  const before = (b: number): [number, number] =>
    vertical ? [s1 - 1, b] : [b, s1 - 1];
  const newBorders: any[] = [];
  if (inherits && (cfg.borderInfo?.length || cfg.sourceBorders)) {
    const [r1, c1] = before(b1);
    const [r2, c2] = before(b2);
    const lines = getBorderInfoComputeRange(
      ctx,
      r1,
      r2,
      c1,
      c2,
      sheetId === ctx.currentSheetId ? undefined : sheetId,
      true
    );
    for (let b = b1; b <= b2; b += 1) {
      for (let p = s1; p <= s2; p += 1) {
        const [r, c] = vertical ? [p, b] : [b, p];
        const entries = borderEntriesForCell(lines[before(b).join("_")], r, c);
        newBorders.push(...entries);
        // a range that grows over the new cell draws nothing there either
        if (entries.length === 0) {
          newBorders.push({
            rangeType: "cell",
            value: { row_index: r, col_index: c },
          });
        }
      }
    }
  }

  // formulas of deleted cells go away
  if (!insert) {
    for (let r = range.row[0]; r <= range.row[1]; r += 1) {
      for (let c = range.column[0]; c <= range.column[1]; c += 1) {
        if (d[r]?.[c]?.f) delFunctionGroup(ctx, r, c, sheetId);
      }
    }
  }

  // move the cells of the band
  const size = vertical ? d.length : d[0].length;
  for (let b = b1; b <= b2; b += 1) {
    const line: (Cell | null)[] = [];
    for (let p = 0; p < size; p += 1) {
      line.push((vertical ? d[p]?.[b] : d[b]?.[p]) ?? null);
    }
    let next: (Cell | null)[];
    if (insert) {
      const formats = inherits ? formatsOf(line[s1 - 1] ?? {}) : {};
      next = [
        ...line.slice(0, s1),
        ..._.times(n, () => (_.isEmpty(formats) ? null : _.cloneDeep(formats))),
        ...line.slice(s1, size - n),
      ];
    } else {
      next = [
        ...line.slice(0, s1),
        ...line.slice(s2 + 1),
        ...new Array(n).fill(null),
      ];
    }
    for (let p = s1; p < size; p += 1) {
      const cell = next[p];
      if (cell?.mc) {
        const to = map(cell.mc.r, cell.mc.c);
        if (to) cell.mc = { ...cell.mc, r: to[0], c: to[1] };
      }
      if (vertical) d[p][b] = cell;
      else d[b][p] = cell;
    }
  }

  // cell-keyed data
  const remapKeys = (obj: Record<string, any> | undefined) => {
    if (!obj) return obj;
    const out: Record<string, any> = {};
    Object.keys(obj).forEach((key) => {
      const [r, c] = key.split("_").map(Number);
      const to = map(r, c);
      if (to) out[`${to[0]}_${to[1]}`] = obj[key];
    });
    return out;
  };
  if (cfg.merge) {
    const merge: typeof cfg.merge = {};
    _.forEach(cfg.merge, (mc) => {
      const to = map(mc.r, mc.c);
      if (to) merge[`${to[0]}_${to[1]}`] = { ...mc, r: to[0], c: to[1] };
    });
    cfg.merge = merge;
  }
  if (file.dataVerification) {
    const rules = remapKeys(
      _.pickBy(file.dataVerification, (_rule, key) => {
        const [row, column] = key.split("_").map((k) => [+k, +k]);
        const from = { row, column };
        const to = map(row[0], column[0]);
        return (
          !to ||
          cutAtEdge({ row: [to[0], to[0]], column: [to[1], to[1]] }, from)
        );
      })
    )!;
    for (let b = b1; inherits && b <= b2; b += 1) {
      const rule = rules[before(b).join("_")];
      if (!rule) continue;
      for (let p = s1; p <= s2; p += 1) {
        rules[vertical ? `${p}_${b}` : `${b}_${p}`] = _.omit(rule, "checked");
      }
    }
    file.dataVerification = rules;
  }
  if (file.hyperlink) file.hyperlink = remapKeys(file.hyperlink);

  if (cfg.borderInfo) {
    const borders: any[] = [];
    cfg.borderInfo.forEach((b: any) => {
      if (b.rangeType === "cell") {
        const to = map(b.value.row_index, b.value.col_index);
        if (to) {
          borders.push({
            ...b,
            value: { ...b.value, row_index: to[0], col_index: to[1] },
          });
        }
      } else if (b.rangeType === "range") {
        // an outline of the whole is no outline of its parts
        const byType = new Map<string, Rect[]>();
        (b.range || []).forEach((rg: Rect) =>
          shiftParts(rg, change, sheetId, spec).forEach(({ from, to }) =>
            borderTypesOfPart(b.borderType, rg, from).forEach((type) => {
              const moved = byType.get(type);
              if (moved) moved.push(to);
              else byType.set(type, [to]);
            })
          )
        );
        byType.forEach((range, borderType) =>
          borders.push({ ...b, borderType, range })
        );
      } else borders.push(b);
    });
    cfg.borderInfo = borders;
  }
  if (newBorders.length > 0) {
    cfg.borderInfo = [...(cfg.borderInfo ?? []), ...newBorders];
  }

  const cf = file.luckysheet_conditionformat_save;
  if (cf && cf.length > 0) {
    // applies-to ranges: the part in the shifted band moves (Excel splits
    // a range that is wider than the band)
    file.luckysheet_conditionformat_save = cf
      .map((rule: any) => ({
        ...rule,
        cellrange: (rule.cellrange || []).flatMap((rg: Rect) =>
          shiftParts(rg, change, sheetId, spec).flatMap(
            ({ to }) => cutAtEdge(to, rg) ?? []
          )
        ),
      }))
      .filter((rule: any) => rule.cellrange.length > 0);
  }

  const af = file.luckysheet_alternateformat_save;
  if (af && af.length > 0) {
    // alternating colours are one rectangle: it moves when it lies in the
    // shifted band, as the filter range does
    file.luckysheet_alternateformat_save = af
      .map((item: any) => {
        const rg = item?.cellrange;
        if (!rg) return item;
        const key = vertical ? "column" : "row";
        const band = range[key];
        if (rg[key][0] < band[0] || rg[key][1] > band[1]) return item;
        const moved = adjustRangeForChange(rg, change, sheetId);
        const next = moved && cutAtEdge(moved, rg);
        return next ? { ...item, cellrange: next } : null;
      })
      .filter(Boolean);
  }

  const filtered = file.filter;
  shiftFilter(ctx, file, change, spec, map);
  if (file.filter !== filtered) {
    // the rows its filter hid are shown again, those it now hides are hidden
    const released = Object.keys(
      filterOwnedRows({ filter: filtered } as Sheet)
    );
    const { advancedFilter } = file;
    const kept = filterOwnedRows(file);
    advancedFilter?.hidden.forEach((r) => {
      kept[r] = 0;
    });
    cfg.rowhidden = { ..._.omit(cfg.rowhidden, released), ...kept };
  }

  if (file.calcChain) {
    file.calcChain = file.calcChain
      .map((calc: any) => {
        const to = map(calc.r, calc.c);
        return to ? { ...calc, r: to[0], c: to[1] } : null;
      })
      .filter(Boolean) as any[];
  }

  file.config = cfg;
  if (sheetId === ctx.currentSheetId) ctx.config = cfg;
  recalcAfterStructuralChange(ctx);
  onSpillStructureChange(ctx, sheetId);
  return true;
}

/** Whether a read-only row, column or cell of the sheet lies in `band`. */
function holdsReadOnly(
  ctx: Context,
  sheetId: string,
  band: { row: number[]; column: number[] }
) {
  const index = getSheetIndex(ctx, sheetId);
  const cfg =
    sheetId === ctx.currentSheetId
      ? ctx.config
      : index == null
        ? undefined
        : ctx.luckysheetfile[index].config;
  const inside = ([from, to]: number[], i: number) => i >= from && i <= to;
  return (
    _.some(cfg?.rowReadOnly, (v, r) => !!v && inside(band.row, Number(r))) ||
    _.some(cfg?.colReadOnly, (v, c) => !!v && inside(band.column, Number(c))) ||
    _.some(cfg?.cellReadOnly, (v, key) => {
      const [r, c] = key.split("_").map(Number);
      return !!v && inside(band.row, r) && inside(band.column, c);
    })
  );
}

/**
 * The cells of `range` and those that shift with them are not read-only and
 * hold no part of a report.
 */
function canShift(
  ctx: Context,
  sheetId: string,
  range: { row: number[]; column: number[] },
  vertical: boolean,
  remove: boolean
) {
  const band = vertical
    ? { row: [range.row[0], Infinity], column: range.column }
    : { row: range.row, column: [range.column[0], Infinity] };
  if (ctx.allowEdit === false || holdsReadOnly(ctx, sheetId, band)) {
    ctx.warnDialog = locale(ctx).generalDialog.readOnlyError;
    return false;
  }
  return (
    checkPivotReports(ctx, [band], sheetId, { sheetId, range: band }) &&
    (!remove || checkPivotReports(ctx, [range], sheetId, { sheetId, range }))
  );
}

/**
 * Insert blank cells in `range`, shifting the cells below it down or the
 * cells to its right right. Throws Error("partMC") when a merged area would
 * be split.
 */
export function insertCells(
  ctx: Context,
  range: { row: number[]; column: number[] },
  shift: "down" | "right",
  sheetId: string = ctx.currentSheetId
) {
  if (!checkProtection(ctx, "protected", null, sheetId)) return false;
  if (!canShift(ctx, sheetId, range, shift === "down", false)) return false;
  return shiftCells(ctx, sheetId, {
    insert: true,
    vertical: shift === "down",
    range: {
      row: [range.row[0], range.row[1]],
      column: [range.column[0], range.column[1]],
    },
  });
}

/**
 * Delete the cells in `range`, shifting the cells below it up or the cells
 * to its right left. References to deleted cells become #REF!. Throws
 * Error("partMC") when a merged area would be split.
 */
export function deleteCells(
  ctx: Context,
  range: { row: number[]; column: number[] },
  shift: "up" | "left",
  sheetId: string = ctx.currentSheetId
) {
  if (!checkProtection(ctx, "protected", null, sheetId)) return false;
  if (!canShift(ctx, sheetId, range, shift === "up", true)) return false;
  return shiftCells(ctx, sheetId, {
    insert: false,
    vertical: shift === "up",
    range: {
      row: [range.row[0], range.row[1]],
      column: [range.column[0], range.column[1]],
    },
  });
}
