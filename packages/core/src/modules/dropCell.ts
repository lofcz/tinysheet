import _ from "lodash";
import { checkProtection } from "./protection";

import { Context, getFlowdata } from "../context";
import { Cell, CellMatrix, Freezen, Rect, Sheet, SingleRange } from "../types";
import { colLocation, getGridPoint, rowLocation } from "./location";
import { getSheetIndex, isAllowEdit } from "../utils";
import { getBorderInfoCompute } from "./border";
import { setCellValue } from "./cell";
import { moveCFRuleTo, subtractCFRange } from "./cfManage";
import { cleanCFRanges } from "./cfRules";
import { peekCell } from "./dependencyGraph";
import { checkEditGuards } from "./extensions";
import type { CFRule } from "./cfTypes";
import { rowsHiddenByFilter, skippedRanges } from "./filteredRows";
import * as formula from "./formula";
import {
  fixColumnStyleOverflowInFreeze,
  fixRowStyleOverflowInFreeze,
  normalizeSelection,
} from "./selection";
import { jfrefreshgrid } from "./refresh";
import type { SpillCell } from "./formulaFunctions";
import { reconcileSpills } from "./spill";
import { classifyFillValue, FillSource, generateFillSeries } from "./autofill";
import { cellHasValue } from "./navigation";
import { noteEntries } from "./groupEntries";

export {
  generateFillSeries,
  setCustomFillLists,
  getCustomFillLists,
} from "./autofill";

function toPx(v: number) {
  return `${v}px`;
}

export const dropCellCache: Record<string, any> = {
  copyRange: {},
  applyRange: {},
  // 0 copy cells, 1 fill series, 2 formats only, 3 values only, 4 days,
  // 5 weekdays, 6 months, 7 years, 8 series (legacy Chinese numbers),
  // 9 growth trend. See FillType in ./autofill.
  applyType: null,
  direction: null, // down / right / up / left
  ctrlKey: false, // Ctrl (Option on Mac) held on release: toggles copy/series
  // where the drag of the fill handle began: the pointer, and how far past the
  // corner of the selection it was
  start: null,
};

export function showDropCellSelection(
  { width, height, top, left }: Rect,
  container: HTMLDivElement
) {
  const selectedExtend = container.querySelector(
    ".fortune-cell-selected-extend"
  ) as HTMLDivElement;
  if (selectedExtend) {
    selectedExtend.style.left = toPx(left);
    selectedExtend.style.width = toPx(width);
    selectedExtend.style.top = toPx(top);
    selectedExtend.style.height = toPx(height);
    selectedExtend.style.display = "block";
  }
}

export function hideDropCellSelection(container: HTMLDivElement) {
  const selectedExtend = container.querySelector(
    ".fortune-cell-selected-extend"
  ) as HTMLDivElement;
  if (selectedExtend) {
    selectedExtend.style.display = "none";
  }
}

/** The pointer is on the fill handle until it moved this far (px). */
const FILL_DRAG_THRESHOLD = 4;
/** The fill handle reaches at most this far (px) past the corner. */
const FILL_HANDLE_REACH = 5;

type FillDrop = SingleRange & {
  direction: "up" | "down" | "left" | "right";
  applyRange: SingleRange;
};

/**
 * The cells a drag of the fill handle fills: rows or columns next to the
 * selection, whichever the pointer is further into. The drag moves the corner
 * of the selection, so it does not matter where the handle was grabbed. Null
 * while the pointer is on the handle or inside the selection.
 */
function fillDropAt(
  ctx: Context,
  e: MouseEvent,
  container: HTMLDivElement,
  freeze?: Freezen
): FillDrop | null {
  const last = _.last(ctx.luckysheet_select_save);
  const { start } = dropCellCache;
  if (
    !last ||
    !start ||
    Math.max(Math.abs(e.clientX - start.x), Math.abs(e.clientY - start.y)) <
      FILL_DRAG_THRESHOLD
  ) {
    return null;
  }
  const [r1, r2] = last.row;
  const [c1, c2] = last.column;
  // past the grid's edge (auto-scrolling): the last visible row / column
  const { x, y } = getGridPoint(ctx, freeze, e, container, {
    clamp: true,
    anchorRow: r1,
    anchorCol: c1,
  });
  const row = rowLocation(Math.max(0, y - start.dy), ctx.visibledatarow)[2];
  const column = colLocation(
    Math.max(0, x - start.dx),
    ctx.visibledatacolumn
  )[2];
  const rows = Math.max(r1 - row, row - r2, 0);
  const columns = Math.max(c1 - column, column - c2, 0);
  if (rows === 0 && columns === 0) return null;
  if (rows > columns) {
    return row < r1
      ? {
          direction: "up",
          applyRange: { row: [row, r1 - 1], column: [c1, c2] },
          row: [row, r2],
          column: [c1, c2],
        }
      : {
          direction: "down",
          applyRange: { row: [r2 + 1, row], column: [c1, c2] },
          row: [r1, row],
          column: [c1, c2],
        };
  }
  return column < c1
    ? {
        direction: "left",
        applyRange: { row: [r1, r2], column: [column, c1 - 1] },
        row: [r1, r2],
        column: [column, c2],
      }
    : {
        direction: "right",
        applyRange: { row: [r1, r2], column: [c2 + 1, column] },
        row: [r1, r2],
        column: [c1, column],
      };
}

/** Outlines the selection with the cells a release would fill. */
function outlineFill(
  ctx: Context,
  range: SingleRange,
  container: HTMLDivElement,
  freeze?: Freezen
) {
  const [r1, r2] = range.row;
  const [c1, c2] = range.column;
  const top = r1 === 0 ? 0 : ctx.visibledatarow[r1 - 1];
  const left = c1 === 0 ? 0 : ctx.visibledatacolumn[c1 - 1];
  showDropCellSelection(
    {
      top,
      left,
      height: ctx.visibledatarow[r2] - top - 1,
      width: ctx.visibledatacolumn[c2] - left - 1,
      ..._.omit(fixRowStyleOverflowInFreeze(ctx, r1, r2, freeze), "display"),
      ..._.omit(fixColumnStyleOverflowInFreeze(ctx, c1, c2, freeze), "display"),
    },
    container
  );
}

export function createDropCellRange(
  ctx: Context,
  e: MouseEvent,
  container: HTMLDivElement,
  freeze?: Freezen
) {
  if (e.button !== 0) return;
  const last = _.last(ctx.luckysheet_select_save);
  if (!last) return;
  if (!isAllowEdit(ctx)) {
    checkProtection(ctx, "editCells");
    return;
  }
  ctx.luckysheet_cell_selected_extend = true;
  ctx.luckysheet_scroll_status = true;
  ctx.luckysheet_cell_selected_extend_index = [last.row[1], last.column[1]];

  const { x, y } = getGridPoint(ctx, freeze, e, container);
  const past = (at: number, corner: number) =>
    _.clamp(at - corner + 1, -FILL_HANDLE_REACH, FILL_HANDLE_REACH);
  dropCellCache.start = {
    x: e.clientX,
    y: e.clientY,
    dx: past(x, ctx.visibledatacolumn[last.column[1]]),
    dy: past(y, ctx.visibledatarow[last.row[1]]),
  };
  outlineFill(ctx, last, container, freeze);
}

export function onDropCellSelect(
  ctx: Context,
  e: MouseEvent,
  _scrollX: HTMLDivElement,
  _scrollY: HTMLDivElement,
  container: HTMLDivElement,
  freeze?: Freezen
) {
  const last = _.last(ctx.luckysheet_select_save);
  if (!last) return;
  outlineFill(
    ctx,
    fillDropAt(ctx, e, container, freeze) ?? last,
    container,
    freeze
  );
}

/**
 * Which kinds of series the copy range holds. Kept for API compatibility:
 * [number, text+number/ordinal, date, Chinese number, list, -, -].
 */
export function getTypeItemHide(ctx: Context) {
  const { copyRange } = dropCellCache;
  const flowdata = getFlowdata(ctx);
  if (flowdata == null || !copyRange?.row || !copyRange?.column) return [];

  let hasNumber = false;
  let hasExtendNumber = false;
  let hasDate = false;
  let hasChn = false;
  let hasList = false;

  for (let r = copyRange.row[0]; r <= copyRange.row[1]; r += 1) {
    for (let c = copyRange.column[0]; c <= copyRange.column[1]; c += 1) {
      const info = classifyFillValue(flowdata[r]?.[c], ctx.lang);
      if (info.kind === "number") hasNumber = true;
      else if (info.kind === "date") hasDate = true;
      else if (info.kind === "textnum" || info.kind === "ordinal")
        hasExtendNumber = true;
      else if (info.kind === "chn") hasChn = true;
      else if (info.kind === "list") hasList = true;
    }
  }

  return [hasNumber, hasExtendNumber, hasDate, hasChn, hasList, false, false];
}

/** Writes a filled formula, shifted by `shift` rows/columns, with its result. */
function writeFilledFormula(
  ctx: Context,
  cell: Cell,
  r: number,
  c: number,
  d: CellMatrix,
  direction: string,
  shift: number
) {
  const f = `=${formula.functionCopy(ctx, cell.f!, direction, shift)}`;
  const [, v, text] = formula.execfunction(ctx, f, r, c);
  d[r][c] = cell;
  setCellValue(ctx, r, c, d, { v, f: text });
}

/** Whether the formula that spills into (r, c) is in `range`. */
function holdsAnchor(
  range: SingleRange,
  r: number,
  c: number,
  { dr, dc }: NonNullable<SpillCell["spillFrom"]>
) {
  return r - dr >= range.row[0] && c - dc >= range.column[0];
}

/** The cells `a` and `b` share. */
function commonCells(a: SingleRange, b: SingleRange): SingleRange[] {
  const row = [Math.max(a.row[0], b.row[0]), Math.min(a.row[1], b.row[1])];
  const column = [
    Math.max(a.column[0], b.column[0]),
    Math.min(a.column[1], b.column[1]),
  ];
  return row[0] > row[1] || column[0] > column[1] ? [] : [{ row, column }];
}

/** The cells of `range` in `strips`, disjoint ranges from top to bottom. */
function cellsInStrips(range: SingleRange, strips: SingleRange[]) {
  const out: SingleRange[] = [];
  let i = _.sortedIndexBy<{ row: number[] }>(
    strips,
    { row: [0, range.row[0]] },
    ({ row }) => row[1]
  );
  for (; i < strips.length && strips[i].row[0] <= range.row[1]; i += 1) {
    out.push(...commonCells(range, strips[i]));
  }
  return out;
}

/** The ranges with those that continue one another along `axis` as one. */
function joinAlong(ranges: SingleRange[], axis: "row" | "column") {
  const across = axis === "row" ? "column" : "row";
  const lines = Object.values(
    _.groupBy(ranges, (range) => range[across].join())
  );
  return lines.flatMap((line) => {
    const out: SingleRange[] = [];
    _.sortBy(line, (range) => range[axis][0]).forEach((range) => {
      const last = out[out.length - 1];
      if (last && range[axis][0] <= last[axis][1] + 1) {
        last[axis] = [last[axis][0], Math.max(last[axis][1], range[axis][1])];
      } else out.push({ ...range });
    });
    return out;
  });
}

/**
 * The conditional formats of the copied cells repeat over the filled ones,
 * all of `applyRange` but the rows `isSkipped` tells, and replace the ones
 * those had.
 */
function fillConditionalFormats(
  file: Sheet,
  copyRange: SingleRange,
  applyRange: SingleRange,
  direction: string,
  isSkipped: (row: number) => boolean
) {
  const rules = file.luckysheet_conditionformat_save as CFRule[] | undefined;
  if (!rules?.length) return;
  const axis = direction === "down" || direction === "up" ? "row" : "column";
  const reverse = direction === "up" || direction === "left";
  const [from, to] = copyRange[axis];
  const [first, last] = applyRange[axis];
  const size = to - from + 1;
  const area = {
    row: [applyRange.row[0], applyRange.row[1]] as [number, number],
    column: [applyRange.column[0], applyRange.column[1]] as [number, number],
  };
  const skipped = skippedRanges(area, isSkipped);
  const filled = skippedRanges(area, (row) => !isSkipped(row));

  const next: CFRule[] = [];
  rules.forEach((rule) => {
    const own = cleanCFRanges(rule.cellrange);
    const repeated: SingleRange[] = [];
    own.forEach((range) =>
      commonCells(range, copyRange).forEach((part) => {
        const [a, b] = part[axis];
        if (a === from && b === to) {
          repeated.push({ ...part, [axis]: [first, last] });
          return;
        }
        const count = Math.ceil((last - first + 1) / size);
        for (let i = 1; i <= count; i += 1) {
          const by = reverse ? -i * size : i * size;
          repeated.push(
            ...commonCells({ ...part, [axis]: [a + by, b + by] }, area)
          );
        }
      })
    );
    const had = own.flatMap((range) => commonCells(range, area));
    if (_.isEqual(joinAlong(repeated, axis), joinAlong(had, axis))) {
      next.push(rule);
      return;
    }
    const ranges = joinAlong(
      [
        ...own.flatMap((range) => subtractCFRange(range, area)),
        ...own.flatMap((range) => cellsInStrips(range, skipped)),
        ...repeated.flatMap((range) => cellsInStrips(range, filled)),
      ],
      axis
    );
    if (ranges.length > 0) next.push(moveCFRuleTo(rule, ranges));
  });
  file.luckysheet_conditionformat_save = next as any[];
}

/**
 * Writes the fill described by `dropCellCache` (copyRange, applyRange,
 * direction, applyType, ctrlKey) into the current sheet. Returns whether the
 * cells could be filled; ranges with merged cells are not.
 */
export function updateDropCell(ctx: Context): boolean {
  const d = getFlowdata(ctx);
  if (d == null) return false;
  if (!checkProtection(ctx, "editCells", [dropCellCache.applyRange])) {
    return false;
  }
  if (!isAllowEdit(ctx, [dropCellCache.applyRange])) return false;
  const refused = checkEditGuards(ctx, [dropCellCache.applyRange], "clear");
  if (refused) {
    ctx.warnDialog = refused;
    return false;
  }

  if (
    [dropCellCache.copyRange, dropCellCache.applyRange].some((range) =>
      rangeHasMerge(d, range.row, range.column)
    )
  ) {
    return false;
  }

  const index = getSheetIndex(ctx, ctx.currentSheetId);
  if (index == null) return false;
  const file = ctx.luckysheetfile[index];
  // Excel does not overwrite rows hidden by a filter, but does fill rows
  // hidden manually.
  const filterHidden = rowsHiddenByFilter(ctx);

  const cfg = _.cloneDeep(ctx.config);
  if (cfg.borderInfo == null) {
    cfg.borderInfo = [];
  }
  const borderInfoCompute = getBorderInfoCompute(ctx, ctx.currentSheetId);
  let bordersChanged = false;
  const dataVerification = file.dataVerification
    ? _.cloneDeep(file.dataVerification)
    : null;
  let verificationChanged = false;
  const hyperlink = file.hyperlink ? { ...file.hyperlink } : null;
  let hyperlinkChanged = false;

  const { direction, copyRange, applyRange } = dropCellCache;
  const vertical = direction === "down" || direction === "up";
  const reverse = direction === "up" || direction === "left";

  const [cr1, cr2] = copyRange.row;
  const [cc1, cc2] = copyRange.column;
  const [ar1, ar2] = applyRange.row;
  const [ac1, ac2] = applyRange.column;

  const csLen = vertical ? cr2 - cr1 + 1 : cc2 - cc1 + 1;
  const asLen = vertical ? ar2 - ar1 + 1 : ac2 - ac1 + 1;
  const lineStart = vertical ? ac1 : ar1;
  const lineEnd = vertical ? ac2 : ar2;
  const copyStart = vertical ? cr1 : cc1;
  const copyEnd = vertical ? cr2 : cc2;
  const applyStart = vertical ? ar1 : ac1;
  const applyEnd = vertical ? ar2 : ac2;

  for (let line = lineStart; line <= lineEnd; line += 1) {
    const source: FillSource[] = [];
    for (let b = copyStart; b <= copyEnd; b += 1) {
      source.push(vertical ? d[b]?.[line] : d[line]?.[b]);
    }

    const applyData = generateFillSeries(source, asLen, {
      type: dropCellCache.applyType ?? "1",
      reverse,
      ctrl: !!dropCellCache.ctrlKey,
      lang: ctx.lang,
    });

    for (let i = 0; i < asLen; i += 1) {
      const along = reverse ? applyEnd - i : applyStart + i;
      const r = vertical ? along : line;
      const c = vertical ? line : along;
      if (filterHidden(r)) continue;

      const srcAlong = reverse
        ? copyEnd - (i % csLen)
        : copyStart + (i % csLen);
      let cell = applyData[i] as Cell | null | undefined;
      if (!d[r]) d[r] = [];
      // a note belongs to its cell: it is neither copied nor removed
      const note = peekCell(d, r, c)?.ps;
      if (cell) {
        delete cell.ps;
        delete cell.hl;
        // a copy of a spilled value belongs to a formula only when that is
        // copied along
        const { spillFrom } = cell as SpillCell;
        if (
          spillFrom &&
          !holdsAnchor(
            copyRange,
            vertical ? srcAlong : line,
            vertical ? line : srcAlong,
            spillFrom
          )
        ) {
          delete (cell as SpillCell).spillFrom;
        }
      }
      if (note) cell = { ...cell, ps: note };
      if (peekCell(d, r, c)?.f) formula.delFunctionGroup(ctx, r, c);
      if (cell?.f != null) {
        writeFilledFormula(
          ctx,
          cell,
          r,
          c,
          d,
          direction,
          csLen * (Math.floor(i / csLen) + 1)
        );
      } else {
        d[r][c] = _.isEmpty(cell) ? null : cell!;
      }

      // borders and data validation follow the source cell
      const bd_r = vertical ? srcAlong : line;
      const bd_c = vertical ? line : srcAlong;
      const srcBorder = borderInfoCompute[`${bd_r}_${bd_c}`];
      if (srcBorder) {
        cfg.borderInfo.push({
          rangeType: "cell",
          value: {
            row_index: r,
            col_index: c,
            l: srcBorder.l,
            r: srcBorder.r,
            t: srcBorder.t,
            b: srcBorder.b,
          },
        });
        bordersChanged = true;
      } else if (borderInfoCompute[`${r}_${c}`]) {
        cfg.borderInfo.push({
          rangeType: "cell",
          value: {
            row_index: r,
            col_index: c,
            l: null,
            r: null,
            t: null,
            b: null,
          },
        });
        bordersChanged = true;
      }

      if (dataVerification != null) {
        if (dataVerification[`${bd_r}_${bd_c}`]) {
          dataVerification[`${r}_${c}`] = dataVerification[`${bd_r}_${bd_c}`];
          verificationChanged = true;
        } else if (dataVerification[`${r}_${c}`]) {
          delete dataVerification[`${r}_${c}`];
          verificationChanged = true;
        }
      }

      if (hyperlink != null) {
        const link = hyperlink[`${bd_r}_${bd_c}`];
        if (link) {
          hyperlink[`${r}_${c}`] = { ...link };
          const filled = d[r][c];
          if (filled) filled.hl = { r, c, id: ctx.currentSheetId };
          hyperlinkChanged = true;
        } else if (hyperlink[`${r}_${c}`]) {
          delete hyperlink[`${r}_${c}`];
          hyperlinkChanged = true;
        }
      }
    }
  }

  if (bordersChanged) {
    ctx.config = cfg;
    file.config = cfg;
  }
  if (verificationChanged) {
    file.dataVerification = dataVerification!;
  }

  if (hyperlinkChanged) file.hyperlink = hyperlink!;

  fillConditionalFormats(file, copyRange, applyRange, direction, filterHidden);

  jfrefreshgrid(ctx, d, [applyRange]);
  reconcileSpills(ctx, ctx.currentSheetId, { pasted: [applyRange] });
  if (dropCellCache.applyType !== "2")
    noteEntries(ctx, applyRange, filterHidden);
  return true;
}

function rangeHasMerge(d: CellMatrix, rows: number[], cols: number[]): boolean {
  for (let r = rows[0]; r <= rows[1]; r += 1) {
    for (let c = cols[0]; c <= cols[1]; c += 1) {
      if (peekCell(d, r, c)?.mc != null) return true;
    }
  }
  return false;
}

export function onDropCellSelectEnd(
  ctx: Context,
  e: MouseEvent,
  container: HTMLDivElement,
  freeze?: Freezen
) {
  ctx.luckysheet_cell_selected_extend = false;
  hideDropCellSelection(container);

  const last = _.last(ctx.luckysheet_select_save);
  const drop = fillDropAt(ctx, e, container, freeze);
  dropCellCache.start = null;
  const flowdata = getFlowdata(ctx);
  if (!last || !drop || flowdata == null) return;
  if (rangeHasMerge(flowdata, drop.row, drop.column)) return;

  dropCellCache.copyRange = _.cloneDeep(_.pick(last, ["row", "column"]));
  dropCellCache.applyRange = drop.applyRange;
  dropCellCache.direction = drop.direction;
  // Series detection happens per cell in generateFillSeries; plain text
  // is copied. Ctrl (Option on Mac) toggles between copy and series.
  dropCellCache.applyType = "1";
  dropCellCache.ctrlKey = !!(e.ctrlKey || e.altKey);
  if (!updateDropCell(ctx)) return;

  ctx.luckysheet_select_save = normalizeSelection(ctx, [
    {
      row: drop.row,
      column: drop.column,
      row_focus: last.row_focus,
      column_focus: last.column_focus,
    },
  ]);
}

/**
 * Double-click on the fill handle: fills the selection down as far as the
 * data in the adjacent column (left first, then right) goes, stopping before
 * any data already in the fill columns. Returns true when something was
 * filled.
 */
export function autoFillToDataEnd(ctx: Context): boolean {
  const d = getFlowdata(ctx);
  const sels = ctx.luckysheet_select_save;
  if (!d || !sels || sels.length !== 1) return false;
  if (!checkProtection(ctx, "editCells")) return false;
  if (!isAllowEdit(ctx)) return false;
  const sel = sels[0];
  const [r1, r2] = sel.row;
  const [c1, c2] = sel.column;
  const rows = d.length;
  const cols = d[0]?.length ?? 0;
  const filled = (r: number, c: number) => cellHasValue(peekCell(d, r, c));

  const scan = (col: number) => {
    if (col < 0 || col >= cols || r2 + 1 >= rows || !filled(r2 + 1, col))
      return -1;
    let r = r2 + 1;
    while (r + 1 < rows && filled(r + 1, col)) r += 1;
    return r;
  };
  let end = scan(c1 - 1);
  if (end < 0) end = scan(c2 + 1);
  if (end <= r2) return false;

  const filterHidden = rowsHiddenByFilter(ctx);
  for (let r = r2 + 1; r <= end; r += 1) {
    if (filterHidden(r)) continue;
    let hit = false;
    for (let c = c1; c <= c2; c += 1) {
      if (filled(r, c)) {
        hit = true;
        break;
      }
    }
    if (hit) {
      end = r - 1;
      break;
    }
  }
  if (end <= r2) return false;
  if (rangeHasMerge(d, [r1, end], [c1, c2])) return false;

  dropCellCache.copyRange = { row: [r1, r2], column: [c1, c2] };
  dropCellCache.applyRange = { row: [r2 + 1, end], column: [c1, c2] };
  dropCellCache.direction = "down";
  dropCellCache.applyType = "1";
  dropCellCache.ctrlKey = false;
  if (!updateDropCell(ctx)) return false;

  ctx.luckysheet_select_save = normalizeSelection(ctx, [
    {
      row: [r1, end],
      column: [c1, c2],
      row_focus: sel.row_focus ?? r1,
      column_focus: sel.column_focus ?? c1,
    },
  ]);
  return true;
}

/**
 * Ctrl+D / Ctrl+R: copies the top row (left column) of each selected range
 * into the rest of it, or the cell above (to the left) when a single row
 * (column) is selected. Formulas are adjusted like the fill handle does.
 */
export function fillSelectionFromEdge(
  ctx: Context,
  direction: "down" | "right"
): boolean {
  const d = getFlowdata(ctx);
  const sels = ctx.luckysheet_select_save;
  if (!d || !sels || sels.length === 0) return false;
  if (!checkProtection(ctx, "editCells")) return false;
  if (!isAllowEdit(ctx)) return false;
  let done = false;
  const ranges = _.cloneDeep(sels);

  ranges.forEach((sel) => {
    const [r1, r2] = sel.row;
    const [c1, c2] = sel.column;
    let copyRange;
    let applyRange;
    if (direction === "down") {
      if (r1 === r2) {
        if (r1 === 0) return;
        copyRange = { row: [r1 - 1, r1 - 1], column: [c1, c2] };
        applyRange = { row: [r1, r2], column: [c1, c2] };
      } else {
        copyRange = { row: [r1, r1], column: [c1, c2] };
        applyRange = { row: [r1 + 1, r2], column: [c1, c2] };
      }
    } else if (c1 === c2) {
      if (c1 === 0) return;
      copyRange = { row: [r1, r2], column: [c1 - 1, c1 - 1] };
      applyRange = { row: [r1, r2], column: [c1, c2] };
    } else {
      copyRange = { row: [r1, r2], column: [c1, c1] };
      applyRange = { row: [r1, r2], column: [c1 + 1, c2] };
    }
    if (
      rangeHasMerge(d, copyRange.row, copyRange.column) ||
      rangeHasMerge(d, applyRange.row, applyRange.column)
    ) {
      return;
    }
    dropCellCache.copyRange = copyRange;
    dropCellCache.applyRange = applyRange;
    dropCellCache.direction = direction;
    dropCellCache.applyType = "0";
    dropCellCache.ctrlKey = false;
    if (updateDropCell(ctx)) done = true;
  });

  ctx.luckysheet_select_save = normalizeSelection(ctx, ranges);
  return done;
}
