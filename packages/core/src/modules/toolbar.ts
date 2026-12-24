import _ from "lodash";
import { checkProtection, isSheetProtected } from "./protection";
import { mergeCells } from "./merge";
import { Context, getFlowdata } from "../context";
// import { locale } from "../locale";
import { Cell, CellMatrix, GlobalCache } from "../types";
import { getSheetIndex, isAllowEdit } from "../utils";
import { getRangetxt, isAllSelectedCellsInStatus, setCellValue } from "./cell";
import { clearRangeFormats } from "./clearFormat";
import { referenceColors as colors } from "./color";
import { autofitAutoRows } from "./autofit";
import { checkEditGuards } from "./extensions";
import { rowsHiddenByFilter, skippedRanges } from "./filteredRows";
import { BORDER_TYPE_EDGES } from "./border";
import { adjustDecimals, buildFormatCode, is_date, update } from "./format";
import {
  execfunction,
  execFunctionGroup,
  israngeseleciton,
  rangeSetValue,
  setCaretPosition,
  createFormulaRangeSelect,
} from "./formula";
import {
  inlineStyleAffectAttribute,
  isInlineStringCell,
  updateInlineStringFormat,
  updateInlineStringFormatOutside,
} from "./inline-string";
import { colLocationByIndex, rowLocationByIndex } from "./location";
import {
  normalizeSelection,
  selectionCopyShow,
  selectIsOverlap,
} from "./selection";
import { sortSelection } from "./sort";
import {
  hasPartMC,
  isdatatypemulti,
  isRealNull,
  isRealNum,
} from "./validation";
import { canChangeLink, showLinkCard } from "./hyperlink";
import { cellHasValue } from "./navigation";
import { setFormulaCellInfo } from "./formulaHelper";
import { FreezeMode, freezePanes, toggleSplitPanes } from "./freeze";

type ToolbarItemClickHandler = (
  ctx: Context,
  cellInput: HTMLDivElement,
  cache?: GlobalCache
) => void;

type ToolbarItemSelectedFunc = (cell: Cell | null | undefined) => boolean;

export function updateFormatCell(
  ctx: Context,
  d: CellMatrix,
  attr: keyof Cell,
  foucsStatus: any,
  row_st: number,
  row_ed: number,
  col_st: number,
  col_ed: number,
  canvas?: CanvasRenderingContext2D
) {
  if (_.isNil(d) || _.isNil(attr)) {
    return;
  }
  const skipped = rowsHiddenByFilter(ctx);
  // (a selection may reach over cells that are gone)
  row_ed = Math.min(row_ed, d.length - 1);
  col_ed = Math.min(col_ed, (d[0]?.length ?? 0) - 1);
  if (attr === "ct") {
    for (let r = row_st; r <= row_ed; r += 1) {
      if (skipped(r)) continue;

      for (let c = col_st; c <= col_ed; c += 1) {
        const cell = d[r][c];
        if (isInlineStringCell(cell)) {
          // a number format does not change rich text
          cell!.ct!.fa = foucsStatus;
          continue;
        }
        let value;

        if (_.isPlainObject(cell)) {
          value = cell?.v;
        } else {
          value = cell;
        }

        // a text of digits stays a text until it is entered again
        const text =
          cell?.ct?.t === "s" && typeof value === "string" && !cell.f;
        if (foucsStatus !== "@" && !text && isRealNum(value)) {
          value = Number(value!);
        }

        const mask =
          text && isRealNum(value) ? value : update(foucsStatus, value);
        let type = "n";

        if (
          is_date(foucsStatus) ||
          foucsStatus === 14 ||
          foucsStatus === 15 ||
          foucsStatus === 16 ||
          foucsStatus === 17 ||
          foucsStatus === 18 ||
          foucsStatus === 19 ||
          foucsStatus === 20 ||
          foucsStatus === 21 ||
          foucsStatus === 22 ||
          foucsStatus === 45 ||
          foucsStatus === 46 ||
          foucsStatus === 47
        ) {
          type = "d";
        } else if (foucsStatus === "@" || foucsStatus === 49) {
          type = "s";
        } else if (foucsStatus === "General" || foucsStatus === 0) {
          // type = "g";
          type = isRealNum(value) ? "n" : "g";
        } else if (!_.isNil(value) && value !== "" && !isRealNum(value)) {
          // text under a number format stays text
          type = cell?.ct?.t === "s" ? "s" : "g";
        }

        if (text) type = "s";
        // TRUE, FALSE and errors stay what they are, as does their alignment
        const kept = cell?.ct?.t;
        if (type === "g" && (kept === "b" || kept === "e")) type = kept;

        if (cell && _.isPlainObject(cell)) {
          cell.m = `${mask}`;
          if (_.isNil(cell.ct)) {
            cell.ct = {};
          }
          cell.ct.fa = foucsStatus;
          cell.ct.t = type;
        } else {
          d[r][c] = {
            ct: { fa: foucsStatus, t: type },
            v: value as string,
            m: mask,
          };
        }
      }
    }
  } else {
    if (attr === "ht") {
      if (foucsStatus === "left") {
        foucsStatus = "1";
      } else if (foucsStatus === "center") {
        foucsStatus = "0";
      } else if (foucsStatus === "right") {
        foucsStatus = "2";
      }
    } else if (attr === "vt") {
      if (foucsStatus === "top") {
        foucsStatus = "1";
      } else if (foucsStatus === "middle") {
        foucsStatus = "0";
      } else if (foucsStatus === "bottom") {
        foucsStatus = "2";
      }
    } else if (attr === "tb") {
      if (foucsStatus === "overflow") {
        foucsStatus = "1";
      } else if (foucsStatus === "clip") {
        foucsStatus = "0";
      } else if (foucsStatus === "wrap") {
        foucsStatus = "2";
      }
    } else if (attr === "tr") {
      if (foucsStatus === "none") {
        foucsStatus = "0";
      } else if (foucsStatus === "angleup") {
        foucsStatus = "1";
      } else if (foucsStatus === "angledown") {
        foucsStatus = "2";
      } else if (foucsStatus === "vertical") {
        foucsStatus = "3";
      } else if (foucsStatus === "rotation-up") {
        foucsStatus = "4";
      } else if (foucsStatus === "rotation-down") {
        foucsStatus = "5";
      }
    }

    for (let r = row_st; r <= row_ed; r += 1) {
      if (skipped(r)) continue;

      for (let c = col_st; c <= col_ed; c += 1) {
        const value = d[r][c];

        if (value && _.isPlainObject(value)) {
          // if(attr in inlineStyleAffectAttribute && isInlineStringCell(value)){
          updateInlineStringFormatOutside(value!, attr, foucsStatus);
          // }
          // else{
          // @ts-ignore
          value[attr] = foucsStatus;
          // }
        } else {
          // @ts-ignore
          d[r][c] = { v: value };
          // @ts-ignore
          d[r][c][attr] = foucsStatus;
        }

        // if(attr === "tr" && !_.isNil(d[r][c].tb)){
        //     d[r][c].tb = "0";
        // }
      }
    }
    if (attr === "fs" && canvas) {
      autofitAutoRows(ctx, _.range(row_st, row_ed + 1), { renderCtx: canvas });
    }
  }
}

export function updateFormat(
  ctx: Context,
  $input: HTMLDivElement,
  d: CellMatrix,
  attr: keyof Cell,
  foucsStatus: any,
  canvas?: CanvasRenderingContext2D
) {
  const inEditor =
    attr in inlineStyleAffectAttribute &&
    ctx.luckysheetCellUpdate.length > 0 &&
    !$input.innerText.startsWith("=");
  // formatting is its own permission on a protected sheet
  if (!checkProtection(ctx, "formatCells")) return;
  const allowEdit = isAllowEdit(ctx, undefined, true);
  if (!allowEdit) return;

  if (inEditor) {
    const cell = d[ctx.luckysheetCellUpdate[0]][ctx.luckysheetCellUpdate[1]];
    if (cell) {
      updateInlineStringFormat(ctx, cell, attr, foucsStatus, $input);
    }
    return;
  }

  const cfg = _.cloneDeep(ctx.config);
  if (_.isNil(cfg.rowlen)) {
    cfg.rowlen = {};
  }

  _.forEach(ctx.luckysheet_select_save, (selection) => {
    const [row_st, row_ed] = selection.row;
    const [col_st, col_ed] = selection.column;

    updateFormatCell(
      ctx,
      d,
      attr,
      foucsStatus,
      row_st,
      row_ed,
      col_st,
      col_ed,
      canvas
    );

    // if (attr === "tb" || attr === "tr" || attr === "fs") {
    //   cfg = rowlenByRange(ctx, d, row_st, row_ed, cfg);
    // }
  });

  //   let allParam = {};
  //   if (attr === "tb" || attr === "tr" || attr === "fs") {
  //     allParam = {
  //       cfg,
  //       RowlChange: true,
  //     };
  //   }

  //   jfrefreshgrid(d, ctx.luckysheet_select_save, allParam, false);
}

function toggleAttr(ctx: Context, cellInput: HTMLDivElement, attr: keyof Cell) {
  const flowdata = getFlowdata(ctx);
  if (!flowdata) return;

  const flag = isAllSelectedCellsInStatus(ctx, attr, 1);
  const foucsStatus = flag ? 0 : 1;

  updateFormat(ctx, cellInput, flowdata, attr, foucsStatus);
}

function setAttr(
  ctx: Context,
  cellInput: HTMLDivElement,
  attr: keyof Cell,
  value: any,
  canvas?: CanvasRenderingContext2D
) {
  const flowdata = getFlowdata(ctx);
  if (!flowdata) return;

  updateFormat(ctx, cellInput, flowdata, attr, value, canvas);
}
// @ts-ignore
function checkNoNullValue(cell) {
  let v = cell;
  if (_.isPlainObject(v)) {
    v = v.v;
  }

  if (
    !isRealNull(v) &&
    isdatatypemulti(v).num &&
    (cell.ct == null ||
      cell.ct.t == null ||
      cell.ct.t === "n" ||
      cell.ct.t === "g")
  ) {
    return true;
  }

  return false;
}
/**
 * The first cell of the numbers that end next to index `before` of a row
 * ("c") or a column ("r"). Blank cells may lie between them and `before`; a
 * blank among the numbers ends them, as in Excel.
 */
function getNoNullValue(
  d: CellMatrix,
  st_x: number,
  before: number,
  type: string
) {
  let start: number | null = null;
  let blanks = 0;

  for (let i = before - 1; i >= 0; i -= 1) {
    const cell = type === "c" ? d[st_x][i] : d[i][st_x];

    if (checkNoNullValue(cell)) {
      start = i;
    } else if (start != null || cellHasValue(cell)) {
      break;
    } else {
      blanks += 1;
      if (blanks > 40) break;
    }
  }

  return start;
}

function activeFormulaInput(
  cellInput: HTMLDivElement,
  fxInput: HTMLDivElement | null | undefined,
  ctx: Context,
  row_index: number,
  col_index: number,
  rowh: any,
  columnh: any,
  formula: string,
  cache: GlobalCache,
  isnull?: boolean
) {
  if (isnull == null) {
    isnull = false;
  }

  ctx.luckysheetCellUpdate = [row_index, col_index];
  cache.doNotUpdateCell = true;
  if (isnull) {
    const formulaTxt = `<span dir="auto" class="luckysheet-formula-text-color">=</span><span dir="auto" class="luckysheet-formula-text-color">${formula.toUpperCase()}</span><span dir="auto" class="luckysheet-formula-text-color">(</span><span dir="auto" class="luckysheet-formula-text-color">)</span>`;

    cellInput.innerHTML = formulaTxt;

    const spanList = cellInput.querySelectorAll("span");
    setCaretPosition(ctx, spanList[spanList.length - 2], 0, 1);

    return;
  }

  const row_pre = rowLocationByIndex(rowh[0], ctx.visibledatarow)[0];
  const row = rowLocationByIndex(rowh[1], ctx.visibledatarow)[1];
  const col_pre = colLocationByIndex(columnh[0], ctx.visibledatacolumn)[0];
  const col = colLocationByIndex(columnh[1], ctx.visibledatacolumn)[1];

  const formulaTxt = `<span dir="auto" class="luckysheet-formula-text-color">=</span><span dir="auto" class="luckysheet-formula-text-color">${formula.toUpperCase()}</span><span dir="auto" class="luckysheet-formula-text-color">(</span><span class="fortune-formula-functionrange-cell" rangeindex="0" dir="auto" style="color:${
    colors[0]
  };">${getRangetxt(
    ctx,
    ctx.currentSheetId,
    { row: rowh, column: columnh },
    ctx.currentSheetId
  )}</span><span dir="auto" class="luckysheet-formula-text-color">)</span>`;
  cellInput.innerHTML = formulaTxt;

  israngeseleciton(ctx);
  ctx.formulaCache.rangestart = true;
  ctx.formulaCache.rangedrag_column_start = false;
  ctx.formulaCache.rangedrag_row_start = false;
  ctx.formulaCache.rangechangeindex = 0;
  rangeSetValue(ctx, cellInput, { row: rowh, column: columnh }, fxInput);
  ctx.formulaCache.func_selectedrange = {
    left: col_pre,
    width: col - col_pre - 1,
    top: row_pre,
    height: row - row_pre - 1,
    left_move: col_pre,
    width_move: col - col_pre - 1,
    top_move: row_pre,
    height_move: row - row_pre - 1,
    row: [row_index, row_index],
    column: [col_index, col_index],
  };

  createFormulaRangeSelect(ctx, {
    rangeIndex: ctx.formulaCache.rangeIndex || 0,
    left: col_pre,
    width: col - col_pre - 1,
    top: row_pre,
    height: row - row_pre - 1,
  });
  // $("#fortune-formula-functionrange-select")
  //   .css({
  //     left: col_pre,
  //     width: col - col_pre - 1,
  //     top: row_pre,
  //     height: row - row_pre - 1,
  //   })
  //   .show(); TODO！！！

  // $("#luckysheet-formula-help-c").hide();
}

type Total = { r: number; c: number; row: number[]; column: number[] };

/** Whether AutoSum has to pass a cell: it holds something or lies in a merge. */
function isTaken(d: CellMatrix, r: number, c: number) {
  const cell = d[r]?.[c];
  const mc = cell?.mc;
  return cellHasValue(cell) || (!!mc && (mc.r !== r || mc.c !== c));
}

/** The numbers above a cell, else left of it, as AutoSum proposes them. */
function numbersNextTo(d: CellMatrix, r: number, c: number) {
  const left = () => {
    const from = getNoNullValue(d, r, c, "c");
    return from == null ? null : { row: [r, r], column: [from, c - 1] };
  };
  const above = () => {
    const from = getNoNullValue(d, c, r, "r");
    return from == null ? null : { row: [from, r - 1], column: [c, c] };
  };
  const numberAbove = r > 0 && checkNoNullValue(d[r - 1][c]);
  const numberLeft = c > 0 && checkNoNullValue(d[r][c - 1]);
  return !numberAbove && numberLeft ? left() : (above() ?? left());
}

/**
 * The totals AutoSum adds for a selected range: in its last row and column
 * where these are blank, else in the next free cells after it.
 */
function totalsOfRange(
  d: CellMatrix,
  row: number[],
  column: number[]
): Total[] {
  const [r1, c1] = [row[0], column[0]];
  let [r2, c2] = [row[1], column[1]];
  const blankLine = (line: (Cell | null)[] | undefined) =>
    !line?.slice(c1, c2 + 1).some(cellHasValue);
  // entire columns and rows: up to their last value
  if (r2 === d.length - 1) while (r2 > r1 && blankLine(d[r2])) r2 -= 1;
  if (c2 === d[0].length - 1) {
    const used = (c: number) => d.some((x, r) => r >= r1 && cellHasValue(x[c]));
    while (c2 > c1 && !used(c2)) c2 -= 1;
  }
  const rows = _.range(r1, r2 + 1);
  const cols = _.range(c1, c2 + 1);
  if (!rows.some((r) => cols.some((c) => cellHasValue(d[r]?.[c])))) {
    // nothing selected but room for totals: of the numbers next to it
    if (r1 !== r2 && c1 !== c2) return [];
    return rows.flatMap((r) =>
      cols.flatMap((c) => {
        const from = getNoNullValue(
          d,
          r1 === r2 ? c : r,
          r1 === r2 ? r1 : c1,
          r1 === r2 ? "r" : "c"
        );
        if (from == null || isTaken(d, r, c)) return [];
        return r1 === r2
          ? [{ r, c, row: [from, r1 - 1], column: [c, c] }]
          : [{ r, c, row: [r, r], column: [from, c1 - 1] }];
      })
    );
  }
  const blankRow = r2 > r1 && cols.every((c) => !isTaken(d, r2, c));
  const blankColumn = c2 > c1 && rows.every((r) => !isTaken(d, r, c2));
  const lastRow = blankRow ? r2 - 1 : r2;
  const lastColumn = blankColumn ? c2 - 1 : c2;
  const totals: Total[] = [];
  if (blankColumn || (!blankRow && c2 > c1)) {
    for (let r = r1; r <= lastRow; r += 1) {
      if (!cols.some((c) => c <= lastColumn && checkNoNullValue(d[r][c]))) {
        continue;
      }
      let c = blankColumn ? c2 : c2 + 1;
      while (c < d[0].length && isTaken(d, r, c)) c += 1;
      if (c < d[0].length) {
        totals.push({ r, c, row: [r, r], column: [c1, lastColumn] });
      }
    }
  }
  if (blankRow || (!blankColumn && r2 > r1)) {
    cols.forEach((c) => {
      const numbers = rows.some(
        (r) => r <= lastRow && checkNoNullValue(d[r][c])
      );
      // with both blank, the corner is the total of the totals
      const corner = blankColumn && c === c2 && totals.length > 0;
      if (!numbers && !corner) return;
      let r = blankRow ? r2 : r2 + 1;
      while (r < d.length && isTaken(d, r, c)) r += 1;
      if (r < d.length) {
        totals.push({ r, c, row: [r1, lastRow], column: [c, c] });
      }
    });
  }
  return totals;
}

/** Whether AutoSum may write into these cells; tells the user if not. */
function canWriteTotals(ctx: Context, cells: { r: number; c: number }[]) {
  const ranges = cells.map(({ r, c }) => ({ row: [r, r], column: [c, c] }));
  if (!checkProtection(ctx, "editCells", ranges)) return false;
  if (!isAllowEdit(ctx, ranges)) return false;
  const refused = checkEditGuards(ctx, ranges, "edit");
  if (refused) ctx.warnDialog = refused;
  return !refused;
}

/**
 * AutoSum and its relatives: one selected cell opens the editor with a
 * proposal, ranges get their totals at once.
 */
export function autoSelectionFormula(
  ctx: Context,
  cellInput: HTMLDivElement,
  fxInput: HTMLDivElement | null | undefined,
  formula: string,
  cache: GlobalCache
) {
  const d = getFlowdata(ctx);
  const selections = ctx.luckysheet_select_save;
  if (!d || !selections?.length) return;

  const totals: Total[] = [];
  for (let i = 0; i < selections.length; i += 1) {
    const { row, column } = selections[i];
    const [r, c] = [row[0], column[0]];
    const { rs = 1, cs = 1 } = d[r]?.[c]?.mc ?? {};
    if (r + rs - 1 < row[1] || c + cs - 1 < column[1]) {
      totals.push(...totalsOfRange(d, row, column));
      continue;
    }
    const numbers = numbersNextTo(d, r, c);
    if (selections.length > 1) {
      if (numbers) totals.push({ r, c, ...numbers });
      continue;
    }
    if (!canWriteTotals(ctx, [{ r, c }])) return;
    activeFormulaInput(
      cellInput,
      fxInput,
      ctx,
      r,
      c,
      numbers?.row,
      numbers?.column,
      formula,
      cache,
      !numbers
    );
    return;
  }

  if (totals.length === 0) {
    const last = selections[selections.length - 1];
    const r = last.row_focus ?? last.row[0];
    const c = last.column_focus ?? last.column[0];
    const blank = !_.range(last.row[0], last.row[1] + 1).some((i) =>
      _.range(last.column[0], last.column[1] + 1).some((j) =>
        cellHasValue(d[i]?.[j])
      )
    );
    if (!blank || !canWriteTotals(ctx, [{ r, c }])) return;
    activeFormulaInput(
      cellInput,
      fxInput,
      ctx,
      r,
      c,
      null,
      null,
      formula,
      cache,
      true
    );
    return;
  }
  if (!canWriteTotals(ctx, totals)) return;

  const id = ctx.currentSheetId;
  totals.forEach(({ r, c, row, column }) => {
    const text = getRangetxt(ctx, id, { row, column }, id);
    const [, v, f] = execfunction(
      ctx,
      `=${formula.toUpperCase()}(${text})`,
      r,
      c
    );
    setCellValue(ctx, r, c, d, { v, f });
  });
  totals.forEach(({ r, c }) => setFormulaCellInfo(ctx, { r, c, id }, d));
  ctx.formulaCache.execFunctionExist = totals
    .map(({ r, c }) => ({ r, c, i: id }))
    .reverse();
  // @ts-ignore
  execFunctionGroup(ctx, null, null, null, null, d);
  ctx.formulaCache.execFunctionGlobalData = null;
}

export function cancelPaintModel(ctx: Context) {
  // $("#luckysheet-sheettable_0").removeClass("luckysheetPaintCursor");
  if (ctx.luckysheet_copy_save === null) return;
  if (ctx.luckysheet_copy_save?.dataSheetId === ctx.currentSheetId) {
    ctx.luckysheet_selection_range = [];
    selectionCopyShow(ctx.luckysheet_selection_range, ctx);
  } else {
    if (!ctx.luckysheet_copy_save) return;
    // null: the sheet was deleted, or nothing was copied
    const index = getSheetIndex(ctx, ctx.luckysheet_copy_save.dataSheetId);
    // ctx.luckysheetfile[getSheetIndex(ctx.luckysheet_copy_save["dataSheetIndex"])].luckysheet_selection_range = [];
    if (index != null) {
      ctx.luckysheetfile[index].luckysheet_selection_range = [];
    }
  }

  ctx.luckysheet_copy_save = {
    dataSheetId: "",
    copyRange: [{ row: [0], column: [0] }],
    RowlChange: false,
    HasMC: false,
  };

  ctx.luckysheetPaintModelOn = false;
  // $("#luckysheetpopover").fadeOut(200,function(){
  //     $("#luckysheetpopover").remove();
}
/**
 * Currency symbol of a language, used when `settings.currency` is unset
 * (like Excel following the system locale): `$` for English and any
 * language without its own.
 */
export function defaultCurrencySymbol(lang?: string | null) {
  const byLang: Record<string, string> = {
    cs: "Kč",
    sk: "€",
    pl: "zł",
    en: "$",
  };
  return byLang[(lang || "en").toLowerCase().split(/[-_]/)[0]] ?? "$";
}

/** Currency symbol of the workbook (settings.currency, else the locale's). */
export function currencySymbol(ctx: Pick<Context, "currency" | "lang">) {
  return ctx.currency || defaultCurrencySymbol(ctx.lang);
}

/**
 * Ctrl+Shift+$: Excel's Currency format, two decimals, negative numbers in
 * parentheses.
 */
export function handleCurrencyFormat(ctx: Context, cellInput: HTMLDivElement) {
  const flowdata = getFlowdata(ctx);
  if (!flowdata) return;
  const fa = buildFormatCode("currency", {
    decimals: 2,
    symbol: currencySymbol(ctx),
    negative: "parens",
  });
  updateFormat(ctx, cellInput, flowdata, "ct", fa);
}

/** The ribbon's currency button: Excel's Accounting Number Format. */
export function handleAccountingFormat(
  ctx: Context,
  cellInput: HTMLDivElement
) {
  const flowdata = getFlowdata(ctx);
  if (!flowdata) return;
  const fa = buildFormatCode("accounting", {
    decimals: 2,
    symbol: currencySymbol(ctx),
  });
  updateFormat(ctx, cellInput, flowdata, "ct", fa);
}

/** The ribbon's % button (Percent Style): 0%. */
export function handlePercentageFormat(
  ctx: Context,
  cellInput: HTMLDivElement
) {
  const flowdata = getFlowdata(ctx);
  if (!flowdata) return;

  updateFormat(ctx, cellInput, flowdata, "ct", "0%");
}

/**
 * Increase/Decrease Decimal: the new code is derived from the active
 * cell's format (or, for General, from the decimals its value shows) and
 * applied to the whole selection, like Excel. Works on every numeric code:
 * currency, accounting, percent, scientific and custom codes with sections.
 */
function changeDecimals(
  ctx: Context,
  cellInput: HTMLDivElement,
  delta: number
) {
  const flowdata = getFlowdata(ctx);
  const sel = _.last(ctx.luckysheet_select_save);
  if (!flowdata || !sel) return;
  const r = sel.row_focus ?? sel.row[0];
  const c = sel.column_focus ?? sel.column[0];
  if (r === undefined || c === undefined) return;
  const cell = flowdata[r]?.[c];
  if (cell?.ct?.t === "inlineStr") return;
  const v = cell?.v;
  if (!_.isNil(v) && v !== "" && !isRealNum(v)) return; // text
  const fa = adjustDecimals(
    cell?.ct?.fa,
    delta,
    _.isNil(v) || v === "" ? undefined : Number(v)
  );
  if (fa === null) return;
  updateFormat(ctx, cellInput, flowdata, "ct", fa);
}

export function handleNumberDecrease(ctx: Context, cellInput: HTMLDivElement) {
  changeDecimals(ctx, cellInput, -1);
}

export function handleNumberIncrease(ctx: Context, cellInput: HTMLDivElement) {
  changeDecimals(ctx, cellInput, 1);
}

export function handleBold(ctx: Context, cellInput: HTMLDivElement) {
  toggleAttr(ctx, cellInput, "bl");
}

export function handleItalic(ctx: Context, cellInput: HTMLDivElement) {
  toggleAttr(ctx, cellInput, "it");
}

export function handleStrikeThrough(ctx: Context, cellInput: HTMLDivElement) {
  toggleAttr(ctx, cellInput, "cl");
}

export function handleUnderline(ctx: Context, cellInput: HTMLDivElement) {
  toggleAttr(ctx, cellInput, "un");
}

export function handleHorizontalAlign(
  ctx: Context,
  cellInput: HTMLDivElement,
  value: string
) {
  setAttr(ctx, cellInput, "ht", value);
}

export function handleVerticalAlign(
  ctx: Context,
  cellInput: HTMLDivElement,
  value: string
) {
  setAttr(ctx, cellInput, "vt", value);
}

/**
 * Pick up the selection's formatting for painting. One-shot painting ends
 * after the next paste; sticky painting (double-click) lasts until Esc or
 * another click on the button.
 */
export function startFormatPainter(ctx: Context, sticky: boolean) {
  //   if (!checkIsAllowEdit()) {
  //     tooltip.info("", locale().pivotTable.errorNotAllowEdit);
  //     return
  // }

  // e.stopPropagation();

  // let _locale = locale();
  // let locale_paint = _locale.paint;
  // picking up formats is allowed on locked and read-only cells
  if (ctx.allowEdit === false) return;
  if (
    ctx.luckysheet_select_save == null ||
    ctx.luckysheet_select_save.length === 0
  ) {
    // if(isEditMode()){
    //     alert(locale_paint.tipSelectRange);
    // }
    // else{
    //     tooltip.info("",locale_paint.tipSelectRange);
    // }
    return;
  }
  if (ctx.luckysheet_select_save.length > 1) {
    // if(isEditMode()){
    //     alert(locale_paint.tipNotMulti);
    // }
    // else{
    //     tooltip.info("",locale_paint.tipNotMulti);
    // }
    return;
  }

  let has_PartMC = false;

  const r1 = ctx.luckysheet_select_save[0].row[0];
  const r2 = ctx.luckysheet_select_save[0].row[1];

  const c1 = ctx.luckysheet_select_save[0].column[0];
  const c2 = ctx.luckysheet_select_save[0].column[1];

  has_PartMC = hasPartMC(ctx, ctx.config, r1, r2, c1, c2);

  if (has_PartMC) {
    return;
  }

  // tooltip.popover("<i class='fa fa-paint-brush'></i> "+locale_paint.start+"", "topCenter", true, null, locale_paint.end,function(){
  cancelPaintModel(ctx);
  // });

  // $("#luckysheet-sheettable_0").addClass("luckysheetPaintCursor");

  ctx.luckysheet_selection_range = [
    {
      row: ctx.luckysheet_select_save[0].row,
      column: ctx.luckysheet_select_save[0].column,
    },
  ];

  selectionCopyShow(ctx.luckysheet_selection_range, ctx);
  let RowlChange = false;
  let HasMC = false;

  for (
    let r = ctx.luckysheet_select_save[0].row[0];
    r <= ctx.luckysheet_select_save[0].row[1];
    r += 1
  ) {
    if (ctx.config.rowhidden != null && ctx.config.rowhidden[r] != null) {
      continue;
    }

    if (ctx.config.rowlen != null && r in ctx.config.rowlen) {
      RowlChange = true;
    }

    for (
      let c = ctx.luckysheet_select_save[0].column[0];
      c <= ctx.luckysheet_select_save[0].column[1];
      c += 1
    ) {
      const flowdata = getFlowdata(ctx);
      if (!flowdata) return;
      const cell = flowdata[r][c];
      if (cell != null && cell.mc != null && cell.mc.rs != null) {
        HasMC = true;
      }
    }
  }
  ctx.luckysheet_copy_save = {
    dataSheetId: ctx.currentSheetId,
    copyRange: [
      {
        row: ctx.luckysheet_select_save[0].row,
        column: ctx.luckysheet_select_save[0].column,
      },
    ],
    RowlChange,
    HasMC,
  };

  ctx.luckysheetPaintModelOn = true;
  ctx.luckysheetPaintSingle = !sticky;
}

/**
 * The Format Painter button: a click starts a one-shot painter (or turns an
 * active one off, like Excel); see startFormatPainter for double-click.
 */
export function handleFormatPainter(ctx: Context) {
  if (ctx.luckysheetPaintModelOn) {
    cancelPaintModel(ctx);
    return;
  }
  startFormatPainter(ctx, false);
}

export function handleClearFormat(ctx: Context) {
  if (!checkProtection(ctx, "formatCells")) return;
  if (!isAllowEdit(ctx, undefined, true)) return;
  // merging is not a format a protected sheet lets change
  const unmerge = !isSheetProtected(ctx);
  ctx.luckysheet_select_save?.forEach(({ row, column }) =>
    clearRangeFormats(
      ctx,
      { row: [row[0], row[1]], column: [column[0], column[1]] },
      unmerge
    )
  );
}

export function handleTextColor(
  ctx: Context,
  cellInput: HTMLDivElement,
  color: string
) {
  setAttr(ctx, cellInput, "fc", color);
}

export function handleTextBackground(
  ctx: Context,
  cellInput: HTMLDivElement,
  color: string
) {
  setAttr(ctx, cellInput, "bg", color);
}

export function handleBorder(
  ctx: Context,
  type: string,
  borderColor?: string,
  borderStyle?: string
) {
  // if (!checkIsAllowEdit()) {
  //   tooltip.info("", locale().pivotTable.errorNotAllowEdit);
  //   return;
  // }
  // if (!checkProtectionFormatCells(Store.currentSheetId)) {
  //   return;
  // }

  // const d = editor.deepCopyFlowData(Store.flowdata);
  // let type = $(this).attr("type");
  // let type = "border-all";
  if (!checkProtection(ctx, "formatCells")) return;
  const allowEdit = isAllowEdit(ctx, undefined, true);
  if (!allowEdit) return;
  if (type == null) {
    type = "border-all";
  }

  // const subcolormenuid = "luckysheet-icon-borderColor-menuButton";
  // let color = $(`#${subcolormenuid}`).find(".luckysheet-color-selected").val();
  // let style = $("#luckysheetborderSizepreview").attr("itemvalue");

  // let color = "#000000";
  let color = borderColor;
  let style = borderStyle;

  if (color == null || color === "") {
    color = "#000";
  }

  if (style == null || style === "") {
    style = "1";
  }

  const cfg = ctx.config;
  if (cfg.borderInfo == null) {
    cfg.borderInfo = [];
  }

  const hidden = rowsHiddenByFilter(ctx);
  if (type !== "border-slash") {
    const push = (borderType: string, range: any[]) =>
      cfg.borderInfo!.push({
        rangeType: "range",
        borderType,
        color,
        style,
        range: _.cloneDeep(range),
      });
    const whole: any[] = [];
    ctx.luckysheet_select_save?.forEach((selection) => {
      const parts = skippedRanges(
        {
          row: [selection.row[0], selection.row[1]],
          column: [selection.column[0], selection.column[1]],
        },
        (r) => !hidden(r)
      );
      if (
        parts.length === 1 &&
        parts[0].row[0] === selection.row[0] &&
        parts[0].row[1] === selection.row[1]
      ) {
        whole.push(selection);
        return;
      }
      const edges = BORDER_TYPE_EDGES[type];
      parts.forEach((part, i) => {
        if (!edges) {
          push(type, [part]);
          return;
        }
        // the edges at a gap are inside the selection
        const { outer, rows, columns } = edges;
        const last = i === parts.length - 1;
        if (i === 0 ? outer.includes("t") : rows) push("border-top", [part]);
        if (last ? outer.includes("b") : rows) push("border-bottom", [part]);
        if (outer.includes("l")) push("border-left", [part]);
        if (outer.includes("r")) push("border-right", [part]);
        if (rows) push("border-horizontal", [part]);
        if (columns) push("border-vertical", [part]);
      });
    });
    if (whole.length > 0 || !ctx.luckysheet_select_save?.length) {
      push(type, whole);
    }
  } else {
    const done = new Set<string>();
    _.forEach(ctx.luckysheet_select_save, (selection) => {
      for (let r = selection.row[0]; r <= selection.row[1]; r += 1) {
        if (hidden(r)) continue;
        for (let c = selection.column[0]; c <= selection.column[1]; c += 1) {
          const range = `${r}_${c}`;
          if (done.has(range)) continue;
          const borderInfo = {
            rangeType: "range",
            borderType: type,
            color,
            style,
            range: normalizeSelection(ctx, [{ row: [r, r], column: [c, c] }]),
          };
          cfg.borderInfo!.push(borderInfo);
          done.add(range);
        }
      }
    });
  }

  // server.saveParam("cg", ctx.currentSheetId, cfg.borderInfo, {
  //   k: "borderInfo",
  // });

  const index = getSheetIndex(ctx, ctx.currentSheetId);
  if (index == null) return;

  ctx.luckysheetfile[index].config = ctx.config;

  // setTimeout(function () {
  //   luckysheetrefreshgrid();
  // }, 1);
}

export function handleMerge(ctx: Context, type: string) {
  if (!checkProtection(ctx, "protected")) return;
  const allowEdit = isAllowEdit(ctx);
  if (!allowEdit) return;
  // if (!checkProtectionNotEnable(ctx.currentSheetId)) {
  //   return;
  // }

  if (selectIsOverlap(ctx)) {
    //   if (isEditMode()) {

    //   } else {

    //   }
    return;
  }

  if (ctx.config.merge != null) {
    let has_PartMC = false;
    if (!ctx.luckysheet_select_save) return;
    for (let s = 0; s < ctx.luckysheet_select_save.length; s += 1) {
      const r1 = ctx.luckysheet_select_save[s].row[0];
      const r2 = ctx.luckysheet_select_save[s].row[1];
      const c1 = ctx.luckysheet_select_save[s].column[0];
      const c2 = ctx.luckysheet_select_save[s].column[1];

      has_PartMC = hasPartMC(ctx, ctx.config, r1, r2, c1, c2);

      if (has_PartMC) {
        break;
      }
    }

    if (has_PartMC) {
      // if (isEditMode()) {

      // } else {

      // }
      return;
    }
  }

  const flowdata = getFlowdata(ctx);
  if (!flowdata) return;

  if (!ctx.luckysheet_select_save) return;

  // Merge Across of one column, or down one row, merges nothing (Excel)
  const ranges = ctx.luckysheet_select_save.filter(({ row, column }) => {
    if (type === "merge-horizontal") return column[0] < column[1];
    if (type === "merge-vertical") return row[0] < row[1];
    return true;
  });
  mergeCells(ctx, ctx.currentSheetId, ranges, type);
}

export function handleSort(ctx: Context, isAsc: boolean) {
  sortSelection(ctx, isAsc);
}

// Excel's Freeze Panes menu (see freezePanes) and Split.
const FREEZE_MENU_MODES: Record<string, FreezeMode> = {
  "freeze-panes": "panes",
  "freeze-top-row": "topRow",
  "freeze-first-column": "firstColumn",
  unfreeze: "unfreeze",
};

export function handleFreeze(
  ctx: Context,
  type: string
): "ok" | "tooLarge" | "noop" | undefined {
  // freezing panes is allowed on protected sheets and read-only cells
  if (ctx.allowEdit === false) return undefined;
  if (FREEZE_MENU_MODES[type]) return freezePanes(ctx, FREEZE_MENU_MODES[type]);
  if (type === "split") return toggleSplitPanes(ctx) ? "ok" : "noop";

  const file = ctx.luckysheetfile[getSheetIndex(ctx, ctx.currentSheetId)!];
  if (!file) return "noop";

  if (type === "freeze-cancel") {
    delete file.frozen;
    return "ok";
  }

  const activeSelection = _.last(ctx.luckysheet_select_save);
  if (!activeSelection) return "noop";

  let { row_focus, column_focus } = activeSelection;
  if (row_focus == null || column_focus == null) return "noop";

  const m = ctx.config.merge?.[`${row_focus}_${column_focus}`];
  if (m) {
    row_focus = m.r + m.rs - 1;
    column_focus = m.c + m.cs - 1;
  }

  file.frozen = { type: "both", range: { row_focus, column_focus } };
  if (type === "freeze-row") {
    file.frozen.type = "rangeRow";
  } else if (type === "freeze-col") {
    file.frozen.type = "rangeColumn";
  }
  return "ok";
}

export function handleTextSize(
  ctx: Context,
  cellInput: HTMLDivElement,
  size: number,
  canvas?: CanvasRenderingContext2D
) {
  setAttr(ctx, cellInput, "fs", size, canvas);
}

export function handleSum(
  ctx: Context,
  cellInput: HTMLDivElement,
  fxInput: HTMLDivElement | null | undefined,
  cache?: GlobalCache
) {
  autoSelectionFormula(ctx, cellInput, fxInput, "SUM", cache!);
}

export function handleLink(ctx: Context) {
  const selection = _.last(ctx.luckysheet_select_save);
  if (getFlowdata(ctx) == null || selection == null) return;
  const r = selection.row_focus ?? selection.row[0];
  const c = selection.column_focus ?? selection.column[0];
  if (canChangeLink(ctx, r, c)) showLinkCard(ctx, r, c, true);
}

const handlerMap: Record<string, ToolbarItemClickHandler> = {
  "currency-format": handleAccountingFormat,
  "percentage-format": handlePercentageFormat,
  "number-decrease": handleNumberDecrease,
  "number-increase": handleNumberIncrease,
  "sort-cell": (ctx: Context) => handleSort(ctx, true),
  "merge-all": (ctx: Context) => handleMerge(ctx, "merge-all"),
  "border-all": (ctx: Context) => handleBorder(ctx, "border-all"),
  bold: handleBold,
  italic: handleItalic,
  "strike-through": handleStrikeThrough,
  underline: handleUnderline,
  "clear-format": handleClearFormat,
  "format-painter": handleFormatPainter,
  search: (ctx: Context) => {
    ctx.showSearch = true;
  },
  link: handleLink,
};

const selectedMap: Record<string, ToolbarItemSelectedFunc> = {
  bold: (cell) => cell?.bl === 1,
  italic: (cell) => cell?.it === 1,
  "strike-through": (cell) => cell?.cl === 1,
  underline: (cell) => cell?.un === 1,
};

export function toolbarItemClickHandler(name: string) {
  return handlerMap[name];
}

export function toolbarItemSelectedFunc(name: string) {
  return selectedMap[name];
}
