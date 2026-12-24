import { noteEntries } from "./groupEntries";
import _ from "lodash";
import { Context, getFlowdata } from "../context";
import {
  Cell,
  CellMatrix,
  FormulaDependency,
  Range,
  Selection,
  SingleRange,
} from "../types";
import {
  escapeHtml,
  getSheetIndex,
  indexToColumnChar,
  rgbToHex,
} from "../utils";
import { checkCF, getComputeMap } from "./ConditionFormat";
import { checkDataVerificationInput } from "./dataVerification";
import { checkEditGuards } from "./extensions";
import {
  editNumber,
  formatValue,
  is_date,
  resolveTypedInput,
  valueShowEs,
} from "./format";
import {
  delFunctionGroup,
  execfunction,
  execFunctionGroup,
  functionHTMLGenerate,
  getcellrange,
  iscelldata,
  isFormula,
} from "./formula";
import {
  attrToCssName,
  convertSpanToShareString,
  isInlineStringCell,
  isInlineStringCT,
} from "./inline-string";
import { sheetPrefix } from "./refAdjust";
import { isRealNull, isRealNum, valueIsError } from "./validation";
import { isCellContentHidden } from "./protection";
import { autoGrowRowAfterEdit } from "./autofit";
import { applyQueuedResults, setFormulaCellInfo } from "./formulaHelper";
import {
  getSheetDataCached,
  getSheetIdByNameCached,
  peek,
  peekCell,
} from "./dependencyGraph";
import { onTableCellEdited } from "./tables";
import { applyCellImage, isImageValue } from "./cellImage";
import {
  FORMULA_RESULT_FORMATS,
  inferFormulaFormat,
  FormatLookup,
} from "./formatInference";

// TODO put these in context ref
// let rangestart = false;
// let rangedrag_column_start = false;
// let rangedrag_row_start = false;

/**
 * Excel's "General" horizontal alignment for a cell without an explicit one:
 * numbers and dates right ("2"), booleans and errors centred ("0"), text left.
 */
function generalHorizontalAlign(cell: Cell | null | undefined) {
  const t = cell?.ct?.t;
  if (t === "n" || t === "d") return "2";
  if (t === "b" || t === "e") return "0";
  if (t == null && typeof cell?.v === "number") return "2";
  return "1";
}

export function normalizedCellAttr(
  cell: Cell,
  attr: keyof Cell,
  defaultFontSize = 10
): any {
  const tf = { bl: 1, it: 1, ff: 1, cl: 1, un: 1 };
  let value: any = cell?.[attr];

  if (attr in tf || (attr === "fs" && isInlineStringCell(cell))) {
    value ||= "0";
  } else if (["fc", "bg", "bc"].includes(attr)) {
    if (["fc", "bc"].includes(attr)) {
      value ||= "#000000";
    }
    if (value?.indexOf("rgba") > -1) {
      value = rgbToHex(value);
    }
  } else if (attr.substring(0, 2) === "bs") {
    value ||= "none";
  } else if (attr === "ht" || attr === "vt") {
    const defaultValue = attr === "ht" ? generalHorizontalAlign(cell) : "0";
    value = !_.isNil(value) ? value.toString() : defaultValue;
    if (["0", "1", "2"].indexOf(value.toString()) === -1) {
      value = defaultValue;
    }
  } else if (attr === "fs") {
    value ||= defaultFontSize.toString();
  } else if (attr === "tb" || attr === "tr") {
    value ||= "0";
  }

  return value;
}

export function normalizedAttr(
  data: CellMatrix,
  r: number,
  c: number,
  attr: keyof Cell
): any {
  if (!data || !data[r]) {
    console.warn("cell (%d, %d) is null", r, c);
    return null;
  }
  const cell = data[r][c];
  if (!cell) return undefined;
  return normalizedCellAttr(cell, attr);
}

export function getCellValue(
  r: number,
  c: number,
  data: CellMatrix,
  attr?: keyof Cell
) {
  if (!attr) {
    attr = "v";
  }

  let d_value;

  if (!_.isNil(r) && !_.isNil(c)) {
    d_value = data[r][c];
  } else if (!_.isNil(r)) {
    d_value = data[r];
  } else if (!_.isNil(c)) {
    const newData = data[0].map((col, i) => {
      return data.map((row) => {
        return row[i];
      });
    });
    d_value = newData[c];
  } else {
    return data;
  }

  let retv: any = d_value;

  if (_.isPlainObject(d_value)) {
    const d = d_value as Cell;
    retv = d[attr];

    if (attr === "f" && !_.isNil(retv)) {
      retv = functionHTMLGenerate(retv);
    } else if (attr === "f") {
      retv = (d as Cell).v;
    } else if (d && d.ct && d.ct.t === "d") {
      retv = d.m;
    }
  }

  if (retv === undefined) {
    retv = null;
  }

  return retv;
}

/**
 * Format of the date/time function a formula starts with (=TODAY() → a date
 * format), or undefined. See inferFormulaFormat for the full rule set.
 */
export function formulaResultFormat(formula: string | undefined) {
  const name = /^=\s*([A-Za-z][A-Za-z0-9_.]*)\s*\(/.exec(formula || "")?.[1];
  return name ? FORMULA_RESULT_FORMATS[name.toUpperCase()] : undefined;
}

/** Cell reader for format inference: the formula's sheet or a named one. */
function formatLookup(
  ctx: Context | null | undefined,
  d: CellMatrix
): FormatLookup {
  return (sheet, r, c) => {
    if (sheet == null) return d[r]?.[c];
    if (!ctx) return null;
    return peekCell(
      // a 3-D reference: its first sheet
      getSheetDataCached(
        ctx,
        getSheetIdByNameCached(ctx, sheet.split(":")[0]) ?? undefined
      ),
      r,
      c
    );
  };
}

/**
 * Store a formula's computed value and its display text on the cell. When
 * the formula is `entered`, a General cell takes the format Excel infers from
 * it: =A1+7 over a date is a date, =SUM(B1:B9) over currency is currency (see
 * formatInference.ts for the rule table); a recalculation leaves it alone.
 * Text stays text, also when it looks like a number (="007").
 */
function setFormulaResult(cell: Cell, value: any, entered?: FormatLookup) {
  let fa = cell.ct?.fa || "General";
  const isNumber = typeof value === "number";
  if (entered && cell.f && fa === "General") {
    fa = inferFormulaFormat(cell.f, entered) || fa;
  }
  if (_.isBoolean(value)) {
    cell.v = value;
    cell.m = value ? "TRUE" : "FALSE";
    cell.ct = { fa, t: "b" };
  } else if (valueIsError(value)) {
    cell.v = value;
    cell.m = `${value}`;
    cell.ct = { fa, t: "e" };
  } else if (isNumber) {
    cell.v = value;
    if (fa !== "@") {
      cell.ct = { fa, t: is_date(fa) ? "d" : "n" };
    }
    cell.m = Number.isFinite(cell.v) ? formatValue(fa, cell.v) : `${cell.v}`;
  } else {
    cell.v = value;
    cell.m = formatValue(fa, `${value}`);
    cell.ct = fa === "@" ? { fa, t: "s" } : { fa, t: "g" };
  }
}

/** Store what the formula of another cell spills into this one. */
export function setSpilledValue(
  ctx: Context,
  r: number,
  c: number,
  d: CellMatrix,
  v: any
) {
  if (isImageValue(v)) {
    setCellValue(ctx, r, c, d, { v });
    return;
  }
  const cell = d[r][c] ?? {};
  delete cell.img;
  setFormulaResult(cell, v);
  d[r][c] = cell;
}

export function setCellValue(
  ctx: Context,
  r: number,
  c: number,
  d: CellMatrix | null | undefined,
  v: any
) {
  if (_.isNil(d)) {
    d = getFlowdata(ctx);
  }
  if (!d) return;

  // let cell = $.extend(true, {}, d[r][c]);
  let cell = d[r][c];
  const formulaBefore = cell?.f;
  const calculated = !!cell?.ct?.fa || !isRealNull(cell?.v);

  let vupdate;

  if (isImageValue(v)) {
    vupdate = v;
  } else if (_.isPlainObject(v)) {
    if (_.isNil(cell)) {
      cell = v;
    } else {
      if (!_.isNil(v.f)) {
        cell.f = v.f;
      } else if ("f" in cell) {
        delete cell.f;
      }

      if (!_.isNil(v.ct)) {
        cell.ct = v.ct;
      }
    }

    if (_.isPlainObject(v.v) && !isImageValue(v.v)) {
      vupdate = v.v.v;
    } else {
      vupdate = v.v;
    }
  } else {
    vupdate = v;
  }

  // a picture (IMAGE() result, placed picture): `img` plus its alt text
  if (isImageValue(vupdate)) {
    if (!_.isPlainObject(cell)) cell = {};
    applyCellImage(cell!, vupdate);
    d[r][c] = cell;
    return;
  }

  // the text a formula gives can be empty or a space: the cell is not blank
  const isFormulaText =
    typeof vupdate === "string" && _.isPlainObject(cell) && !_.isNil(cell!.f);
  if (isRealNull(vupdate) && !isFormulaText) {
    if (_.isPlainObject(cell)) {
      delete cell!.m;
      // @ts-ignore
      delete cell.v;
      delete cell!.img;
    } else {
      cell = null;
    }

    d[r][c] = cell;

    return;
  }

  if (
    isRealNull(cell) ||
    ((_.isString(cell) || _.isNumber(cell)) && cell === v)
  ) {
    cell = {};
  }

  if (!cell) return;
  // any other value replaces a picture
  if (cell.img) delete cell.img;

  const vupdateStr = vupdate.toString();

  if (!_.isNil(cell.f)) {
    // Formula result: not re-interpreted as typed input (="1/2" stays text).
    // (some commands put the formula into the cell before its first result)
    const entered = cell.f !== formulaBefore || !calculated;
    setFormulaResult(cell, vupdate, entered ? formatLookup(ctx, d) : undefined);
  } else if (vupdateStr.substr(0, 1) === "'") {
    cell.m = vupdateStr.substr(1);
    cell.ct = { fa: "@", t: "s" };
    cell.v = vupdateStr.substr(1);
    cell.qp = 1;
  } else if (cell.qp === 1) {
    cell.m = vupdateStr;
    cell.ct = { fa: "@", t: "s" };
    cell.v = vupdateStr;
  } else {
    // Typed input: recognise numbers, dates, % etc. like Excel, keeping the
    // cell's existing number format where Excel would.
    const typed = resolveTypedInput(vupdate, cell.ct?.fa);
    cell.v = typed.v;
    cell.ct = { fa: typed.fa, t: typed.t };
    cell.m = formatValue(typed.fa, typed.v);
  }

  // if (!server.allowUpdate && !luckysheetConfigsetting.pointEdit) {
  //   if (
  //     !_.isNil(cell.ct) &&
  //     /^(w|W)((0?)|(0\.0+))$/.test(cell.ct.fa) === false &&
  //     cell.ct.t === "n" &&
  //     !_.isNil(cell.v) &&
  //     parseInt(cell.v, 10).toString().length > 4
  //   ) {
  //     const autoFormatw = luckysheetConfigsetting.autoFormatw
  //       .toString()
  //       .toUpperCase();
  //     const { accuracy } = luckysheetConfigsetting;

  //     const sfmt = setAccuracy(autoFormatw, accuracy);

  //     if (sfmt !== "General") {
  //       cell.ct.fa = sfmt;
  //       cell.m = update(sfmt, cell.v);
  //     }
  //   }
  // }

  d[r][c] = cell;
}

export function getRealCellValue(
  r: number,
  c: number,
  data: CellMatrix,
  attr?: keyof Cell
) {
  let value = getCellValue(r, c, data, "m");
  if (_.isNil(value)) {
    value = getCellValue(r, c, data, attr);
    if (_.isNil(value)) {
      const ct = getCellValue(r, c, data, "ct");
      if (isInlineStringCT(ct)) {
        value = ct.s;
      }
    }
  }

  return value;
}

export function mergeBorder(
  ctx: Context,
  data: CellMatrix,
  row_index: number,
  col_index: number
) {
  // read without drafting: a draft row read makes immer copy every row
  const d = peek(data);
  if (!d || !d[row_index]) {
    console.warn("Merge info is null", row_index, col_index);
    return null;
  }
  const value = d[row_index][col_index];
  if (!value) return null;

  if (value?.mc) {
    const margeMaindata = value.mc;
    if (!margeMaindata) {
      console.warn("Merge info is null", row_index, col_index);
      return null;
    }
    col_index = margeMaindata.c;
    row_index = margeMaindata.r;

    if (_.isNil(d?.[row_index]?.[col_index])) {
      console.warn("Main merge Cell info is null", row_index, col_index);
      return null;
    }
    const col_rs = d[row_index]?.[col_index]?.mc?.cs;
    const row_rs = d[row_index]?.[col_index]?.mc?.rs;
    const mergeMain = d[row_index]?.[col_index]?.mc;

    if (
      !mergeMain ||
      _.isNil(mergeMain?.rs) ||
      _.isNil(mergeMain?.cs) ||
      _.isNil(col_rs) ||
      _.isNil(row_rs)
    ) {
      console.warn("Main merge info is null", mergeMain);
      return null;
    }

    let start_r: number;
    let end_r: number;
    let row: number | undefined;
    let row_pre: number | undefined;
    for (let r = row_index; r < mergeMain.rs + row_index; r += 1) {
      if (r === 0) {
        start_r = -1;
      } else {
        start_r = ctx.visibledatarow[r - 1] - 1;
      }

      end_r = ctx.visibledatarow[r];

      if (row_pre === undefined) {
        row_pre = start_r;
        row = end_r;
      } else if (row !== undefined) {
        row += end_r - start_r - 1;
      }
    }

    let start_c: number;
    let end_c: number;
    let col: number | undefined;
    let col_pre: number | undefined;

    for (let c = col_index; c < mergeMain.cs + col_index; c += 1) {
      if (c === 0) {
        start_c = 0;
      } else {
        start_c = ctx.visibledatacolumn[c - 1];
      }

      end_c = ctx.visibledatacolumn[c];

      if (col_pre === undefined) {
        col_pre = start_c;
        col = end_c;
      } else if (col !== undefined) {
        col += end_c - start_c;
      }
    }

    if (_.isNil(row_pre) || _.isNil(col_pre) || _.isNil(row) || _.isNil(col)) {
      console.warn(
        "Main merge info row_pre or col_pre or row or col is null",
        mergeMain
      );
      return null;
    }

    return {
      row: [row_pre, row, row_index, row_index + row_rs - 1],
      column: [col_pre, col, col_index, col_index + col_rs - 1],
    };
  }
  return null;
}

function mergeMove(
  ctx: Context,
  mc: any,
  columnseleted: number[],
  rowseleted: number[],
  s: Partial<Selection>,
  top: number,
  height: number,
  left: number,
  width: number
) {
  const row_st = mc.r;
  const row_ed = mc.r + mc.rs - 1;
  const col_st = mc.c;
  const col_ed = mc.c + mc.cs - 1;
  let ismatch = false;

  columnseleted[0] = Math.min(columnseleted[0], columnseleted[1]);
  rowseleted[0] = Math.min(rowseleted[0], rowseleted[1]);

  if (
    (columnseleted[0] <= col_st &&
      columnseleted[1] >= col_ed &&
      rowseleted[0] <= row_st &&
      rowseleted[1] >= row_ed) ||
    (!(columnseleted[1] < col_st || columnseleted[0] > col_ed) &&
      !(rowseleted[1] < row_st || rowseleted[0] > row_ed))
  ) {
    const flowdata = getFlowdata(ctx);
    if (!flowdata) return null;

    const margeset = mergeBorder(ctx, flowdata, mc.r, mc.c);
    if (margeset) {
      const row = margeset.row[1];
      const row_pre = margeset.row[0];
      const col = margeset.column[1];
      const col_pre = margeset.column[0];

      if (!(columnseleted[1] < col_st || columnseleted[0] > col_ed)) {
        if (rowseleted[0] <= row_ed && rowseleted[0] >= row_st) {
          height += top - row_pre;
          top = row_pre;
          rowseleted[0] = row_st;
        }

        if (rowseleted[1] >= row_st && rowseleted[1] <= row_ed) {
          if (s.row_focus! >= row_st && s.row_focus! <= row_ed) {
            height = row - top;
          } else {
            height = row - top;
          }

          rowseleted[1] = row_ed;
        }
      }

      if (!(rowseleted[1] < row_st || rowseleted[0] > row_ed)) {
        if (columnseleted[0] <= col_ed && columnseleted[0] >= col_st) {
          width += left - col_pre;
          left = col_pre;
          columnseleted[0] = col_st;
        }

        if (columnseleted[1] >= col_st && columnseleted[1] <= col_ed) {
          if (s.column_focus! >= col_st && s.column_focus! <= col_ed) {
            width = col - left;
          } else {
            width = col - left;
          }

          columnseleted[1] = col_ed;
        }
      }

      ismatch = true;
    }
  }

  if (ismatch) {
    return [columnseleted, rowseleted, top, height, left, width];
  }
  return null;
}

export function mergeMoveMain(
  ctx: Context,
  columnseleted: number[],
  rowseleted: number[],
  s: Partial<Selection>,
  top: number,
  height: number,
  left: number,
  width: number
) {
  const mergesetting = ctx.config.merge;

  if (!mergesetting) {
    return null;
  }

  const mcset = Object.keys(mergesetting);

  rowseleted[1] = Math.max(rowseleted[0], rowseleted[1]);
  columnseleted[1] = Math.max(columnseleted[0], columnseleted[1]);

  let offloop = true;
  const mergeMoveData: any = {};

  while (offloop) {
    offloop = false;

    for (let i = 0; i < mcset.length; i += 1) {
      const key = mcset[i];
      const mc = mergesetting[key];

      if (key in mergeMoveData) {
        continue;
      }

      const changeparam = mergeMove(
        ctx,
        mc,
        columnseleted,
        rowseleted,
        s,
        top,
        height,
        left,
        width
      );

      if (changeparam != null) {
        mergeMoveData[key] = mc;

        // @ts-ignore
        [columnseleted, rowseleted, top, height, left, width] = changeparam;

        offloop = true;
      } else {
        delete mergeMoveData[key];
      }
    }
  }

  return [columnseleted, rowseleted, top, height, left, width];
}

// eslint-disable-next-line @typescript-eslint/no-unused-vars
export function cancelFunctionrangeSelected(ctx: Context) {
  if (ctx.formulaCache.selectingRangeIndex === -1) {
    ctx.formulaRangeSelect = undefined;
  }
  // $("#luckysheet-row-count-show, #luckysheet-column-count-show").hide();
  // // $("#luckysheet-cols-h-selected, #luckysheet-rows-h-selected").hide();
  // $("#luckysheet-formula-search-c, #luckysheet-formula-help-c").hide();
}

export function cancelNormalSelected(ctx: Context) {
  cancelFunctionrangeSelected(ctx);

  ctx.luckysheetCellUpdate = [];
  ctx.formulaRangeHighlight = [];
  ctx.functionHint = null;
  ctx.functionCandidates = [];
  // $("#fortune-formula-functionrange .fortune-formula-functionrange-highlight").remove();
  // $("#luckysheet-input-box").removeAttr("style");
  // $("#luckysheet-input-box-index").hide();
  // $("#luckysheet-wa-functionbox-cancel, #luckysheet-wa-functionbox-confirm").removeClass("luckysheet-wa-calculate-active");

  const { formulaCache } = ctx;
  formulaCache.rangestart = false;
  formulaCache.rangedrag_column_start = false;
  formulaCache.rangedrag_row_start = false;
}

/** Half a second: closer dates and times are the same. */
const SAME_TIME = 0.5 / 86400;

/**
 * The text a date is edited as: the one shown when it is read as the same
 * date, else the whole date and time ("1-Jan" has no year; Excel).
 */
export function dateEditText(cell: Cell): string | null {
  const { v, ct } = cell;
  if (ct?.t !== "d" || typeof v !== "number" || cell.m == null) return null;
  const shown = String(cell.m);
  const day = Math.floor(v);
  const isSame = (text: string) => {
    const typed = resolveTypedInput(text, ct.fa);
    return typeof typed.v === "number" && Math.abs(typed.v - v) < SAME_TIME;
  };
  if (isSame(shown)) return shown;
  // no date at all (a negative number): shown as #####
  if (/^#+$/.test(shown)) return String(editNumber(v));
  const times = ["h:mm", "h:mm:ss"].map((code) => formatValue(code, v - day));
  // (the year first is read the same whatever the format of the cell)
  const dates = ["m/d/yyyy", "yyyy-mm-dd"].map((code) =>
    formatValue(code, day)
  );
  const whole =
    day === 0
      ? times
      : dates.flatMap((date) => [
          date,
          ...times.map((time) => `${date} ${time}`),
        ]);
  return whole.find(isSame) ?? shown;
}

/**
 * The text an editor opens with for a cell without rich text: its formula, or
 * its value (with the apostrophe that makes it text).
 */
export function getCellEditText(r: number, c: number, matrix: CellMatrix) {
  // read without drafting (see peek)
  const data = peek(matrix);
  const cell = peek(data[r]?.[c]);
  if (cell == null) return "";
  if (cell.f) return cell.f;
  const text = dateEditText(cell) ?? valueShowEs(r, c, data);
  if (text == null) return "";
  return cell.qp === 1 ? `'${text}` : `${text}`;
}

/** Whether what is typed into the cell is text, a formula too (Excel). */
export function isTextCell(cell: Cell | null | undefined) {
  // a text that only its apostrophe makes one is replaced by any entry
  return cell?.ct?.fa === "@" && cell.qp !== 1;
}

/**
 * Enters the text of `$input` (or `value`) into a cell. Returns false when
 * the entry is refused. A `typed` entry is read as the format of the cell
 * tells: it is no formula in a cell formatted as text.
 */
export function updateCell(
  ctx: Context,
  r: number,
  c: number,
  $input?: HTMLDivElement | null,
  value?: any,
  canvas?: CanvasRenderingContext2D,
  typed = !value
): boolean {
  let inputText = $input?.innerText;
  const inputHtml = $input?.innerHTML;
  const flowdata = getFlowdata(ctx);
  if (!flowdata) return false;
  applyQueuedResults(ctx);

  // if (!_.isNil(rangetosheet) && rangetosheet !== ctx.currentSheetId) {
  //   sheetmanage.changeSheetExec(rangetosheet);
  // }

  // if (!checkProtectionLocked(r, c, ctx.currentSheetId)) {
  //   return;
  // }

  if (!checkDataVerificationInput(ctx, r, c, inputText ?? value)) {
    cancelNormalSelected(ctx);
    return false;
  }
  // read-only regions registered by features (data table bodies, ...)
  const refused = checkEditGuards(
    ctx,
    [{ row: [r, r], column: [c, c] }],
    "edit"
  );
  if (refused) {
    ctx.warnDialog = refused;
    cancelNormalSelected(ctx);
    return false;
  }

  // a formula hidden on a protected sheet is not in the editor either:
  // leaving it untouched must not erase the cell
  if ($input && !inputText?.trim() && isCellContentHidden(ctx, r, c)) {
    cancelNormalSelected(ctx);
    return false;
  }

  let curv = flowdata[r][c];

  // ctx.old value for hook function
  const oldValue = ctx.hooks.afterUpdateCell ? _.cloneDeep(curv) : undefined;

  const isPrevInline = isInlineStringCell(curv);
  let isCurInline =
    inputText?.slice(0, 1) !== "=" && inputHtml?.substring(0, 5) === "<span";

  let isCopyVal = false;
  // several lines of text become rich text; a formula keeps its line
  // breaks (Alt+Enter in a formula only formats it)
  if (
    !isCurInline &&
    inputText &&
    inputText.length > 0 &&
    !inputText.startsWith("=")
  ) {
    const splitArr = inputText
      .replace(/\r\n/g, "_x000D_")
      .replace(/&#13;&#10;/g, "_x000D_")
      .replace(/\r/g, "_x000D_")
      .replace(/\n/g, "_x000D_")
      .split("_x000D_");
    if (splitArr.length > 1 && inputHtml !== "<br>") {
      isCopyVal = true;
      isCurInline = true;
      // the apostrophe that makes a text is no part of it
      inputText = splitArr.join("\r\n").replace(/^'/, "");
    }
  }

  const entered = value || $input?.innerText;

  if (ctx.hooks.beforeUpdateCell?.(r, c, entered) === false) {
    cancelNormalSelected(ctx);
    return false;
  }

  if (!isCurInline && !isPrevInline) {
    let unchanged;
    if (isRealNull(entered)) {
      unchanged = !curv || (isRealNull(curv.v) && !curv.f);
    } else if (curv && !_.isObject(entered)) {
      // digits stored as text become a number once they are entered again
      const reentered =
        curv.ct?.t === "s" &&
        curv.ct.fa !== "@" &&
        curv.qp !== 1 &&
        !curv.f &&
        isRealNum(entered);
      unchanged =
        !reentered && `${entered}` === getCellEditText(r, c, flowdata);
    }
    if (unchanged) {
      if (!isRealNull(entered)) noteEntries(ctx, { row: [r], column: [c] });
      cancelNormalSelected(ctx);
      return true;
    }
  }

  if (curv?.ct && !value && !isCurInline && isPrevInline) {
    delete curv.ct.s;
    curv.ct.t = "g";
    curv.ct.fa = "General";
  } else if (isCurInline) {
    // the cell's formula goes, with the values it spilled
    delFunctionGroup(ctx, r, c);
    if (!_.isPlainObject(curv)) {
      curv = {};
    }
    curv ||= {};
    const fontSize = curv.fs || ctx.defaultFontSize || 10;

    if (!curv.ct) {
      curv.ct = {};
      curv.ct.fa = "General";
    }

    curv.ct.t = "inlineStr";
    curv.ct.s = convertSpanToShareString($input!.querySelectorAll("span"), {
      ...curv,
      fs: fontSize,
    });
    delete curv.fs;
    delete curv.f;
    delete curv.v;
    delete curv.m;
    curv.fs = fontSize;
    if (isCopyVal) {
      curv.ct.s = [
        {
          v: inputText,
          fs: fontSize,
        },
      ];
    }
  }

  value = entered;
  const isText = typed && isTextCell(curv);
  // an entry without an apostrophe takes the old one away
  if (
    curv?.qp === 1 &&
    !isCurInline &&
    !_.isObject(value) &&
    !isRealNull(value) &&
    `${value}`[0] !== "'"
  ) {
    delete curv.qp;
    if (curv.ct?.fa === "@") curv.ct = { fa: "General", t: "g" };
  }

  if (!isCurInline) {
    if (_.isString(value) && value.slice(0, 1) === "=" && value.length > 1) {
    } else if (
      _.isPlainObject(curv) &&
      curv &&
      curv.ct &&
      curv.ct.fa &&
      curv.ct.fa !== "@" &&
      !isRealNull(value)
    ) {
      delete curv.m; // Update time m processing will actually delete the parameters of the cell data (the flowdata has been deleted)
      if (curv.f) {
        // If it turns out to be a formula but the updated data is not a formula, delete the formula.
        delete curv.f;
      }
    }
  }

  // TODO window.luckysheet_getcelldata_cache = null;

  // oxlint-disable-next-line no-unused-vars -- legacy flags, set but unread
  let isRunExecFunction = true;

  const d = flowdata; // TODO const d = editor.deepCopyFlowData(flowdata);
  // oxlint-disable-next-line no-unused-vars -- legacy flags, set but unread
  let dynamicArrayItem = null;

  if (_.isPlainObject(curv)) {
    if (!isCurInline) {
      if (!isText && isFormula(value)) {
        const v = execfunction(ctx, value, r, c, undefined, undefined, true);
        isRunExecFunction = false;
        curv = { ...peekCell(d, r, c) } as Cell;
        [, curv.v, curv.f] = v;

        if (v.length === 4 && v[3].type === "dynamicArrayItem") {
          dynamicArrayItem = v[3].data;
        }
      }
      // from API setCellValue,luckysheet.setCellValue(0, 0, {f: "=sum(D1)", bg:"#0188fb"}),value is an object, so get attribute f as value
      else if (_.isPlainObject(value)) {
        const valueFunction = value.f;

        if (isFormula(valueFunction)) {
          const v = execfunction(
            ctx,
            valueFunction,
            r,
            c,
            undefined,
            undefined,
            true
          );
          isRunExecFunction = false;
          // get v/m/ct

          curv = { ...peekCell(d, r, c) } as Cell;
          [, curv.v, curv.f] = v;

          if (v.length === 4 && v[3].type === "dynamicArrayItem") {
            dynamicArrayItem = v[3].data;
          }
        }
        // from API setCellValue,luckysheet.setCellValue(0, 0, {f: "=sum(D1)", bg:"#0188fb"}),value is an object, so get attribute f as value
        else {
          Object.keys(value).forEach((attr) => {
            (curv as any)[attr] = value[attr];
          });
        }
      } else {
        delFunctionGroup(ctx, r, c);
        execFunctionGroup(ctx, r, c, value ?? "");
        isRunExecFunction = false;

        curv = { ...peekCell(d, r, c) } as Cell;
        curv.v = value;

        delete curv.f;
      }
    }
    value = curv;
  } else {
    if (isFormula(value)) {
      const v = execfunction(ctx, value, r, c, undefined, undefined, true);
      isRunExecFunction = false;
      value = {
        v: v[1],
        f: v[2],
      };

      if (v.length === 4 && v[3].type === "dynamicArrayItem") {
        dynamicArrayItem = v[3].data;
      }
    }
    // from API setCellValue,luckysheet.setCellValue(0, 0, {f: "=sum(D1)", bg:"#0188fb"}),value is an object, so get attribute f as value
    else if (_.isPlainObject(value)) {
      const valueFunction = value.f;

      if (isFormula(valueFunction)) {
        const v = execfunction(
          ctx,
          valueFunction,
          r,
          c,
          undefined,
          undefined,
          true
        );
        isRunExecFunction = false;
        // value = {
        //     "v": v[1],
        //     "f": v[2]
        // };

        // update attribute v
        [, value.v, value.f] = v;

        if (v.length === 4 && v[3].type === "dynamicArrayItem") {
          // eslint-disable-next-line @typescript-eslint/no-unused-vars
          dynamicArrayItem = v[3].data;
        }
      } else {
        const v = curv;
        if (_.isNil(value.v)) {
          value.v = v;
        }
      }
    } else {
      delFunctionGroup(ctx, r, c);
      execFunctionGroup(ctx, r, c, value ?? "");
      // eslint-disable-next-line @typescript-eslint/no-unused-vars
      isRunExecFunction = false;
    }
  }

  // value maybe an object
  setCellValue(ctx, r, c, d, value);
  if (isCurInline) execFunctionGroup(ctx, r, c, null);
  cancelNormalSelected(ctx);

  /*
  let RowlChange = false;
  const cfg =
    ctx.luckysheetfile?.[getSheetIndex(ctx, ctx.currentSheetId)]?.config ||
    {};
  if (!cfg.rowlen) {
    cfg.rowlen = {};
  }
  */

  // wrapped text: rows without a custom height follow their content (Excel)
  // (measured on an offscreen canvas when the caller has none)
  autoGrowRowAfterEdit(ctx, r, c, { renderCtx: canvas });

  /*
  let dynamicArray = null;
  if (dynamicArrayItem) {
    // let file = ctx.luckysheetfile[getSheetIndex(ctx.currentSheetId)];
    dynamicArray = $.extend(
      true,
      [],
      this.insertUpdateDynamicArray(dynamicArrayItem)
    );
    // dynamicArray.push(dynamicArrayItem);
  }

  let allParam = {
    dynamicArray,
  };

  if (RowlChange) {
    allParam = {
      cfg,
      dynamicArray,
      RowlChange,
    };
  }
  */

  if (ctx.hooks.afterUpdateCell) {
    const newValue = _.cloneDeep(flowdata[r][c]);
    const { afterUpdateCell } = ctx.hooks;
    setTimeout(() => {
      afterUpdateCell?.(r, c, oldValue, newValue);
    });
  }

  setFormulaCellInfo(ctx, { r, c, id: ctx.currentSheetId });
  ctx.formulaCache.execFunctionGlobalData = null;
  // typing next to a table extends it; header edits rename its columns
  onTableCellEdited(ctx, ctx.currentSheetId, r, c);
  return true;
}

export function getOrigincell(ctx: Context, r: number, c: number, i: string) {
  const data = getFlowdata(ctx, i);
  if (_.isNil(r) || _.isNil(c)) {
    return null;
  }

  if (!data || !data[r] || !data[r][c]) {
    return null;
  }
  return data[r][c];
}

export function getcellFormula(
  ctx: Context,
  r: number,
  c: number,
  i: string,
  data?: any
) {
  let cell;
  if (_.isNil(data)) {
    cell = getOrigincell(ctx, r, c, i);
  } else {
    cell = data[r][c];
  }

  if (_.isNil(cell)) {
    return null;
  }

  return cell.f;
}

export function getRange(ctx: Context) {
  const rangeArr = _.cloneDeep(ctx.luckysheet_select_save);
  const result: Range = [];
  if (!rangeArr) return result;

  for (let i = 0; i < rangeArr.length; i += 1) {
    const rangeItem = rangeArr[i];
    const temp = {
      row: rangeItem.row,
      column: rangeItem.column,
    };
    result.push(temp);
  }
  return result;
}

export function getFlattenedRange(ctx: Context, range?: Range) {
  range = range || getRange(ctx);

  const result: { r: number; c: number }[] = [];

  range.forEach((ele) => {
    const rs = ele.row;
    const cs = ele.column;
    for (let r = rs[0]; r <= rs[1]; r += 1) {
      for (let c = cs[0]; c <= cs[1]; c += 1) {
        result.push({ r, c });
      }
    }
  });
  return result;
}

export function getRangetxt(
  ctx: Context,
  sheetId: string,
  range: SingleRange,
  currentId?: string
) {
  let sheettxt = "";

  if (currentId == null) {
    currentId = ctx.currentSheetId;
  }

  if (sheetId !== currentId) {
    const index = getSheetIndex(ctx, sheetId);
    if (index == null) return "";
    sheettxt = sheetPrefix(ctx.luckysheetfile[index].name);
  }

  const row0 = range.row[0];
  const row1 = range.row[1];
  const column0 = range.column[0];
  const column1 = range.column[1];

  if (row0 == null && row1 == null) {
    return `${sheettxt + indexToColumnChar(column0)}:${indexToColumnChar(
      column1
    )}`;
  }
  if (column0 == null && column1 == null) {
    return `${sheettxt + (row0 + 1)}:${row1 + 1}`;
  }

  if (
    (column0 === column1 && row0 === row1) ||
    (column1 === undefined && row1 === undefined)
  ) {
    return sheettxt + indexToColumnChar(column0) + (row0 + 1);
  }

  return `${
    sheettxt + indexToColumnChar(column0) + (row0 + 1)
  }:${indexToColumnChar(column1)}${row1 + 1}`;
}

/** The cells of one or more references separated by commas (none: not valid). */
export function getRangeByTxt(ctx: Context, txt: string) {
  // the name of a sheet can have commas
  const refs = txt.match(/(?:'(?:[^']|'')*'|[^,'])+/g) ?? [];
  const range: (FormulaDependency | null)[] = [];
  for (let i = 0; i < refs.length; i += 1) {
    if (!iscelldata(refs[i])) return [];
    range.push(getcellrange(ctx, refs[i]));
  }
  return range;
}

export function isAllSelectedCellsInStatus(
  ctx: Context,
  attr: keyof Cell,
  status: any
) {
  // editing mode
  if (!_.isEmpty(ctx.luckysheetCellUpdate)) {
    const w = window.getSelection();
    if (!w) return false;
    if (w.rangeCount === 0) return false;
    const range = w.getRangeAt(0);
    if (range.collapsed === true) {
      return false;
    }
    const { endContainer } = range;
    const { startContainer } = range;
    // @ts-ignore
    const cssField = _.camelCase(attrToCssName[attr]);
    if (startContainer === endContainer) {
      return !_.isEmpty(
        // @ts-ignore
        startContainer.parentElement?.style[cssField]
      );
    }
    if (
      startContainer.parentElement?.tagName === "SPAN" &&
      endContainer.parentElement?.tagName === "SPAN"
    ) {
      const startSpan = startContainer.parentNode as HTMLElement | null;
      const endSpan = endContainer.parentNode as HTMLElement | null;
      const allSpans = startSpan?.parentNode?.querySelectorAll("span");
      if (allSpans) {
        const startSpanIndex = _.indexOf(allSpans, startSpan);
        const endSpanIndex = _.indexOf(allSpans, endSpan);
        const rangeSpans = [];
        for (let i = startSpanIndex; i <= endSpanIndex; i += 1) {
          rangeSpans.push(allSpans[i]);
        }
        // @ts-ignore
        return _.every(rangeSpans, (s) => !_.isEmpty(s.style[cssField]));
      }
    }
  }

  const cells = getFlattenedRange(ctx);
  const flowdata = getFlowdata(ctx);

  return cells.every(({ r, c }) => {
    const cell = flowdata?.[r]?.[c];
    if (_.isNil(cell)) {
      return false;
    }
    return cell[attr] === status;
  });
}

export function getFontStyleByCell(
  cell: Cell | null | undefined,
  checksAF?: any[],
  checksCF?: any,
  isCheck = true
) {
  const style: any = {};
  if (!cell) {
    return style;
  }
  // @ts-ignore
  _.forEach(cell, (v, key: keyof Cell) => {
    let value = cell[key];
    if (isCheck) {
      value = normalizedCellAttr(cell, key);
    }
    const valueNum = Number(value);
    if (key === "bl" && valueNum !== 0) {
      style.fontWeight = "bold";
    }

    if (key === "it" && valueNum !== 0) {
      style.fontStyle = "italic";
    }

    // if (key === "ff") {
    //   let f = value;
    //   if (!Number.isNaN(valueNum)) {
    //     f = locale_fontarray[parseInt(value)];
    //   } else {
    //     f = value;
    //   }
    //   style += "font-family: " + f + ";";
    // }

    if (key === "fs" && valueNum > 0) {
      style.fontSize = `${valueNum}pt`;
    }

    if (
      (key === "fc" && value !== "#000000") ||
      (checksAF?.length ?? 0) > 0 ||
      checksCF?.textColor
    ) {
      if (checksCF?.textColor) {
        style.color = checksCF.textColor;
      } else if ((checksAF?.length ?? 0) > 0) {
        [style.color] = checksAF!;
      } else {
        style.color = value;
      }
    }

    if (key === "cl" && valueNum !== 0) {
      style.textDecoration = "line-through";
    }

    if (key === "un" && (valueNum === 1 || valueNum === 3)) {
      // @ts-ignore
      const color = cell._color ?? cell.fc;
      // @ts-ignore
      const fs = cell._fontSize ?? cell.fs;
      style.borderBottom = `${Math.floor(fs / 9)}px solid ${color}`;
    }
  });
  return style;
}

export function getStyleByCell(
  ctx: Context,
  d: CellMatrix,
  r: number,
  c: number
) {
  let style: any = {};

  //   const af_compute = alternateformat.getComputeMap();
  //   const checksAF = alternateformat.checksAF(r, c, af_compute);
  const checksAF: any = [];

  const cf_compute = getComputeMap(ctx);
  const checksCF = checkCF(r, c, cf_compute);

  const cell = d?.[r]?.[c];
  if (!cell) return {};

  const isInline = isInlineStringCell(cell);
  if ("bg" in cell) {
    const value = normalizedCellAttr(cell, "bg");
    if (checksCF?.cellColor) {
      if (checksCF?.cellColor) {
        style.background = `${checksCF.cellColor}`;
      } else if (checksAF.length > 1) {
        style.background = `${checksAF[1]}`;
      } else {
        style.background = `${value}`;
      }
    }
  }
  if ("ht" in cell) {
    const value = normalizedCellAttr(cell, "ht");
    if (Number(value) === 0) {
      style.textAlign = "center";
    } else if (Number(value) === 2) {
      style.textAlign = "right";
    }
  }

  if ("vt" in cell) {
    const value = normalizedCellAttr(cell, "vt");
    if (Number(value) === 0) {
      style.alignItems = "center";
    } else if (Number(value) === 2) {
      style.alignItems = "flex-end";
    }
  }
  if (!isInline) {
    style = _.assign(style, getFontStyleByCell(cell, checksAF, checksCF));
  }

  return style;
}

export function getInlineStringHTML(r: number, c: number, data: CellMatrix) {
  const ct = getCellValue(r, c, data, "ct");
  if (isInlineStringCT(ct)) {
    const strings = ct.s;
    let value = "";
    for (let i = 0; i < strings.length; i += 1) {
      const strObj = strings[i];
      if (strObj.v) {
        const style = getFontStyleByCell(strObj);
        const styleStr = _.map(style, (v, key) => {
          return `${_.kebabCase(key)}:${_.isNumber(v) ? `${v}px` : v};`;
        }).join("");
        value += `<span class="luckysheet-input-span" index='${i}' style='${escapeHtml(
          styleStr
        )}'>${escapeHtml(strObj.v)}</span>`;
      }
    }
    return value;
  }
  return "";
}

export function getQKBorder(width: string, type: string, color: string) {
  let bordertype = "";

  if (width.toString().indexOf("pt") > -1) {
    const nWidth = parseFloat(width);

    if (nWidth < 1) {
    } else if (nWidth < 1.5) {
      bordertype = "Medium";
    } else {
      bordertype = "Thick";
    }
  } else {
    const nWidth = parseFloat(width);

    if (nWidth < 2) {
    } else if (nWidth < 3) {
      bordertype = "Medium";
    } else {
      bordertype = "Thick";
    }
  }

  let style = 0;
  type = type.toLowerCase();

  if (type === "double") {
    style = 2;
  } else if (type === "dotted") {
    if (bordertype === "Medium" || bordertype === "Thick") {
      style = 3;
    } else {
      style = 10;
    }
  } else if (type === "dashed") {
    if (bordertype === "Medium" || bordertype === "Thick") {
      style = 4;
    } else {
      style = 9;
    }
  } else if (type === "solid") {
    if (bordertype === "Medium") {
      style = 8;
    } else if (bordertype === "Thick") {
      style = 13;
    } else {
      style = 1;
    }
  }

  return [style, color];
}

export function getdatabyselection(
  ctx: Context,
  range: Selection | undefined,
  sheetId: string
) {
  if (range == null && ctx.luckysheet_select_save) {
    [range] = ctx.luckysheet_select_save;
  }

  if (!range) return [];

  if (range.row == null || range.row.length === 0) {
    return [];
  }

  let d;
  let cfg;
  if (sheetId != null && sheetId !== ctx.currentSheetId) {
    d = ctx.luckysheetfile[getSheetIndex(ctx, sheetId)!].data;
    cfg = ctx.luckysheetfile[getSheetIndex(ctx, sheetId)!].config;
  } else {
    d = getFlowdata(ctx);
    cfg = ctx.config;
  }

  const data = [];
  for (let r = range.row[0]; r <= range.row[1]; r += 1) {
    if (d?.[r] == null) {
      continue;
    }
    if (cfg?.rowhidden != null && cfg.rowhidden[r] != null) {
      continue;
    }

    const row = [];

    for (let c = range.column[0]; c <= range.column[1]; c += 1) {
      if (cfg?.colhidden != null && cfg.colhidden[c] != null) {
        continue;
      }
      row.push(d[r][c]);
    }

    data.push(row);
  }
  return data;
}

export function luckysheetUpdateCell(
  ctx: Context,
  row_index: number,
  col_index: number
) {
  ctx.luckysheetCellUpdate = [row_index, col_index];
  // double-click editing is Excel's Edit mode (arrows move the caret)
  ctx.editState = {
    mode: "edit",
    cell: [row_index, col_index],
    sheetId: ctx.currentSheetId,
  };
}

export function getDataBySelectionNoCopy(ctx: Context, range: Selection) {
  if (!range || !range.row || range.row.length === 0) return [];
  const data = [];
  const flowData = getFlowdata(ctx);
  if (!flowData) return [];
  for (let r = range.row[0]; r <= range.row[1]; r += 1) {
    const row = [];
    if (ctx.config.rowhidden != null && ctx.config.rowhidden[r] != null) {
      continue;
    }
    for (let c = range.column[0]; c <= range.column[1]; c += 1) {
      let value = null;
      if (ctx.config.colhidden != null && ctx.config.colhidden[c] != null) {
        continue;
      }
      if (flowData[r] != null && flowData[r][c] != null) {
        value = flowData[r][c];
      }

      row.push(value);
    }

    data.push(row);
  }
  return data;
}
