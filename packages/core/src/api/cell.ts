import _ from "lodash";
import { Context } from "../context";
import {
  delFunctionGroup,
  dropCellCache,
  functionHTMLGenerate,
  getTypeItemHide,
  setCellValue as setCellValueInternal,
  updateCell,
  updateDropCell,
} from "../modules";
import {
  isInlineStringCell,
  isInlineStringCT,
  updateInlineStringFormatOutside,
} from "../modules/inline-string";
import { Cell, Sheet, SingleRange } from "../types";
import { CommonOptions, getSheet } from "./common";
import { INVALID_PARAMS, SHEET_NOT_FOUND } from "./errors";
// @ts-ignore
import SSF from "../modules/ssf";

export function getCellValue(
  ctx: Context,
  row: number,
  column: number,
  options: CommonOptions & { type?: keyof Cell } = {}
) {
  if (!_.isNumber(row) || !_.isNumber(column)) {
    throw new Error("row or column cannot be null or undefined");
  }
  const sheet = getSheet(ctx, options);
  const { type = "v" } = options;
  const targetSheetData = sheet.data;
  // a sheet not shown yet may still hold its cells as celldata
  if (!targetSheetData && !sheet.celldata) {
    throw SHEET_NOT_FOUND;
  }
  const cellData = targetSheetData
    ? targetSheetData[row]?.[column]
    : sheet.celldata!.find(({ r, c }) => r === row && c === column)?.v;
  let ret;

  if (cellData && _.isPlainObject(cellData)) {
    ret = cellData[type];

    if (type === "f" && ret != null) {
      // the formula text as stored ("=SUM(A1:A3)"); the editor's highlighted
      // HTML comes from getCellFormulaHtml
    } else if (type === "f") {
      ret = cellData.v;
    } else if (cellData && cellData.ct && cellData.ct.fa === "yyyy-MM-dd") {
      ret = cellData.m;
    } else if (cellData.ct?.t === "inlineStr") {
      ret = cellData.ct.s.reduce(
        (prev: string, cur: any) => prev + (cur.v ?? ""),
        ""
      );
    }
  }

  if (ret === undefined) {
    ret = null;
  }

  return ret;
}

/**
 * The formula of a cell as the editor's highlighted HTML (reference colours,
 * function names), or null when the cell holds no formula. `getCellValue`
 * with `type: "f"` returns the plain formula text.
 */
export function getCellFormulaHtml(
  ctx: Context,
  row: number,
  column: number,
  options: CommonOptions = {}
): string | null {
  const f = getSheet(ctx, options).data?.[row]?.[column]?.f;
  return _.isString(f) ? functionHTMLGenerate(f) : null;
}

export function setCellValue(
  ctx: Context,
  row: number,
  column: number,
  value: any,
  cellInput: HTMLDivElement | null,
  options: CommonOptions = {}
) {
  if (!_.isNumber(row) || !_.isNumber(column)) {
    throw new Error("row or column cannot be null or undefined");
  }

  const sheet = getSheet(ctx, options);
  if (sheet.data?.[row] == null) throw INVALID_PARAMS;

  const activeSheetId = ctx.currentSheetId;
  ctx.currentSheetId = sheet.id!;
  try {
    setCellValueOnSheet(ctx, row, column, value, cellInput, sheet);
  } finally {
    ctx.currentSheetId = activeSheetId;
  }
}

/** Formats given by name, as the toolbar takes them. */
const NAMED_FORMATS: Record<string, Record<string, string>> = {
  ht: { left: "1", center: "0", right: "2" },
  vt: { top: "1", middle: "0", bottom: "2" },
  tb: { overflow: "1", clip: "0", wrap: "2" },
  tr: {
    none: "0",
    angleup: "1",
    angledown: "2",
    vertical: "3",
    "rotation-up": "4",
    "rotation-down": "5",
  },
};

/** Set an attribute of a cell whose content stays. */
function setAttribute(cell: Cell, attr: string, value: any) {
  if (attr !== "ct") {
    const next = NAMED_FORMATS[attr]?.[value] ?? value;
    updateInlineStringFormatOutside(cell, attr, next);
    (cell as any)[attr] = next;
  } else if (isInlineStringCell(cell) && !isInlineStringCT(value)) {
    // a number format does not change rich text
    cell.ct!.fa = value?.fa ?? cell.ct!.fa;
  } else {
    cell.ct = value;
    if (value?.fa != null && !_.isNil(cell.v) && !cell.img) {
      cell.m = SSF.format(value.fa, cell.v);
    }
  }
}

/** Whether an object of cell attributes brings content, not formats alone. */
const holdsContent = ({ v, f, m, ct, img }: Cell) =>
  [v, f, m, img].some((part) => part != null) || isInlineStringCT(ct);

/** The number format of rich text stays when its text goes. */
function dropRichText(cell: Cell) {
  if (isInlineStringCell(cell)) {
    cell.ct = { fa: cell.ct?.fa ?? "General", t: "g" };
  }
}

function setCellValueOnSheet(
  ctx: Context,
  row: number,
  column: number,
  value: any,
  cellInput: HTMLDivElement | null,
  sheet: Sheet
) {
  const { data } = sheet;
  // if (data.length === 0) {
  //   data = sheetmanage.buildGridData(file);
  // }

  // luckysheetformula.updatecell(row, column, value);
  const formatList = {
    // ct:1, //celltype,Cell value format: text, time, etc.
    bg: 1, // background,#fff000
    ff: 1, // fontfamily,
    fc: 1, // fontcolor
    bl: 1, // Bold
    it: 1, // italic
    fs: 1, // font size
    cl: 1, // Cancelline, 0 Regular, 1 Cancelline
    un: 1, // underline, 0 Regular, 1 underlines, fonts
    vt: 1, // Vertical alignment, 0 middle, 1 up, 2 down
    ht: 1, // Horizontal alignment,0 center, 1 left, 2 right
    mc: 1, // Merge Cells
    tr: 1, // Text rotation,0: 0、1: 45 、2: -45、3 Vertical text、4: 90 、5: -90
    tb: 1, // Text wrap,0 truncation, 1 overflow, 2 word wrap
    // v: 1, //Original value
    // m: 1, //Display value
    rt: 1, // text rotation angle 0-180 alignment
    // f: 1, //formula
    qp: 1, // quotePrefix, show number as string
  };

  if (value == null || value.toString().length === 0) {
    const cell = data?.[row]?.[column];
    if (cell && typeof cell === "object") {
      delete cell.f;
      dropRichText(cell);
    }
    delFunctionGroup(ctx, row, column, sheet.id);
    setCellValueInternal(ctx, row, column, data, value);
  } else if (value instanceof Object && !holdsContent(value)) {
    const cell = data![row][column] ?? {};
    _.forEach(value, (v, attr) => setAttribute(cell, attr, v));
    data![row][column] = cell;
  } else if (value instanceof Object) {
    const curv: Cell = {};
    if (data?.[row]?.[column] == null) {
      data![row][column] = {};
    }
    const cell = data![row][column]!;
    if (value.f != null && value.v == null) {
      curv.f = value.f;
      if (value.ct != null) {
        curv.ct = value.ct;
      }
      updateCell(ctx, row, column, cellInput, curv); // update formula value
    } else {
      if (value.ct != null) {
        curv.ct = value.ct;
      }
      if (value.f != null) {
        curv.f = value.f;
      }
      if (value.v != null) {
        curv.v = value.v;
      } else {
        curv.v = cell.v;
      }
      if (value.m != null) {
        curv.m = value.m;
      }
      delFunctionGroup(ctx, row, column, sheet.id);
      setCellValueInternal(ctx, row, column, data, curv); // update text value
    }
    _.forEach(value, (v, attr) => {
      if (attr in formatList) {
        setAttribute(cell, attr, v);
      } else {
        // @ts-ignore
        cell[attr] = v;
      }
    });
    data![row][column] = cell;
  } else {
    if (
      value.toString().substr(0, 1) === "=" ||
      value.toString().substr(0, 5) === "<span"
    ) {
      updateCell(ctx, row, column, cellInput, value); // update formula value or convert inline string html to object
    } else {
      const cell = data?.[row]?.[column];
      if (cell && typeof cell === "object") delete cell.f;
      delFunctionGroup(ctx, row, column, sheet.id);
      setCellValueInternal(ctx, row, column, data, value);
    }
  }
}

export function clearCell(
  ctx: Context,
  row: number,
  column: number,
  options: CommonOptions = {}
) {
  if (!_.isNumber(row) || !_.isNumber(column)) {
    throw new Error("row or column cannot be null or undefined");
  }

  const sheet = getSheet(ctx, options);

  const cell = sheet.data?.[row]?.[column];

  if (cell && _.isPlainObject(cell)) {
    delete cell.m;
    delete cell.v;
    delete cell.img;
    delete cell.qp;
    dropRichText(cell);

    if (cell.f != null) {
      delete cell.f;
      delFunctionGroup(ctx, row, column, sheet.id);
    }
  }
}

export function setCellFormat(
  ctx: Context,
  row: number,
  column: number,
  attr: keyof Cell,
  value: any,
  options: CommonOptions = {}
) {
  if (!_.isNumber(row) || !_.isNumber(column)) {
    throw new Error("row or column cannot be null or undefined");
  }

  if (!attr) {
    throw new Error("attr cannot be null or undefined");
  }

  const sheet = getSheet(ctx, options);

  const targetSheetData = sheet.data!;
  if (targetSheetData?.[row] == null) throw INVALID_PARAMS;
  // if (targetSheetData.length === 0) {
  //   targetSheetData = sheetmanage.buildGridData(sheet);
  // }

  const cellData = targetSheetData?.[row]?.[column] || {};
  const cfg = sheet.config || {};

  if (attr === "ct" && (!value || value.fa == null || value.t == null)) {
    throw new Error(
      "'fa' and 't' should be present in value when attr is 'ct'"
    );
  }

  // @ts-ignore
  if (attr === "bd") {
    if (cfg.borderInfo == null) {
      cfg.borderInfo = [];
    }

    const borderInfo = {
      rangeType: "range",
      borderType: "border-all",
      color: "#000",
      style: "1",
      range: [
        {
          column: [column, column],
          row: [row, row],
        },
      ],
      ...value,
    };

    cfg.borderInfo.push(borderInfo);
  } else {
    setAttribute(cellData, attr, value);
  }

  targetSheetData[row][column] = cellData;

  sheet.config = cfg;
  if (sheet.id === ctx.currentSheetId) ctx.config = cfg;
}

export function autoFillCell(
  ctx: Context,
  copyRange: SingleRange,
  applyRange: SingleRange,
  direction: "up" | "down" | "left" | "right"
) {
  dropCellCache.copyRange = copyRange;
  dropCellCache.applyRange = applyRange;
  dropCellCache.direction = direction;
  const typeItemHide = getTypeItemHide(ctx);
  if (
    !typeItemHide[0] &&
    !typeItemHide[1] &&
    !typeItemHide[2] &&
    !typeItemHide[3] &&
    !typeItemHide[4] &&
    !typeItemHide[5] &&
    !typeItemHide[6]
  ) {
    dropCellCache.applyType = "0";
  } else {
    dropCellCache.applyType = "1";
  }
  dropCellCache.ctrlKey = false;
  updateDropCell(ctx);
}
