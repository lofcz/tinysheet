import _ from "lodash";
import { Context } from "../context";
import { CellMatrix, CellWithRowAndCol, Sheet } from "../types";
import { getSheetIndex } from "../utils";
import { SHEET_NOT_FOUND } from "./errors";
import { materializeMatrix } from "../modules/rowStore";

export type CommonOptions = { index?: number; id?: string };

export const dataToCelldata = (data: CellMatrix | undefined) => {
  const celldata: CellWithRowAndCol[] = [];
  if (data == null) {
    return celldata;
  }
  for (let r = 0; r < data.length; r += 1) {
    for (let c = 0; c < data[r].length; c += 1) {
      const v = data[r][c];
      if (v != null) {
        celldata.push({ r, c, v });
      }
    }
  }
  return celldata;
};

export const celldataToData = (
  celldata: CellWithRowAndCol[],
  rowCount?: number,
  colCount?: number
) => {
  const lastRow = _.maxBy<CellWithRowAndCol>(celldata, "r");
  const lastCol = _.maxBy(celldata, "c");
  let lastRowNum = (lastRow?.r ?? 0) + 1;
  let lastColNum = (lastCol?.c ?? 0) + 1;
  if (rowCount != null && colCount != null && rowCount > 0 && colCount > 0) {
    lastRowNum = Math.max(lastRowNum, rowCount);
    lastColNum = Math.max(lastColNum, colCount);
  }
  if (lastRowNum && lastColNum) {
    const expandedData: Sheet["data"] = _.times(lastRowNum, () =>
      _.times(lastColNum, () => null)
    );
    celldata?.forEach((d) => {
      expandedData[d.r][d.c] = d.v;
    });
    return expandedData;
  }
  return null;
};

/** A sheet not shown yet may still hold its cells as `celldata` only. */
export const isPending = (
  sheet: Sheet
): sheet is Sheet & { celldata: CellWithRowAndCol[] } =>
  _.isEmpty(sheet.data) && !!sheet.celldata?.length;

/** The context for reading the cells of `sheet`, also of a pending one. */
export function withCells(ctx: Context, sheet: Sheet): Context {
  if (!isPending(sheet)) return ctx;
  const data = celldataToData(sheet.celldata, sheet.row, sheet.column)!;
  return {
    ...ctx,
    luckysheetfile: ctx.luckysheetfile.map((file) =>
      file === sheet ? { ...file, data } : file
    ),
  };
}

export function getSheet(ctx: Context, options: CommonOptions = {}) {
  const { index = getSheetIndex(ctx, options.id || ctx.currentSheetId) } =
    options;

  if (index == null) {
    throw SHEET_NOT_FOUND;
  }

  const sheet = ctx.luckysheetfile[index];

  if (sheet == null) {
    throw SHEET_NOT_FOUND;
  }

  return sheet;
}

export function getSheetWithLatestCelldata(
  ctx: Context,
  options: CommonOptions = {}
) {
  const sheet = getSheet(ctx, options);
  let data = sheet.data;
  let celldata: CellWithRowAndCol[] | undefined;
  return {
    ...sheet,
    // Inspecting sheet metadata must not request a full cell snapshot.
    get data() {
      return materializeMatrix(data);
    },
    set data(value) {
      data = value;
    },
    get celldata() {
      return (celldata ??= isPending(sheet)
        ? sheet.celldata
        : dataToCelldata(sheet.data));
    },
    set celldata(value) {
      celldata = value;
    },
  };
}
