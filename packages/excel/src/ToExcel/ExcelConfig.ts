/**
 * Sheet-structure writers: column widths, row heights, hidden rows and
 * columns, and merges.
 */
import type * as Xlsx from "@lofcz/ts-xlsx/core";
import type { SheetExportContext } from "./buildWorkbook";
import { excelWidthToPx, pxToExcelWidth, pxToPoints } from "../common/units";
import { cellAddress } from "../common/formulaText";

const DEFAULT_COLUMN_WIDTH_PX = 73;
/** 8.43 characters and their padding, as the importer measures them. */
const EXCEL_COLUMN_WIDTH_PX = excelWidthToPx(9.140625);
/** 15 points */
const EXCEL_ROW_HEIGHT_PX = 20;

/** Excel's grid and size limits ("Excel specifications and limits"). */
const MAX_ROW = 1048576;
const MAX_COLUMN = 16384;
const MAX_COLUMN_WIDTH = 255;
const MAX_ROW_HEIGHT = 409.5;

const clamp = (value: number, max: number) => Math.min(Math.max(value, 0), max);

/** The row or column numbers (1-based) a config record has entries for. */
function eachIndex(
  record: Record<string, any> | undefined,
  max: number,
  fn: (index: number, value: any) => void
) {
  Object.entries(record ?? {}).forEach(([key, value]) => {
    const index = Number(key) + 1;
    if (Number.isInteger(index) && index >= 1 && index <= max) fn(index, value);
  });
}

export function writeColumnsAndRows(ctx: SheetExportContext) {
  const { sheet, worksheet, options } = ctx;
  const config = sheet.config || {};
  // the editor draws columns without a width at the sheet's own default
  const defaultWidth =
    options.defaultColumnWidth ??
    (Number(sheet.defaultColWidth) > 0
      ? Number(sheet.defaultColWidth)
      : DEFAULT_COLUMN_WIDTH_PX);
  // Excel's standard width is the one a file does not name
  if (defaultWidth !== EXCEL_COLUMN_WIDTH_PX)
    worksheet.properties.defaultColWidth = clamp(
      pxToExcelWidth(defaultWidth),
      MAX_COLUMN_WIDTH
    );

  // the editor draws rows without a height at the sheet's own default, too
  const defaultHeight = Number(sheet.defaultRowHeight);
  if (defaultHeight > 0 && defaultHeight !== EXCEL_ROW_HEIGHT_PX)
    worksheet.properties.defaultRowHeight = clamp(
      pxToPoints(defaultHeight),
      MAX_ROW_HEIGHT
    );

  eachIndex(config.columnlen, MAX_COLUMN, (index, value) => {
    const px = Number(value);
    if (!Number.isFinite(px)) return;
    worksheet.getColumn(index).width =
      px > 0 ? clamp(pxToExcelWidth(px), MAX_COLUMN_WIDTH) : 0;
  });
  eachIndex(config.rowlen, MAX_ROW, (index, value) => {
    const px = Number(value);
    if (!Number.isFinite(px)) return;
    worksheet.getRow(index).height = clamp(pxToPoints(px), MAX_ROW_HEIGHT);
  });
  eachIndex(config.colhidden, MAX_COLUMN, (index) => {
    worksheet.getColumn(index).hidden = true;
  });
  eachIndex(config.rowhidden, MAX_ROW, (index) => {
    const row = worksheet.getRow(index);
    row.hidden = true;
    // Keep row settings even when the row has no cells or explicit height.
    if (!row.height) {
      row.height = pxToPoints(Number(sheet.defaultRowHeight) || 19);
    }
  });
}

export function writeMerges(ctx: SheetExportContext) {
  const merges = ctx.sheet.config?.merge;
  if (!merges) return;
  Object.values<any>(merges).forEach((m) => {
    if (!m || m.rs == null || m.cs == null) return;
    if (m.rs <= 1 && m.cs <= 1) return;
    try {
      ctx.worksheet.mergeCells(
        `${cellAddress(m.r, m.c)}:${cellAddress(m.r + m.rs - 1, m.c + m.cs - 1)}`
      );
    } catch (e) {
      // Overlapping merges are invalid in Excel: keep the first one.
    }
  });
}
