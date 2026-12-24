import { setTagAttr } from "./xlsxParts";
/**
 * Sheet-structure writers: column widths, row heights, hidden rows and
 * columns, merges and sheet views (freeze panes, gridlines, zoom).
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
    worksheet.getColumn(index).width = clamp(
      pxToExcelWidth(px),
      MAX_COLUMN_WIDTH
    );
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

/** Number of frozen rows and columns of a TinySheet `frozen` setting. */
export function frozenSplit(frozen: any): { xSplit: number; ySplit: number } {
  if (!frozen?.type) return { xSplit: 0, ySplit: 0 };
  const rowFocus = Number(frozen.range?.row_focus ?? 0);
  const colFocus = Number(frozen.range?.column_focus ?? 0);
  switch (frozen.type) {
    case "row":
      return { xSplit: 0, ySplit: 1 };
    case "column":
      return { xSplit: 1, ySplit: 0 };
    case "both":
      return frozen.range
        ? { xSplit: colFocus + 1, ySplit: rowFocus + 1 }
        : { xSplit: 1, ySplit: 1 };
    case "rangeRow":
      return { xSplit: 0, ySplit: rowFocus + 1 };
    case "rangeColumn":
      return { xSplit: colFocus + 1, ySplit: 0 };
    case "rangeBoth":
      return { xSplit: colFocus + 1, ySplit: rowFocus + 1 };
    default:
      return { xSplit: 0, ySplit: 0 };
  }
}

export function writeSheetViews(ctx: SheetExportContext) {
  const { sheet, worksheet } = ctx;
  const view: Partial<Xlsx.SheetView> & Record<string, any> = {};
  const split = frozenSplit(sheet.frozen);
  const xSplit = clamp(Math.trunc(split.xSplit), MAX_COLUMN - 1);
  const ySplit = clamp(Math.trunc(split.ySplit), MAX_ROW - 1);
  if (xSplit > 0 || ySplit > 0) {
    Object.assign(view, {
      state: "frozen",
      xSplit,
      ySplit,
      topLeftCell: cellAddress(ySplit, xSplit),
    });
  } else {
    view.state = "normal";
  }
  const grid = sheet.showGridLines;
  if (grid === 0 || grid === "0" || grid === false) view.showGridLines = false;
  if (sheet.showRowColHeaders === false) view.showRowColHeaders = false;
  if (sheet.rightToLeft) view.rightToLeft = true;
  const zoom = Number(sheet.zoomRatio);
  if (Number.isFinite(zoom) && zoom > 0 && zoom !== 1) {
    view.zoomScale = Math.max(10, Math.min(400, Math.round(zoom * 100)));
  }
  const sel = sheet.luckysheet_select_save?.[0];
  if (sel?.row?.length && sel?.column?.length) {
    view.activeCell = cellAddress(sel.row[0], sel.column[0]);
  }
  Object.assign(worksheet.view, view);
  const extra: Record<string, string> = {};
  if (view.showRowColHeaders === false) extra.showRowColHeaders = "0";
  if (view.rightToLeft) extra.rightToLeft = "1";
  if (view.zoomScale) extra.zoomScale = String(view.zoomScale);
  const fixups = (ctx.post.sheetXmlFixups ||= {});
  (fixups[worksheet.id] ||= []).push((xml) => {
    let out = xml.replace(/<sheetView\b[^>]*>/, (tag) =>
      Object.entries(extra).reduce(
        (text, [key, value]) => setTagAttr(text, key, value),
        tag
      )
    );
    if (view.activeCell) {
      const selection = `<selection activeCell="${view.activeCell}" sqref="${view.activeCell}"/>`;
      out = /<selection\b/.test(out)
        ? out.replace(/<selection\b[^>]*\/>/g, (tag) =>
            setTagAttr(
              setTagAttr(tag, "activeCell", view.activeCell),
              "sqref",
              view.activeCell
            )
          )
        : out.replace("</sheetView>", selection + "</sheetView>");
    }
    return out;
  });
}
