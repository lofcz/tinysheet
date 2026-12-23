import {
  api,
  Context,
  Sheet,
  recalculateWorkbook,
  expandCellData,
} from "@lofcz/tinysheet-core";
import {
  ChartCellResolver,
  ChartCellValue,
  parseChartNumber,
  refreshSheetChartImages,
} from "../chart";
import { getcellrange } from "../common/method";
import type { ExcelImportResult } from "../parse/types";

/** "'It''s'!$A$1" -> "It's!A1"; the sheet's own name is left as it is. */
function normalizeReference(reference: string) {
  const bang = reference.lastIndexOf("!");
  const cells = reference.slice(bang + 1).replace(/\$/g, "");
  if (bang < 0) return cells;
  const sheet = reference.slice(0, bang);
  const quoted = /^'(.*)'$/s.exec(sheet);
  return `${quoted ? quoted[1].replace(/''/g, "'") : sheet}!${cells}`;
}

function cellToChartValue(cell: any): ChartCellValue {
  if (cell == null) {
    return { display: "", numeric: null };
  }

  if (typeof cell !== "object") {
    const display = String(cell);
    const numeric = parseChartNumber(display);
    return { display, numeric: isNaN(numeric) ? null : numeric };
  }

  const display =
    cell.m != null && cell.m !== ""
      ? String(cell.m)
      : cell.v != null && cell.v !== ""
        ? String(cell.v)
        : "";
  const numeric =
    cell.v != null && cell.v !== "" ? parseChartNumber(cell.v) : null;

  return {
    display,
    numeric: numeric != null && !isNaN(numeric) ? numeric : null,
  };
}

export function createContextChartCellResolver(
  ctx: Context,
  sheet: Sheet
): ChartCellResolver {
  const sheetList: Record<string, string> = {};
  for (const item of ctx.luckysheetfile) {
    if (item.name != null && item.id != null) {
      sheetList[item.name] = item.id;
    }
  }

  return (reference: string) => {
    if (reference == null || reference === "") {
      return [];
    }

    const range = getcellrange(
      normalizeReference(reference),
      sheetList,
      sheet.id
    );
    if (range == null) {
      return [];
    }

    const targetIndex = ctx.luckysheetfile.findIndex(
      (item) => item.id === range.sheetIndex
    );
    const target = targetIndex >= 0 ? ctx.luckysheetfile[targetIndex] : sheet;
    const data = target.data;
    const values: ChartCellValue[] = [];
    // a reference may name the whole grid; nothing is stored past the data
    const lastRow = Math.min(range.row[1], (data?.length ?? 0) - 1);
    const lastColumn = Math.min(range.column[1], (data?.[0]?.length ?? 0) - 1);

    for (let r = range.row[0]; r <= lastRow; r++) {
      for (let c = range.column[0]; c <= lastColumn; c++) {
        values.push(cellToChartValue(data?.[r]?.[c]));
      }
    }

    return values;
  };
}

/**
 * Apply import hydration on a live workbook draft:
 * column/row sizes → formula calculation → chart SVG refresh.
 * Intended to run inside a single Workbook setContext.
 */
export function applyExcelImportHydration(
  ctx: Context,
  result: ExcelImportResult
): void {
  ctx.workbookMetadata = {
    ...ctx.workbookMetadata,
    xlsxPreservation: result.preservation,
  };
  // Nonactive tabs are normally expanded during idle time. Formula hydration
  // must see their source cells and formula chains before evaluating readers
  // on the active tab; otherwise cross-sheet SUMIFS sees an empty range.
  for (const sheet of ctx.luckysheetfile) {
    if (!sheet.data?.length && sheet.celldata) {
      sheet.data = expandCellData(
        sheet,
        ctx.defaultrowNum,
        ctx.defaultcolumnNum,
        { mutable: true }
      );
      delete sheet.celldata;
    }
    // Saved workbooks from older importers may contain a shared formula twice.
    // Rebuild membership before the dependency graph is initialized.
    if (sheet.calcChain) {
      const seen = new Set<string>();
      sheet.calcChain = sheet.calcChain.filter(({ r, c }) => {
        const key = `${r}:${c}`;
        if (!sheet.data?.[r]?.[c]?.f || seen.has(key)) return false;
        seen.add(key);
        return true;
      });
    }
  }
  for (const size of result.sizing) {
    if (size.columnlen && Object.keys(size.columnlen).length > 0) {
      api.setColumnWidth(ctx, size.columnlen, { id: size.id });
    }
    if (size.rowlen && Object.keys(size.rowlen).length > 0) {
      api.setRowHeight(ctx, size.rowlen, { id: size.id });
    }
  }

  recalculateWorkbook(ctx);

  for (const sheet of ctx.luckysheetfile) {
    if (sheet.images == null || !Array.isArray(sheet.images)) {
      continue;
    }

    const resolver = createContextChartCellResolver(ctx, sheet);
    sheet.images = refreshSheetChartImages(
      sheet.images as any,
      resolver
    ) as any;

    if (sheet.id === ctx.currentSheetId) {
      ctx.insertedImgs = sheet.images as any;
    }
  }
}
