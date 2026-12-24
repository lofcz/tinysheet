/**
 * TinySheet tables -> native workbook tables. Cell formulas and cached values
 * remain owned by TinySheet; the table describes their range, columns and style.
 * Filters, slicers and richer table metadata are applied by ExcelTableZip.ts.
 */
import type * as Xlsx from "@lofcz/ts-xlsx/core";
import { colorFilterColumnXml } from "../common/colorFilter";
import { cellAddress } from "../common/formulaText";
import { qualifyStructuredReferences } from "../common/structuredRefs";
import type { SheetExportContext } from "./buildWorkbook";
import {
  filterCell,
  filterColumnXml,
  filterColumnsXml,
  isWrittenAsValues,
  slicerExport,
  tableFormulaText,
  TableZipExport,
} from "./ExcelTableZip";
import type { XlsxPostProcessContext } from "./postProcessors";
import { setTagAttr, tagAttr } from "./xlsxParts";

const FEATURE = "tables";

function rowIsEmpty(
  ctx: SheetExportContext,
  r: number,
  c1: number,
  c2: number
) {
  const row = ctx.data[r];
  if (!row) return true;
  for (let c = c1; c <= c2; c += 1) {
    const cell: any = row[c];
    if (cell && (cell.v != null || cell.f != null || cell.ct?.s != null))
      return false;
  }
  return true;
}

/**
 * Zip post-processor: header-only tables get `insertRow="1"` (their one
 * data row is Excel's empty insert row).
 */
export async function markEmptyTables(ctx: XlsxPostProcessContext) {
  const names: string[] | undefined = ctx.post.features?.[FEATURE]?.insertRow;
  if (!names?.length) return;
  const wanted = new Set(names);
  const parts = ctx.zip.file(/^xl\/tables\/[^/]+\.xml$/);
  await Promise.all(
    parts.map(async (part) => {
      const xml = await part.async("string");
      const out = xml.replace(/<table\b[^>]*>/, (tag) =>
        wanted.has(tagAttr(tag, "name") ?? "")
          ? setTagAttr(tag, "insertRow", "1")
          : tag
      );
      if (out !== xml) ctx.writeText(part.name, out);
    })
  );
}

const TOTAL_FUNCTIONS = new Set([
  "sum",
  "average",
  "count",
  "countNums",
  "max",
  "min",
  "stdDev",
  "var",
  "custom",
]);

/** Ranges of so many cells are looked through cell by cell. */
const SMALL_RANGE = 10000;

/** The cells a worksheet has in a range (0-based), however large that is. */
function* storedCells(
  worksheet: Xlsx.Worksheet,
  [r1, r2]: [number, number],
  [c1, c2]: [number, number]
) {
  if ((r2 - r1 + 1) * (c2 - c1 + 1) <= SMALL_RANGE) {
    for (let r = r1; r <= r2; r += 1)
      for (let c = c1; c <= c2; c += 1)
        if (worksheet.hasCell(r + 1, c + 1))
          yield worksheet.getCell(cellAddress(r, c));
    return;
  }
  for (const row of worksheet.rows()) {
    if (row.number <= r1) continue;
    if (row.number > r2 + 1) return;
    for (const cell of row.cells)
      if (cell.col > c1 && cell.col <= c2 + 1) yield cell;
  }
}

/** Excel table parts for the sheet's tables. */
export function writeTables(ctx: SheetExportContext) {
  const tables: any[] = ctx.sheet?.tables;
  if (!Array.isArray(tables) || tables.length === 0) return;
  const { worksheet } = ctx;
  tables.forEach((table) => {
    const [r1, r2] = table?.range?.row ?? [];
    const [c1, c2] = table?.range?.column ?? [];
    const columns: any[] = table?.columns ?? [];
    if (!table?.name || columns.length !== c2 - c1 + 1) return;
    const headerRow = table.headerRow !== false;
    const totalsRow = !!table.totalRow;
    const dataStart = r1 + (headerRow ? 1 : 0);
    let dataEnd = r2 - (totalsRow ? 1 : 0);
    // An Excel table has at least one data row. A header-only table is
    // written the way Excel stores one: with the empty row below it as its
    // "insert row" (insertRow="1", set by the "tables" post-processor).
    let insertRow = false;
    if (dataEnd < dataStart) {
      if (!headerRow || totalsRow || !rowIsEmpty(ctx, r1 + 1, c1, c2)) return;
      insertRow = true;
      dataEnd = dataStart;
    }

    // the table writes its total row; TinySheet's own cells are the right ones
    const totals = totalsRow
      ? columns.map((_, j) => worksheet.getCell(cellAddress(r2, c1 + j)).value)
      : [];
    const fn = (col: any) => {
      const f = TOTAL_FUNCTIONS.has(col?.totalFunction)
        ? col.totalFunction
        : "none";
      return f === "custom" && !col?.totalFormula ? "none" : f;
    };
    const buttons = headerRow && table.filterButton !== false;
    const written = worksheet.addTable({
      name: table.name,
      ref: cellAddress(r1, c1),
      headerRow,
      totalsRow,
      style: {
        // "None" of the gallery is a style without a name
        ...(table.style === "None"
          ? {}
          : { name: table.style || "TableStyleMedium2" }),
        showFirstColumn: !!table.firstColumn,
        showLastColumn: !!table.lastColumn,
        showRowStripes: !!table.bandedRows,
        showColumnStripes: !!table.bandedColumns,
      },
      columns: columns.map((col, j) => ({
        name: String(col?.name || `Column${j + 1}`),
        totalsRowFunction: fn(col),
        totalsRowLabel: col?.totalLabel || undefined,
      })) as any,
      rowCount: dataEnd - dataStart + 1,
      autoFilter: buttons,
    });
    // Excel repairs a table whose header cells differ from its columns
    if (headerRow)
      written.columns.forEach((col, j) => {
        worksheet.getCell(cellAddress(r1, c1 + j)).value = col.name;
      });

    if (insertRow) {
      const features = (ctx.post.features ||= {});
      const tablesInfo = (features[FEATURE] ||= { insertRow: [] });
      tablesInfo.insertRow.push(String(table.name));
    }

    totals.forEach((value, j) => {
      worksheet.getCell(cellAddress(r2, c1 + j)).value = value;
    });
    // with the structured references Excel expects
    const body: [number, number] = [dataStart, r2];
    for (const cell of storedCells(worksheet, body, [c1, c2])) {
      const value: any = cell.value;
      if (typeof value?.formula === "string") {
        cell.value = {
          ...value,
          formula: qualifyStructuredReferences(value.formula, table.name),
        };
      }
    }

    // filter state, calculated columns, custom totals and slicers
    const extras: TableZipExport = {
      worksheetId: worksheet.id,
      name: table.name,
      filterRef: buttons
        ? `${cellAddress(r1, c1)}:${cellAddress(dataEnd, c2)}`
        : null,
      filterColumns: [],
      calculated: {},
      totals: {},
      slicers: [],
    };
    const filterColumns = new Map<number, string>();
    const hiddenButtons: number[] = [];
    const rows: any[][] = [];
    const rowNumbers: number[] = [];
    if (table.filters) {
      const end = Math.min(dataEnd, ctx.data.length - 1);
      for (let r = dataStart; r <= end; r += 1)
        if (ctx.data[r]) {
          rows.push(ctx.data[r]);
          rowNumbers.push(r);
        }
    }
    columns.forEach((col, j) => {
      const filter = table.filters?.[j];
      if (buttons && filter?.condition) {
        const cells = rows.map((row) => filterCell(row[c1 + j]));
        // rows without a cell are blank
        if (rows.length <= dataEnd - dataStart) cells.push(filterCell(null));
        let { condition } = filter;
        const rowhidden = filter.rowhidden ?? {};
        const shown = () => {
          const left = rows
            .filter((_, i) => !(rowNumbers[i] in rowhidden))
            .map((row) => row[c1 + j]);
          const blank = dataEnd - dataStart + 1 - rows.length;
          const hiddenBlank = Object.keys(rowhidden).filter(
            (r) => !ctx.data[Number(r)]
          ).length;
          return blank > hiddenBlank ? [...left, null] : left;
        };
        const colored = colorFilterColumnXml(ctx, j, condition, shown);
        if (isWrittenAsValues(condition) && !condition.hidden) {
          const hidden = rowNumbers.flatMap((r, i) =>
            r in rowhidden ? [cells[i].text] : []
          );
          condition = { type: "values", hidden };
        }
        const xml = colored ?? filterColumnXml(j, condition, cells);
        if (xml) filterColumns.set(j, xml);
      }
      if (buttons && col?.hiddenButton) hiddenButtons.push(j);
      if (typeof col?.calculatedFormula === "string") {
        extras.calculated[j] = tableFormulaText(
          col.calculatedFormula,
          table.name
        );
      }
      if (fn(col) === "custom") {
        extras.totals[j] = tableFormulaText(col.totalFormula, table.name);
      }
    });
    extras.filterColumns = filterColumnsXml(filterColumns, hiddenButtons);
    (table.slicers ?? []).forEach((slicer: any) => {
      const s = slicerExport(ctx.sheet, table, slicer);
      if (s) extras.slicers.push(s);
    });
    const features = (ctx.post.features ||= {});
    features.tableExtras = [...(features.tableExtras ?? []), extras];
  });
}
