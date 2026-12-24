/**
 * What-If data tables: `<f t="dataTable">` (ECMA-376 Part 1, 18.3.1.40) in the
 * first cell of the table's body <-> `sheet.dataTables`, whose range has the
 * row and the column of input values, too.
 */
import type { DataTableSpec } from "@lofcz/tinysheet-core";
import type { SheetExportContext } from "../ToExcel/buildWorkbook";
import type { SheetImportContext } from "../ToFortuneSheet/importFeatures";
import { decodeCellRef } from "../ToFortuneSheet/FortuneCell";
import { isXmlTrue, xmlTags } from "../ToFortuneSheet/xmlScan";
import { cellAddress } from "./formulaText";

export function readDataTables(ctx: SheetImportContext) {
  const xml = ctx.files[ctx.sheetFile] ?? "";
  if (!xml.includes("dataTable")) return;
  const tables: DataTableSpec[] = [];
  xmlTags(xml, "f").forEach(({ attrs }) => {
    if (attrs.t !== "dataTable") return;
    const [first, last] = (attrs.ref ?? "").split(":");
    const from = decodeCellRef(first);
    const to = decodeCellRef(last ?? first);
    if (!from || !to || !(from.r > 0 && from.c > 0)) return;
    if (to.r < from.r || to.c < from.c) return;
    const input = (ref: string, deleted: string) =>
      isXmlTrue(deleted) ? null : decodeCellRef(ref);
    const both = isXmlTrue(attrs.dt2D);
    const one = input(attrs.r1, attrs.del1);
    const two = both ? input(attrs.r2, attrs.del2) : null;
    // without its input cell a table cannot be computed: its values stay
    if (!one || (both && !two)) return;
    const byRow = both || isXmlTrue(attrs.dtr);
    tables.push({
      id: `xlsx-dt-${ctx.sheet.id}-${tables.length}`,
      range: { row: [from.r - 1, to.r], column: [from.c - 1, to.c] },
      rowInput: byRow ? one : null,
      colInput: byRow ? two : one,
    });
  });
  if (tables.length) (ctx.sheet as any).dataTables = tables;
}

export function writeDataTables(ctx: SheetExportContext) {
  const tables: DataTableSpec[] = ctx.sheet?.dataTables ?? [];
  tables.forEach(({ range, rowInput, colInput }) => {
    const [r1, r2] = [range.row[0] + 1, range.row[1]];
    const [c1, c2] = [range.column[0] + 1, range.column[1]];
    const inputs = [rowInput, colInput].flatMap((cell) =>
      cell ? [cellAddress(cell.r, cell.c)] : []
    );
    if (inputs.length === 0 || r2 < r1 || c2 < c1) return;
    const cell = ctx.worksheet.getCell(cellAddress(r1, c1));
    const result = cell.value;
    cell.value = {
      shareType: "dataTable",
      ref: `${cellAddress(r1, c1)}:${cellAddress(r2, c2)}`,
      dataTable2D: inputs.length === 2,
      dataTableRow: rowInput != null,
      r1: inputs[0],
      ...(inputs.length === 2 ? { r2: inputs[1] } : {}),
      ...(result == null || (typeof result === "object" && !("error" in result))
        ? {}
        : { result }),
    } as typeof cell.value;
  });
}
