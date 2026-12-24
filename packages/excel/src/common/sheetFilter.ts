/**
 * The AutoFilter of a sheet (outside tables): `sheet.filter_select` is its
 * range with the header row, `sheet.filter` the state per column offset.
 * xlsx keeps it as `<autoFilter>` of the worksheet, with the hidden name
 * _xlnm._FilterDatabase (written by ts-xlsx).
 */
import type { CellMatrix, Sheet } from "@lofcz/tinysheet-core";
import type { SheetExportContext } from "../ToExcel/buildWorkbook";
import {
  filterCell,
  filterColumnXml,
  filterColumnsXml,
  isWrittenAsValues,
} from "../ToExcel/ExcelTableZip";
import { insertWorksheetElement, setTagAttr } from "../ToExcel/xlsxParts";
import {
  filterColors,
  type SheetImportContext,
} from "../ToFortuneSheet/importFeatures";
import {
  parseFilterColumn,
  parseHiddenButtons,
  tableFiltersFromXlsx,
  type RawTableFilter,
} from "../ToFortuneSheet/tableExtras";
import {
  elementSpans,
  xmlElement,
  xmlElements,
} from "../ToFortuneSheet/xmlScan";
import { colorFilterColumnXml, withFilterFormats } from "./colorFilter";
import { cellAddress } from "./formulaText";
import { getcellrange } from "./method";

const MAX_ROW = 1048576;
const MAX_COLUMN = 16384;

export function writeSheetFilter(ctx: SheetExportContext) {
  const { sheet, worksheet, data } = ctx;
  const range = sheet.filter_select;
  if (!range?.row || !range?.column) return;
  const r1 = Math.max(0, Number(range.row[0]));
  const r2 = Math.min(Number(range.row[1]), MAX_ROW - 1);
  const c1 = Math.max(0, Number(range.column[0]));
  const c2 = Math.min(Number(range.column[1]), MAX_COLUMN - 1);
  if (![r1, r2, c1, c2].every(Number.isInteger)) return;
  if (!(r1 <= r2 && c1 <= c2)) return;
  // Excel refuses an AutoFilter that shares cells with a table
  const inTable = (sheet.tables ?? []).some(
    ({ range: t }: any) =>
      t.row[0] <= r2 && t.row[1] >= r1 && t.column[0] <= c2 && t.column[1] >= c1
  );
  if (inTable) return;
  const ref = `${cellAddress(r1, c1)}:${cellAddress(r2, c2)}`;
  worksheet.autoFilter = ref;

  const last = Math.min(r2, data.length - 1);
  const columns = new Map<number, string>();
  Object.entries<any>(sheet.filter ?? {})
    .sort(([a], [b]) => Number(a) - Number(b))
    .forEach(([key, state]) => {
      const offset = Number(key);
      if (!state || state.optionstate === false) return;
      if (!Number.isInteger(offset) || offset < 0 || c1 + offset > c2) return;
      const rowhidden = state.rowhidden ?? {};
      let condition = state.caljs;
      const cells = [];
      const shown: any[] = [];
      const hidden: string[] = [];
      for (let r = r1 + 1; r <= last; r += 1) {
        const source = data[r]?.[c1 + offset];
        const cell = filterCell(source);
        cells.push(cell);
        if (rowhidden[r] != null) hidden.push(cell.text);
        else shown.push(source);
      }
      // rows below the data are blank
      if (last < r2) {
        cells.push(filterCell(null));
        if (rowhidden[r2] != null) hidden.push("");
        else shown.push(null);
      }
      const colored = colorFilterColumnXml(ctx, offset, condition, () => shown);
      if (colored) {
        columns.set(offset, colored);
        return;
      }
      if (isWrittenAsValues(condition)) condition = { type: "values", hidden };
      const xml = filterColumnXml(offset, condition, cells);
      if (xml) columns.set(offset, xml);
    });
  const elements = filterColumnsXml(
    columns,
    [...new Set<number>(range.hiddenButtons ?? [])].filter(
      (offset) => Number.isInteger(offset) && offset >= 0 && c1 + offset <= c2
    )
  );
  if (elements.length === 0) return;
  const fixups = (ctx.post.sheetXmlFixups ||= {});
  (fixups[worksheet.id] ||= []).push((xml) => {
    const out = insertWorksheetElement(
      xml,
      "autoFilter",
      withFilterFormats(
        ctx.post,
        `<autoFilter ref="${ref}">${elements.join("")}</autoFilter>`
      )
    );
    if (columns.size === 0) return out;
    const sheetPr = /<sheetPr\b[^>]*>/.exec(out)?.[0];
    return sheetPr
      ? out.replace(sheetPr, () => setTagAttr(sheetPr, "filterMode", "1"))
      : insertWorksheetElement(out, "sheetPr", '<sheetPr filterMode="1"/>');
  });
}

type SourceFilter = { ref: string; columns: RawTableFilter[] };

/** Sheet reader: the range; the state needs the cells (restoreSheetFilter). */
export function readSheetFilter(ctx: SheetImportContext) {
  const xml = ctx.files[ctx.sheetFile] ?? "";
  const [span] = elementSpans(xml, "autoFilter", { first: true });
  if (!span) return;
  // the filters of custom views come after the sheet's own
  const [custom] = elementSpans(xml, "customSheetViews", { first: true });
  if (custom && custom.start < span.start) return;
  const { attrs, inner } = xmlElement(xml, "autoFilter")!;
  const range = getcellrange((attrs.ref ?? "").replace(/\$/g, ""));
  if (
    !range ||
    !(range.row[0] >= 0 && range.row[1] < MAX_ROW) ||
    !(range.column[0] >= 0 && range.column[1] < MAX_COLUMN)
  )
    return;
  const sheet = ctx.sheet as any;
  sheet.filter_select = {
    row: [range.row[0], range.row[1]],
    column: [range.column[0], range.column[1]],
  };
  const filterColumns = xmlElements(inner, "filterColumn");
  const width = range.column[1] - range.column[0];
  const hiddenButtons = parseHiddenButtons(filterColumns).filter(
    (offset) => offset <= width
  );
  if (hiddenButtons.length) sheet.filter_select.hiddenButtons = hiddenButtons;
  const colorOf = filterColors(ctx);
  const columns = filterColumns
    .map((column) => parseFilterColumn(column, colorOf))
    .filter((f): f is RawTableFilter => f != null);
  if (columns.length) sheet._sourceFilter = { ref: attrs.ref, columns };
}

/** `sheet.filter` from what readSheetFilter left, once cells can be read. */
export function restoreSheetFilter(
  sheet: Sheet & { data?: CellMatrix; _sourceFilter?: SourceFilter },
  usedCells: (fn: (r: number, c: number) => void) => void
) {
  const source = sheet._sourceFilter;
  delete sheet._sourceFilter;
  const range = sheet.filter_select;
  if (!source || !range) return;
  const [str, edr] = range.row;
  const [stc, edc] = range.column;
  const filters = tableFiltersFromXlsx(
    sheet,
    { range, columns: Array(edc - stc + 1).fill(null) },
    source.columns,
    usedCells
  );
  if (!filters) return;
  sheet.filter = Object.fromEntries(
    Object.entries<any>(filters).map(([key, { condition, rowhidden }]) => [
      key,
      {
        caljs: condition,
        rowhidden,
        optionstate: true,
        str,
        edr,
        cindex: stc + Number(key),
        stc,
        edc,
      },
    ])
  );
}
