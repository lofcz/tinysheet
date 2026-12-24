import {
  readXlsxSource,
  indexSharedStrings,
  indexWorksheetSource,
  worksheetSourceRow,
  worksheetSourceCell,
  type WorksheetSource,
} from "@lofcz/ts-xlsx/xlsx";
import {
  createSourceMatrix,
  peekCell,
  type Sheet,
} from "@lofcz/tinysheet-core";
import { FortuneFile } from "../ToFortuneSheet/FortuneFile";
import { resolvePackageParts } from "../ToFortuneSheet/HandleZip";
import { decodeCellRef } from "../ToFortuneSheet/FortuneCell";
import {
  isXmlTrue,
  normalizePart,
  parseAttributes,
  scanElements,
  xmlElement,
  xmlTag,
  type ScannedElement,
} from "../ToFortuneSheet/xmlScan";
import { encodeWorkbookBytes } from "../preservation";
import { isForeignPart } from "./repairPackage";
import type { IuploadfileList } from "../common/ICommon";
import type { ExcelImportResult } from "./types";
import { restoreSheetFilter } from "../common/sheetFilter";
import { restoreValidationLists } from "../common/validationLists";
import { importedTableFormatter } from "../common/tableLook";
import { ignoredErrorLookup } from "../common/ignoredErrors";
import { checkboxXfIndexes, FEATURE_BAG_PATH } from "../ToExcel/ExcelCheckbox";
import { formulaShifter } from "../common/formulaText";
import { unqualifyStructuredReferences } from "../common/structuredRefs";
import { sourceRangeLookup } from "./sourceRanges";
import { tableFiltersFromXlsx } from "../ToFortuneSheet/tableExtras";
import {
  cloneSharingTexts,
  packTexts,
  unpackTexts,
} from "../common/sharedTexts";
import { checkFormulaTexts, checkPartSizes } from "./sizeLimits";
import { sourceTextReader } from "./sourceText";

/** Transferable source and metadata; contains no decoded ordinary cells. */
export type ExcelSource = {
  files: IuploadfileList;
  worksheets: (WorksheetSource & { name: string; path: string })[];
  sheets: Sheet[];
  fileName: string;
  stringOffsets: Uint32Array;
  /** Long texts of `sheets` while they cross a worker boundary. */
  texts?: string[];
};

export function prepareSourceImport(
  bytes: Uint8Array,
  fileName: string
): ExcelImportResult {
  const opened = readXlsxSource(bytes);
  if (Object.entries(opened.files).some(([p, part]) => isForeignPart(p, part)))
    throw new Error("The package has parts that are not in UTF-8");
  const files: IuploadfileList = {};
  const worksheets = opened.worksheets.map((sheet) => {
    const normalized = normalizePart(sheet.xml);
    return normalized === sheet.xml
      ? sheet
      : {
          ...indexWorksheetSource(normalized),
          name: sheet.name,
          path: sheet.path,
        };
  });
  const byPath = new Map(worksheets.map((sheet) => [sheet.path, sheet]));
  const decoder = new TextDecoder();
  for (const [path, content] of Object.entries(opened.files)) {
    const sheet = byPath.get(path);
    if (sheet) files[path] = withHiddenRows(sheet);
    else if (/\.(png|jpe?g|gif|bmp|tif|webp)$/i.test(path)) {
      files[path] =
        `data:image/${path.split(".").pop().toLowerCase()};base64,${encodeWorkbookBytes(content)}`;
    } else if (/\.svg$/i.test(path))
      files[path] = `data:image/svg+xml;base64,${encodeWorkbookBytes(content)}`;
    else if (/\.[ew]mf$/i.test(path))
      files[path] = content.slice().buffer as any;
    else files[path] = normalizePart(decoder.decode(content));
  }
  resolvePackageParts(files);
  checkPartSizes(files);
  const stringOffsets = indexSharedStrings(files["xl/sharedStrings.xml"] ?? "");
  const parser = new FortuneFile(files, fileName, true, stringOffsets);
  parser.Parse();
  const sheets = restoreValidationLists(
    cloneSharingTexts(parser.serialize().sheets) as unknown as Sheet[],
    (sheet, row) => {
      const backing = worksheets.find((item) => item.name === sheet.name);
      const xml = backing && worksheetSourceCell(backing, row + 1, 1);
      let value: any = null;
      if (xml)
        scanElements(xml, "c", (cell) => {
          value = parser.readSourceCell(cell, row, 0);
        });
      return (
        value?.ct?.s?.map((run: any) => run.v ?? "").join("") ??
        value?.v ??
        null
      );
    }
  );
  checkFormulaTexts(sheets);
  const source: ExcelSource = {
    files,
    worksheets,
    sheets,
    fileName,
    stringOffsets,
  };
  return {
    sheets,
    sizing: sheets.map((sheet) => ({
      id: String(sheet.id),
      columnlen: sheet.config?.columnlen,
      rowlen: sheet.config?.rowlen,
    })),
    source,
  };
}

/** The grid the editor shows of a sheet at least. */
const GRID_ROWS = 84;
const GRID_COLUMNS = 60;

/**
 * Rows a file leaves out are hidden when its sheet says so (ECMA-376 Part 1,
 * 18.3.1.81, zeroHeight): they are listed for the rows of the grid.
 */
function withHiddenRows({ metadataXml, rows, rowCount }: WorksheetSource) {
  if (!isXmlTrue(xmlTag(metadataXml, "sheetFormatPr")?.zeroHeight))
    return metadataXml;
  const listed = new Set<number>();
  for (let i = 0; i < rows.length; i += 3) listed.add(rows[i]);
  let hidden = "";
  for (let r = 1; r <= Math.max(rowCount, GRID_ROWS); r += 1)
    if (!listed.has(r)) hidden += `<row r="${r}" hidden="1"/>`;
  return metadataXml.replace(
    /<sheetData\s*(?:\/>|>)/,
    (tag) => `<sheetData>${hidden}${tag.endsWith("/>") ? "</sheetData>" : ""}`
  );
}

/**
 * How many blank cells take the format of their row or column: TinySheet
 * keeps formats by the cell.
 */
const MAX_FORMATTED_BLANKS = 1000000;

/** The objects a list of all cells may have; more end the memory of a page. */
const MAX_LISTED_OBJECTS = 30_000_000;

/** The style records of the columns: `[first, last, record]`, 0-based. */
function columnStyles(metadataXml: string) {
  const styles: [number, number, string][] = [];
  scanElements(xmlElement(metadataXml, "cols")?.inner ?? "", "col", (col) => {
    const { min, max, style } = col.attrs;
    if (Number(style) > 0 && Number(min) >= 1)
      styles.push([Number(min) - 1, Number(max) - 1, style]);
  });
  return styles;
}

/** Attach copy-on-write matrices after a worker transfer, or for a direct import. */
export function bindSourceImport(result: ExcelImportResult): ExcelImportResult {
  if (!result.source) return result;
  const { texts, ...received } = result.source;
  const source: ExcelSource = texts
    ? { ...received, sheets: unpackTexts(received.sheets, texts) }
    : result.source;
  const parser = new FortuneFile(
    source.files,
    source.fileName,
    true,
    source.stringOffsets
  );
  const checkboxStyles = checkboxXfIndexes(
    source.files["xl/styles.xml"],
    source.files[FEATURE_BAG_PATH]
  );
  const styled = (s: string): any =>
    parser.readSourceCell({ attrs: { s }, inner: null } as any, 0, 0);
  const normal = styled("0");
  /** Cells with a format only, by style record. */
  const blanks = new Map<string, any>();
  const blankCell = (s: string) => {
    let cell = blanks.get(s);
    if (!cell) {
      cell = styled(s);
      if (checkboxStyles.has(Number(s))) cell.cb = 1;
      blanks.set(s, cell);
    }
    return cell;
  };
  const sheets = source.sheets.map((parsed) => {
    const { sharedFormulas = [], ...metadata } = parsed as Sheet & {
      sharedFormulas?: string[];
    };
    const backing = source.worksheets.find(
      (item) => item.name === metadata.name
    );
    if (!backing) return metadata;
    const tableFormats = (metadata.tables ?? []).map((table) => ({
      table,
      format: importedTableFormatter(table, normal?.fc),
    }));
    const spillAt = sourceRangeLookup(
      (metadata.celldata ?? []).flatMap(({ r, c, v }) => {
        const spill = (v as any)?.spill;
        return spill ? [{ r, c, ...spill }] : [];
      })
    );
    const mergeAt = sourceRangeLookup(
      Object.values(metadata.config?.merge ?? {})
    );
    const shifters = new Map<number, ReturnType<typeof formulaShifter>>();
    const sharedFormulaAt = (
      [index, dr, dc]: [number, number, number],
      r: number,
      c: number
    ) => {
      let shifted = shifters.get(index);
      if (!shifted) {
        shifted = formulaShifter(sharedFormulas[index]);
        shifters.set(index, shifted);
      }
      const formula = shifted(dr, dc);
      if (!formula.includes("[")) return formula;
      const table = (metadata.tables ?? []).find(
        ({ range }) =>
          r >= range.row[0] &&
          r <= range.row[1] &&
          c >= range.column[0] &&
          c <= range.column[1]
      );
      return table
        ? unqualifyStructuredReferences(formula, table.name)
        : formula;
    };
    const hyperlinks = Object.keys(metadata.hyperlink ?? {}).length
      ? metadata.hyperlink
      : undefined;
    const overrides = new Map<number, Map<number, any>>();
    for (const { r, c, v } of metadata.celldata ?? []) {
      let row = overrides.get(r);
      if (!row) {
        row = new Map();
        overrides.set(r, row);
      }
      row.set(c, v);
    }
    // A bounded raw-row cache makes reading a viewport cheap without retaining
    // every cell's XML when filtering a whole column.
    const rows = new Map<number, Map<number, ScannedElement>>();
    const readRow = (r: number) => {
      let cells = rows.get(r);
      if (!cells) {
        cells = new Map();
        const rowXml = worksheetSourceRow(backing, r + 1);
        let column = -1;
        if (rowXml)
          scanElements(rowXml, "c", (cell) => {
            column = decodeCellRef(cell.attrs.r)?.c ?? column + 1;
            cells.set(column, cell);
          });
        if (rows.size >= 64) rows.delete(rows.keys().next().value);
        rows.set(r, cells);
      }
      return cells;
    };
    const columns = columnStyles(backing.metadataXml);
    const ignoredErrors = ignoredErrorLookup(backing.metadataXml);
    const rowStyles = new Map<number, string | undefined>();
    /** The style record of a cell the file does not have, by row and column. */
    const blankStyle = (r: number, c: number) => {
      if (r >= formattedRows) return undefined;
      if (!rowStyles.has(r)) {
        const xml = worksheetSourceRow(backing, r + 1);
        const attrs = xml
          ? parseAttributes(xml.slice(0, xml.indexOf(">")))
          : {};
        rowStyles.set(
          r,
          isXmlTrue(attrs.customFormat) && Number(attrs.s) >= 0
            ? attrs.s
            : undefined
        );
      }
      const s =
        rowStyles.get(r) ??
        columns.find(([first, last]) => c >= first && c <= last)?.[2];
      return Number(s) > 0 ? s : undefined;
    };
    const read = (r: number, c: number) => {
      let raw = rows.get(r)?.get(c);
      if (!raw) {
        const xml = worksheetSourceCell(backing, r + 1, c + 1);
        if (xml)
          scanElements(xml, "c", (cell) => {
            raw = cell;
          });
      }
      let cell: any = raw ? parser.readSourceCell(raw, r, c) : null;
      if (cell && raw && checkboxStyles.has(Number(raw.attrs.s))) cell.cb = 1;
      if (!raw) {
        const s = blankStyle(r, c);
        if (s) cell = { ...blankCell(s) };
      }
      const override = overrides.get(r)?.get(c);
      if (override) {
        const { sharedFormula, ...own } = override;
        cell = { ...cell, ...own };
        if (sharedFormula) cell.f = sharedFormulaAt(sharedFormula, r, c);
      }
      const merge = mergeAt(r, c);
      if (merge) {
        if (merge.r !== r || merge.c !== c)
          return {
            mc: { r: merge.r, c: merge.c },
            // the edges of a merged area are borders of its outer cells
            ...(cell?.sourceBorder ? { sourceBorder: cell.sourceBorder } : {}),
          };
        cell = { ...cell, mc: { ...merge } };
      }
      const spill = spillAt(r, c);
      if (spill && (spill.r !== r || spill.c !== c) && cell) {
        cell = { ...cell, spillFrom: { dr: r - spill.r, dc: c - spill.c } };
        delete cell.f;
      }
      if (hyperlinks?.[`${r}_${c}`] && cell)
        cell = { ...cell, hl: { r, c, id: metadata.id } };
      for (const { table, format } of tableFormats) {
        if (
          r >= table.range.row[0] &&
          r <= table.range.row[1] &&
          c >= table.range.column[0] &&
          c <= table.range.column[1]
        ) {
          cell = format(r, c, cell ?? {});
        }
      }
      const ignored = raw && ignoredErrors?.(r, c);
      if (ignored) cell = { ...cell, ie: ignored };
      return cell;
    };
    let rowCount = Math.max(backing.rowCount, metadata.row ?? 0, 1);
    let columnCount = Math.max(backing.columnCount, metadata.column ?? 0, 1);
    for (const cell of metadata.celldata ?? []) {
      rowCount = Math.max(rowCount, cell.r + 1);
      columnCount = Math.max(columnCount, cell.c + 1);
    }
    for (const table of metadata.tables ?? []) {
      rowCount = Math.max(rowCount, table.range.row[1] + 1);
      columnCount = Math.max(columnCount, table.range.column[1] + 1);
    }
    if (columns.length) {
      // formatted columns go on below the last cell of the file
      rowCount = Math.max(rowCount, GRID_ROWS);
      for (const [first, last] of columns)
        if (first < GRID_COLUMNS)
          columnCount = Math.max(columnCount, Math.min(last + 1, GRID_COLUMNS));
    }
    const formattedRows = Math.floor(MAX_FORMATTED_BLANKS / columnCount);
    /** The cells that show something, row by row. */
    const listCells = (fn: (r: number, c: number) => void) => {
      // blank cells are listed for a look of their own, not for their font
      let left = MAX_FORMATTED_BLANKS;
      const showsBlank = (r: number, c: number) => {
        const s = blankStyle(r, c);
        const cell = s && blankCell(s);
        return !!cell && (cell.bg != null || cell.sourceBorder != null);
      };
      const usedRows = new Set(overrides.keys());
      if (columns.some(([first]) => showsBlank(rowCount - 1, first)))
        for (let r = 0; r < rowCount; r += 1) usedRows.add(r);
      for (let i = 0; i < backing.rows.length; i += 3)
        usedRows.add(backing.rows[i] - 1);
      for (const table of metadata.tables ?? []) {
        const width = table.range.column[1] - table.range.column[0] + 1;
        const last = table.range.row[0] + Math.floor(left / width);
        for (
          let r = table.range.row[0];
          r <= Math.min(table.range.row[1], last);
          r += 1
        )
          usedRows.add(r);
      }
      for (const r of [...usedRows].sort((a, b) => a - b)) {
        const usedColumns = new Set([
          ...readRow(r).keys(),
          ...(overrides.get(r)?.keys() ?? []),
        ]);
        for (const table of metadata.tables ?? []) {
          if (r < table.range.row[0] || r > table.range.row[1]) continue;
          for (
            let c = table.range.column[0];
            c <= table.range.column[1] && left > 0;
            c += 1
          ) {
            if (!usedColumns.has(c)) left -= 1;
            usedColumns.add(c);
          }
        }
        for (let c = 0; c < columnCount && left > 0; c += 1) {
          if (usedColumns.has(c) || !showsBlank(r, c)) continue;
          usedColumns.add(c);
          left -= 1;
        }
        for (const c of [...usedColumns].sort((a, b) => a - b)) {
          fn(r, c);
        }
      }
    };
    const textAt = sourceTextReader(backing, read);
    const sheet: Sheet = {
      ...metadata,
      row: rowCount,
      column: columnCount,
      config: { ...metadata.config, sourceBorders: true },
      data: createSourceMatrix(rowCount, columnCount, read, {
        cells: listCells,
        text: (r, c) =>
          overrides.get(r)?.has(c) || mergeAt(r, c) ? undefined : textAt(r, c),
        commentRows: [
          ...new Set(
            (metadata.celldata ?? [])
              .filter((cell) => cell.v?.ps?.isShow)
              .map((cell) => cell.r)
          ),
        ],
      }),
    };
    /** Every cell the file or a reader has, by row; there is no other. */
    const usedCells = (fn: (r: number, c: number) => void) => {
      const { rows: lines, cells, rowCellStarts } = backing;
      for (let i = 0; i * 3 < lines.length; i += 1) {
        for (let k = rowCellStarts[i]; k < rowCellStarts[i + 1]; k += 1)
          fn(lines[i * 3] - 1, cells[k * 3] - 1);
      }
      overrides.forEach((row, r) => row.forEach((_cell, c) => fn(r, c)));
    };
    if (metadata.tables)
      sheet.tables = metadata.tables.map((table) => {
        const raw = (table as any)._sourceFilters;
        if (!raw) return table;
        const next = {
          ...table,
          filters: tableFiltersFromXlsx(sheet, table, raw, usedCells),
        };
        delete (next as any)._sourceFilters;
        return next;
      });
    restoreSheetFilter(sheet, usedCells);
    // Sparse output remains available to callers explicitly requesting it.
    // Non-enumerability prevents object spread/Workbook initialization from
    // accidentally materializing it.
    delete sheet.celldata;
    Object.defineProperty(sheet, "celldata", {
      configurable: true,
      get() {
        const cells = [];
        const budget = { left: MAX_LISTED_OBJECTS };
        const borders: any[] = [];
        listCells((r, c) => {
          const v = peekCell(sheet.data, r, c);
          if (v == null) return;
          const owned = cloneSharingTexts(v, budget);
          if (owned.sourceBorder) {
            borders.push({
              rangeType: "cell",
              value: { ...owned.sourceBorder, row_index: r, col_index: c },
            });
            delete owned.sourceBorder;
          }
          cells.push({ r, c, v: owned });
        });
        // Requesting the legacy sparse representation explicitly hands ownership
        // to the caller. Subsequent reads reuse it; edits to it remain observable
        // by consumers that expand/export celldata.
        delete sheet.data;
        sheet.config = {
          ...sheet.config,
          borderInfo: borders.concat(sheet.config?.borderInfo ?? []),
        };
        delete sheet.config.sourceBorders;
        Object.defineProperty(sheet, "celldata", {
          value: cells,
          enumerable: true,
          writable: true,
          configurable: true,
        });
        return cells;
      },
    });
    return sheet;
  });
  return { ...result, source, sheets };
}

/** Strip live matrix views at the worker boundary; only their backing source crosses it. */
export function sourceTransferResult(
  result: ExcelImportResult
): ExcelImportResult {
  if (!result.source) return result;
  const detached =
    result.sheets !== result.source.sheets &&
    result.sheets.some(
      (sheet) =>
        result.source.worksheets.some((item) => item.name === sheet.name) &&
        Object.getOwnPropertyDescriptor(sheet, "celldata")?.enumerable
    );
  if (detached) {
    const sheets = result.sheets.map((sheet) => {
      const celldata = sheet.celldata;
      const { data, ...plain } = sheet;
      return { ...plain, celldata };
    });
    const { source, ...plain } = result;
    return { ...plain, sheets };
  }
  const { value: sheets, texts } = packTexts(result.source.sheets);
  return { ...result, sheets, source: { ...result.source, sheets, texts } };
}
