/**
 * xlsx -> TinySheet import hooks.
 *
 * The core of the importer (FortuneSheet / FortuneCell) reads cells, styles,
 * sizes, merges, drawings, validation and hyperlinks. Features that live in
 * their own part files (notes, and in the future defined names, conditional
 * formatting, charts, ...) are read by small functions registered here, so
 * other feature owners can add their reader without touching the cell code.
 *
 * Sheet readers run after a sheet was parsed, in array order; workbook
 * readers run once after every sheet was parsed.
 */
import { readFilterColor } from "./FortuneConditionFormat";
import { applyTableFormatting } from "@lofcz/tinysheet-core";
import { readDataTables } from "../common/dataTables";
import { readNoteBoxes, type NoteBox } from "../common/noteBoxes";
import { ReadXml, Element, IStyleCollections } from "./ReadXml";
import { IuploadfileList } from "../common/ICommon";
import { getcellrange } from "../common/method";
import {
  partFolder,
  readRelationships,
  relsPathFor,
  resolveTarget,
} from "../common/relationships";
import {
  decodeXmlEntities,
  decodeXstring,
  isXmlFalse,
  isXmlTrue,
  xmlElement,
  xmlElements,
  xmlTag,
  xmlTags,
  xmlText,
} from "./xmlScan";
import { unqualifyStructuredReferences } from "../common/structuredRefs";
import type { FortuneSheet } from "./FortuneSheet";
import { readThreadedComments, threadedCommentCells } from "./threadedComments";
import { readPageSetup, readPrintNames } from "../common/pageSetup";
import { readCellImages } from "./FortuneCellImage";
import { importCalcProperties } from "../common/calcProperties";
// eslint-disable-next-line import/no-cycle
import { readSparklines } from "./FortuneSparkline";
import { readOutline } from "../common/outline";
// eslint-disable-next-line import/no-cycle
import { readSheetFilter } from "../common/sheetFilter";
// eslint-disable-next-line import/no-cycle
import { readSheetView } from "../common/sheetViews";
import { readShapes } from "../shapes/importXlsx";
// eslint-disable-next-line import/no-cycle
import { readPivotTables } from "../common/pivotTables";
import {
  parseTablePartExtras,
  type FilterColorReader,
  readSlicerAnchors,
  readSlicerCaches,
  readSlicerPart,
  tableFiltersFromXlsx,
  TablePartExtras,
} from "./tableExtras";
import {
  readSheetProtection,
  readWorkbookProtection,
} from "./importProtection";
// eslint-disable-next-line import/no-cycle
import { readCheckboxes } from "./FortuneCheckbox";

export type WorkbookImportInfo = {
  date1904?: boolean;
  sourceBacked?: boolean;
};

export type SheetImportContext = {
  /** Parsed sheet (celldata, config, id, name, ...); readers mutate it. */
  sheet: FortuneSheet;
  /** Path of the worksheet part, e.g. "xl/worksheets/sheet1.xml". */
  sheetFile: string;
  readXml: ReadXml;
  files: IuploadfileList;
  styles: IStyleCollections;
  workbook: WorkbookImportInfo;
};

export type WorkbookImportContext = {
  sheets: FortuneSheet[];
  readXml: ReadXml;
  files: IuploadfileList;
  workbook: WorkbookImportInfo;
};

export type SheetImportFeature = {
  name: string;
  read: (ctx: SheetImportContext) => void;
};

export type WorkbookImportFeature = {
  name: string;
  read: (ctx: WorkbookImportContext) => void;
};

export type PartRelationship = { id: string; type: string; target: string };

export function resolvePartPath(baseDir: string, target: string) {
  return resolveTarget(baseDir, target);
}

/** Relationships of a part ("xl/worksheets/sheet1.xml" -> its .rels), targets resolved to zip paths. */
export function partRelationships(
  files: IuploadfileList,
  partPath: string
): PartRelationship[] {
  const folder = partFolder(partPath);
  return readRelationships(files[relsPathFor(partPath)])
    .filter((rel) => rel.id && rel.type && rel.target)
    .map(({ id, type, target, external }) => ({
      id,
      type,
      target: external ? target : resolveTarget(folder, target),
    }));
}

function textOf(element: Element) {
  const ts = element.getInnerElements("t") || [];
  const text = ts.map((t) => t.value || "").join("");
  return decodeXstring(decodeXmlEntities(text));
}

const MAX_ROWS = 1048576;
const MAX_COLUMNS = 16384;

const COMMENTS_REL = /\/comments$/;
const VML_REL = /\/vmlDrawing$/;

/** Cells ("r_c", 0-based) whose note shape is visible (`<x:Visible/>`). */
export function visibleVmlNotes(vml: string): Set<string> {
  const out = new Set<string>();
  xmlElements(vml, "shape").forEach(({ inner }) => {
    const data = xmlElement(inner, "ClientData");
    if (data?.attrs.ObjectType !== "Note") return;
    // an empty element says "true"
    const visible = xmlText(data.inner, "Visible");
    if (visible == null || /^\s*f/i.test(visible)) return;
    const row = xmlText(data.inner, "Row");
    const col = xmlText(data.inner, "Column");
    if (row != null && col != null) out.add(`${row.trim()}_${col.trim()}`);
  });
  return out;
}

/**
 * Notes (legacy comments) -> `cell.ps`. The legacy placeholders of threaded
 * comments are skipped: threads are read by readThreadedComments.
 */
export function readNotes(ctx: SheetImportContext) {
  const rels = partRelationships(ctx.files, ctx.sheetFile);
  const notes = new Map<string, string>();

  rels
    .filter((x) => COMMENTS_REL.test(x.type) && ctx.files[x.target])
    .forEach((rel) => {
      ctx.readXml
        .getElementsByTagName("commentList/comment", rel.target)
        .forEach((comment) => {
          const { ref } = comment.attributeList;
          const text = comment.getInnerElements("text");
          if (!ref || text == null) return;
          notes.set(ref, textOf(text[0]));
        });
    });

  // cells with a threaded comment: their note is its legacy placeholder
  const threaded = threadedCommentCells(ctx);
  if (threaded.size > 0) {
    Array.from(notes.keys()).forEach((ref) => {
      const range = getcellrange(ref);
      if (range && threaded.has(`${range.row[0]}_${range.column[0]}`)) {
        notes.delete(ref);
      }
    });
  }

  // notes shown permanently (Show/Hide Note)
  const shown = new Set<string>();
  const boxes = new Map<string, NoteBox>();
  rels
    .filter((x) => VML_REL.test(x.type) && ctx.files[x.target])
    .forEach((rel) => {
      const vml = ctx.files[rel.target];
      visibleVmlNotes(vml).forEach((k) => shown.add(k));
      readNoteBoxes(vml, (axis, index) =>
        ctx.sheet.getAxisStart(index, axis)
      ).forEach((box, key) => boxes.set(key, box));
    });

  if (notes.size === 0) return;
  const cells = new Map(
    ctx.sheet.celldata.map((cell) => [`${cell.r}_${cell.c}`, cell])
  );
  notes.forEach((value, ref) => {
    const range = getcellrange(ref);
    if (range == null) return;
    const r = range.row[0];
    const c = range.column[0];
    if (!(r >= 0 && r < MAX_ROWS && c >= 0 && c < MAX_COLUMNS)) return;
    const key = `${r}_${c}`;
    let cell = cells.get(key);
    if (cell == null) {
      cell = { r, c, v: {} as any };
      cells.set(key, cell);
      ctx.sheet.celldata.push(cell);
    }
    if (cell.v == null || typeof cell.v !== "object") cell.v = {} as any;
    (cell.v as any).ps = {
      left: null,
      top: null,
      width: null,
      height: null,
      ...boxes.get(key),
      value,
      isShow: shown.has(key),
    };
  });
}

const TABLE_REL = /\/table$/;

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

/** One table part (xl/tables/tableN.xml) as a TinySheet table, or null. */
export function parseTablePart(xml: string) {
  const attrs = xmlTag(xml, "table");
  if (!attrs) return null;
  const range = getcellrange(attrs.ref ?? "");
  const name = decodeXstring(attrs.displayName || attrs.name || "");
  if (!range || !name) return null;
  if (
    !(range.row[0] >= 0 && range.row[1] < MAX_ROWS) ||
    !(range.column[0] >= 0 && range.column[1] < MAX_COLUMNS)
  ) {
    return null;
  }
  const columns = xmlTags(xml, "tableColumn").map(({ attrs: a }) => {
    const fn = TOTAL_FUNCTIONS.has(a.totalsRowFunction)
      ? a.totalsRowFunction
      : "none";
    const col: Record<string, any> = {
      name: decodeXstring(a.name ?? ""),
      totalFunction: fn,
    };
    if (a.totalsRowLabel) col.totalLabel = decodeXstring(a.totalsRowLabel);
    return col;
  });
  const style = xmlTag(xml, "tableStyleInfo") ?? {};
  const headerRow = attrs.headerRowCount !== "0";
  const totalRow = Number(attrs.totalsRowCount ?? 0) > 0;
  let lastRow = range.row[1];
  // Excel's empty "insert row" of a table without data rows is not data
  if (
    isXmlTrue(attrs.insertRow) &&
    headerRow &&
    !totalRow &&
    lastRow > range.row[0]
  )
    lastRow -= 1;
  return {
    name,
    range: {
      row: [range.row[0], lastRow] as [number, number],
      column: [range.column[0], range.column[1]] as [number, number],
    },
    headerRow,
    totalRow,
    bandedRows: isXmlTrue(style.showRowStripes),
    bandedColumns: isXmlTrue(style.showColumnStripes),
    firstColumn: isXmlTrue(style.showFirstColumn),
    lastColumn: isXmlTrue(style.showLastColumn),
    style: style.name || "None",
    columns,
  };
}

/**
 * Write a table's look (header, total and band fills, bold rows) into its
 * cells, as TinySheet keeps it (core's applyTableFormatting): Excel draws
 * it from the table style instead. Fills the file sets itself are kept.
 */
function applyTableLook(sheet: FortuneSheet, table: any) {
  const [r1, r2] = table.range.row;
  const [c1, c2] = table.range.column;
  const inside = (r: number, c: number) =>
    r >= r1 && r <= r2 && c >= c1 && c <= c2;
  // Row/column slots avoid allocating and hashing two strings per table cell.
  const entries: any[][] = [];
  sheet.celldata.forEach((cell) => {
    if (inside(cell.r, cell.c)) (entries[cell.r] ??= [])[cell.c] = cell;
  });
  const data: any[][] = [];
  for (let r = r1; r <= r2; r += 1) {
    data[r] = [];
    for (let c = c1; c <= c2; c += 1) {
      const v = entries[r]?.[c]?.v;
      data[r][c] = v && typeof v === "object" ? v : null;
    }
  }
  const id = "__import__";
  applyTableFormatting({ luckysheetfile: [{ id, data }] } as any, id, table);
  for (let r = r1; r <= r2; r += 1) {
    for (let c = c1; c <= c2; c += 1) {
      const v = data[r][c];
      if (!v || Object.keys(v).length === 0) continue;
      const entry = entries[r]?.[c];
      if (entry) entry.v = v;
      else sheet.celldata.push({ r, c, v });
    }
  }
}

/** Reads the colours of the colour filters of a workbook. */
export const filterColors =
  (ctx: SheetImportContext): FilterColorReader =>
  (dxfId, ofCell) =>
    readFilterColor(ctx.files, ctx.styles, dxfId, ofCell);

/** Filter buttons and state, calculated columns and custom totals. */
function applyTableExtras(
  sheet: FortuneSheet,
  table: any,
  extras: TablePartExtras,
  sourceBacked = false
) {
  if (table.headerRow && !extras.hasAutoFilter) table.filterButton = false;
  extras.hiddenButtons.forEach((i) => {
    if (table.columns[i]) table.columns[i].hiddenButton = true;
  });
  Object.entries(extras.calculated).forEach(([i, f]) => {
    const col = table.columns[Number(i)];
    if (col) col.calculatedFormula = f;
  });
  Object.entries(extras.totals).forEach(([i, f]) => {
    const col = table.columns[Number(i)];
    if (col && col.totalFunction === "custom") col.totalFormula = f;
  });
  if (sourceBacked && extras.filters.length) {
    table._sourceFilters = extras.filters;
    return;
  }
  const filters = tableFiltersFromXlsx(sheet as any, table, extras.filters);
  if (filters) table.filters = filters;
}

const SLICER_REL = /\/slicer$/;
const DRAWING_REL = /\/drawing$/;

/** Table slicers of the sheet (x14 slicers part + x15 table caches). */
function readTableSlicers(
  ctx: SheetImportContext,
  rels: PartRelationship[],
  parsed: { table: any; extras: TablePartExtras }[]
) {
  const slicerRels = rels.filter(
    (x) => SLICER_REL.test(x.type) && ctx.files[x.target]
  );
  if (slicerRels.length === 0) return;
  const caches = readSlicerCaches(ctx.files);
  const drawing = rels.find(
    (x) => DRAWING_REL.test(x.type) && ctx.files[x.target]
  );
  const anchors = drawing
    ? readSlicerAnchors(ctx.files[drawing.target])
    : new Map();
  slicerRels.forEach((rel) => {
    readSlicerPart(ctx.files[rel.target]).forEach((a) => {
      const cache = caches.get(a.cache.toUpperCase());
      const entry = cache && parsed.find((p) => p.extras.id === cache.tableId);
      if (!cache || !entry) return;
      const k = entry.extras.columnIds.indexOf(cache.columnId);
      const column = entry.table.columns[k];
      if (!column) return;
      const anchor = anchors.get(a.name.toUpperCase());
      const slicer: Record<string, any> = {
        name: decodeXstring(cache.name),
        column: column.name,
        caption: a.caption != null ? decodeXstring(a.caption) : column.name,
        showCaption: !isXmlFalse(a.showCaption),
        r: anchor?.r ?? entry.table.range.row[0],
        c: anchor?.c ?? entry.table.range.column[1] + 2,
        offsetX: anchor?.offsetX ?? 0,
        offsetY: anchor?.offsetY ?? 0,
        width:
          anchor?.width ??
          (anchor?.toC != null ? (anchor.toC - anchor.c) * 74 : 180),
        height:
          anchor?.height ??
          (anchor?.toR != null ? (anchor.toR - anchor.r) * 20 : 240),
        columnCount: Math.max(1, Number(a.columnCount) || 1),
        buttonHeight: a.rowHeight
          ? Math.max(12, Math.round(Number(a.rowHeight) / 9525))
          : 26,
        style: a.style || "SlicerStyleLight1",
      };
      if (cache.sortOrder === "descending") slicer.sortOrder = "descending";
      if (cache.crossFilter === "showItemsWithNoData") {
        slicer.noDataLast = false;
      }
      (entry.table.slicers ??= []).push(slicer);
    });
  });
}

/**
 * Table parts -> `sheet.tables`, with their look written into the cells.
 * Formulas inside a table refer to it unqualified, as in Excel's formula
 * bar (`[@Price]`, `[Sales]`). Filter state, calculated columns, custom
 * totals and table slicers are read too (tableExtras.ts).
 */
export function readTables(ctx: SheetImportContext) {
  const rels = partRelationships(ctx.files, ctx.sheetFile);
  const colorOf = filterColors(ctx);
  const parsed = rels
    .filter((x) => TABLE_REL.test(x.type) && ctx.files[x.target])
    .map((rel) => {
      const xml = ctx.files[rel.target];
      const table = parseTablePart(xml);
      return table
        ? { table, extras: parseTablePartExtras(xml, table.name, colorOf) }
        : null;
    })
    .filter((t): t is NonNullable<typeof t> => t != null)
    .filter(
      ({ table: t }) =>
        t.columns.length === t.range.column[1] - t.range.column[0] + 1
    );
  if (parsed.length === 0) return;
  const tables = parsed.map((p) => p.table);
  (ctx.sheet as any).tables = tables;
  if (!ctx.workbook.sourceBacked)
    tables.forEach((table) => applyTableLook(ctx.sheet, table));
  ctx.sheet.celldata.forEach((cell) => {
    const v = cell.v as any;
    if (!v || typeof v.f !== "string" || v.f.indexOf("[") < 0) return;
    const table = tables.find(
      (t) =>
        cell.r >= t.range.row[0] &&
        cell.r <= t.range.row[1] &&
        cell.c >= t.range.column[0] &&
        cell.c <= t.range.column[1]
    );
    if (table) v.f = unqualifyStructuredReferences(v.f, table.name);
  });
  parsed.forEach(({ table, extras }) =>
    applyTableExtras(ctx.sheet, table, extras, ctx.workbook.sourceBacked)
  );
  readTableSlicers(ctx, rels, parsed);
}

/** Per-sheet readers, in order. */
export const sheetImportFeatures: SheetImportFeature[] = [
  // frozen and split panes, selection
  { name: "sheet-view", read: (ctx) => readSheetView(ctx) },
  { name: "auto-filter", read: (ctx) => readSheetFilter(ctx) },
  { name: "notes", read: readNotes },
  { name: "threadedComments", read: readThreadedComments },
  { name: "tables", read: readTables },
  { name: "page-setup", read: readPageSetup },
  { name: "data-tables", read: (ctx) => readDataTables(ctx) },
  // pictures in cells (rich values, see FortuneCellImage.ts)
  { name: "cell-images", read: (ctx) => readCellImages(ctx) },
  { name: "sparklines", read: (ctx) => readSparklines(ctx) },
  { name: "outline", read: readOutline },
  // shapes, text boxes, connectors and groups of the drawing part
  { name: "shapes", read: readShapes },
  // sheetProtection, protectedRanges, sheetView flags
  { name: "protection", read: readSheetProtection },
  { name: "checkboxes", read: (ctx) => readCheckboxes(ctx) },
  // Conditional formatting (P5) and charts (P12) plug in here.
];

/** Workbook-level readers (defined names (P3), PivotTables, ...). */
export const workbookImportFeatures: WorkbookImportFeature[] = [
  // _xlnm.Print_Area / _xlnm.Print_Titles -> sheet.pageSetup
  { name: "print-names", read: readPrintNames },
  { name: "calc-properties", read: importCalcProperties },
  // PivotTables (they need every sheet, for their source sheet's id)
  { name: "pivot-tables", read: (ctx) => readPivotTables(ctx) },
  { name: "workbook-protection", read: readWorkbookProtection },
];

export function registerSheetImportFeature(feature: SheetImportFeature) {
  sheetImportFeatures.push(feature);
}

export function registerWorkbookImportFeature(feature: WorkbookImportFeature) {
  workbookImportFeatures.push(feature);
}
