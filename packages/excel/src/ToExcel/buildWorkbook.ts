/**
 * TinySheet -> xlsx export pipeline.
 *
 * `buildExcelWorkbook` turns TinySheet sheets (with `data` or `celldata`)
 * into a ts-xlsx workbook by running a list of feature writers per sheet,
 * then per workbook. `exportToXlsx` serialises it and runs the registered
 * zip post-processors on the package for what the workbook model cannot express (see
 * postProcessors.ts, `registerXlsxPostProcessor`).
 *
 * Extending: other feature owners (defined names, conditional formatting,
 * charts, ...) add a writer to `sheetExportFeatures` /
 * `workbookExportFeatures` (or call `registerSheetExportFeature`) instead of
 * editing the cell writer. Writers run in array order; the built-in order is
 * sheet properties -> sizes -> cells -> tables -> notes -> threaded comments
 * -> merges ->
 * borders -> images -> data validation -> views.
 */
import * as Xlsx from "@lofcz/ts-xlsx/core";
import { writeXlsx } from "@lofcz/ts-xlsx/xlsx";
import { writeCharts } from "./ExcelChart";
import JSZip from "jszip";
import type { XlsxPostProcessInfo } from "./postProcess";
import type { XlsxWorksheetPart } from "./postProcessors";
import { runXlsxPostProcessors } from "./postProcessors";
import { writeCells, writeNotes } from "./ExcelStyle";
import { setBorder } from "./ExcelBorder";
import { setImages } from "./ExcelImage";
import { writeCellImages } from "./ExcelCellImage";
import { setDataValidations } from "./ExcelValidation";
import { writeDataTables } from "../common/dataTables";
import { writeTables } from "./ExcelTable";
import { writeThreadedComments } from "./ExcelThreadedComments";
import {
  writeColumnsAndRows,
  writeMerges,
  writeSheetViews,
} from "./ExcelConfig";
import { xmlText, xmlTextDeep } from "./xlsxParts";
import { colorToArgb } from "../common/units";
import {
  writeSheetProtection,
  writeWorkbookProtection,
} from "./ExcelProtection";
import { setDefinedNames } from "../common/definedNames";
import { exportCalcProperties } from "../common/calcProperties";
import {
  isListSheetName,
  prepareValidationLists,
  writeValidationLists,
} from "../common/validationLists";
import { writePageSetup, writePrintNames } from "../common/pageSetup";
import { writeOutline } from "../common/outline";
import { setConditionalFormatting } from "./ExcelConditionFormat";
import { writeSparklines } from "./ExcelSparkline";
import { collectCheckboxes } from "./ExcelCheckbox";
import { shapesToAnchorsXml } from "../shapes/exportXlsx";
import {
  preserveWorkbookEdits,
  type XlsxPreservation,
  type XlsxFidelityDiagnostic,
} from "../preservation";

export type XlsxExportOptions = {
  preservation?: XlsxPreservation;
  /** Called for each retained cache or feature requiring review after a structural edit. */
  onDiagnostic?: (diagnostic: XlsxFidelityDiagnostic) => void;
  /** Skip sheets with hide=1 instead of exporting them as hidden. */
  skipHiddenSheets?: boolean;
  /** Column width (px) used for columns without an explicit width. */
  defaultColumnWidth?: number;
  /** Workbook creator metadata. */
  creator?: string;
  /** Fixed document and ZIP timestamp for reproducible exports. */
  timestamp?: Date;
};

export type ExportCell = Record<string, any>;
export type ExportCellMatrix = (ExportCell | null)[][];

export type SheetExportContext = {
  workbook: Xlsx.Workbook;
  worksheet: Xlsx.Worksheet;
  /** The TinySheet sheet being exported. */
  sheet: any;
  /** Cell matrix of the sheet (built from celldata when data is absent). */
  data: ExportCellMatrix;
  /** All sheets being exported (for cross-sheet lookups). */
  sheets: any[];
  options: XlsxExportOptions;
  /** Zip-level fixups collected while writing (dynamic arrays, ...). */
  post: XlsxPostProcessInfo;
};

export type WorkbookExportContext = {
  workbook: Xlsx.Workbook;
  sheets: any[];
  /** Worksheet per exported sheet, in the same order as `sheets`. */
  worksheets: (Xlsx.Worksheet | null)[];
  options: XlsxExportOptions;
  post: XlsxPostProcessInfo;
};

export type SheetExportFeature = {
  name: string;
  write: (ctx: SheetExportContext) => void;
};

export type WorkbookExportFeature = {
  name: string;
  write: (ctx: WorkbookExportContext) => void;
};

function borders(ctx: SheetExportContext) {
  const { config } = ctx.sheet;
  if (!config?.borderInfo?.length && !config?.sourceBorders) return;
  // Borders on hidden rows/columns are still borders in Excel.
  const visibleConfig = { ...config };
  if (config.sourceBorders) {
    const source: any[] = [];
    ctx.data.forEach((row, r) =>
      row?.forEach((cell, c) => {
        if (cell?.sourceBorder)
          source.push({
            rangeType: "cell",
            value: {
              ...cell.sourceBorder,
              row_index: r,
              col_index: c,
            },
          });
      })
    );
    visibleConfig.borderInfo = source.concat(config.borderInfo ?? []);
  }
  if (!visibleConfig.borderInfo?.length) return;
  delete visibleConfig.rowhidden;
  delete visibleConfig.colhidden;
  setBorder(
    { ...ctx.sheet, config: visibleConfig, data: ctx.data },
    ctx.worksheet
  );
}

/** Per-sheet writers, in order. */
export const sheetExportFeatures: SheetExportFeature[] = [
  { name: "columns-rows", write: writeColumnsAndRows },
  { name: "cells", write: writeCells },
  // pictures placed in cells (rich values, see ExcelCellImage.ts)
  { name: "cell-images", write: writeCellImages },
  { name: "outline", write: writeOutline },
  { name: "tables", write: writeTables },
  { name: "data-tables", write: writeDataTables },
  { name: "notes", write: writeNotes },
  // after notes: a thread's legacy note replaces a note on the same cell
  { name: "threaded-comments", write: writeThreadedComments },
  { name: "merges", write: writeMerges },
  { name: "borders", write: borders },
  {
    name: "images",
    write: (ctx) =>
      setImages({ ...ctx.sheet, data: ctx.data }, ctx.worksheet, ctx.workbook),
  },
  {
    name: "data-validation",
    write: (ctx) => setDataValidations(ctx.sheet, ctx.worksheet, ctx.post),
  },
  {
    name: "conditional-formatting",
    write: (ctx) => setConditionalFormatting(ctx.sheet, ctx.worksheet),
  },
  { name: "views", write: writeSheetViews },
  { name: "page-setup", write: writePageSetup },
  { name: "sparklines", write: writeSparklines },
  // sheetProtection / protectedRanges (the "protection" post-processor)
  { name: "protection", write: writeSheetProtection },
  { name: "checkboxes", write: collectCheckboxes },
  { name: "charts", write: writeCharts },
  {
    name: "shapes",
    write: (ctx) => {
      if (ctx.sheet.shapes?.length)
        ctx.worksheet.addDrawingXml(shapesToAnchorsXml(ctx.sheet, 1));
    },
  },
];

/** Workbook-level writers (run after every sheet was written). */
export const workbookExportFeatures: WorkbookExportFeature[] = [
  {
    name: "defined-names",
    write: (ctx) => setDefinedNames(ctx.workbook, ctx.sheets),
  },
  { name: "print-names", write: writePrintNames },
  { name: "calc-properties", write: exportCalcProperties },
  { name: "workbook-protection", write: writeWorkbookProtection },
  // the sheet of the lists too long for their validation rule
  { name: "validation-lists", write: writeValidationLists },
];

export function registerSheetExportFeature(
  feature: SheetExportFeature,
  before?: string
) {
  const at = before
    ? sheetExportFeatures.findIndex((f) => f.name === before)
    : -1;
  if (at >= 0) sheetExportFeatures.splice(at, 0, feature);
  else sheetExportFeatures.push(feature);
}

export function registerWorkbookExportFeature(feature: WorkbookExportFeature) {
  workbookExportFeatures.push(feature);
}

/** The sheet's cells as a matrix, whether it is loaded (data) or not (celldata). */
export function sheetCellMatrix(sheet: any): ExportCellMatrix {
  if (Array.isArray(sheet?.data) && sheet.data.length > 0) return sheet.data;
  const matrix: ExportCellMatrix = [];
  const celldata: any[] = sheet?.celldata || [];
  celldata.forEach((cell) => {
    if (cell?.v == null) return;
    if (!matrix[cell.r]) matrix[cell.r] = [];
    matrix[cell.r][cell.c] = cell.v;
  });
  return matrix;
}

/**
 * The sheet without characters XML cannot carry. Cells are left alone: their
 * texts keep such characters as _xHHHH_, the cell writers clean the rest.
 */
function representableSheet(sheet: any) {
  if (sheet == null) return sheet;
  const { data, celldata, calcChain, ...rest } = sheet;
  const clean = xmlTextDeep(rest);
  return clean === rest
    ? sheet
    : {
        ...clean,
        ...(data === undefined ? {} : { data }),
        ...(celldata === undefined ? {} : { celldata }),
        ...(calcChain === undefined ? {} : { calcChain }),
      };
}

function sortedSheets(sheets: any[]) {
  return sheets
    .map((sheet, i) => ({ sheet, i }))
    .sort((a, b) => {
      const oa = Number(a.sheet?.order ?? a.i);
      const ob = Number(b.sheet?.order ?? b.i);
      return oa - ob || a.i - b.i;
    })
    .map((x) => representableSheet(x.sheet));
}

/**
 * Excel sheet names: max 31 chars, none of : \ / ? * [ ], no apostrophe at
 * either end, not the reserved "History", unique.
 */
function excelSheetName(name: string, used: Set<string>) {
  let base = xmlText(
    xmlText(String(name ?? "Sheet"))
      .replace(/[:\\/?*[\]]/g, "_")
      .replace(/^'+/, "")
      .slice(0, 31)
  ).replace(/'+$/, "");
  if (!base.trim()) base = "Sheet";
  if (base.toLowerCase() === "history") base += "_";
  let candidate = base;
  let n = 2;
  while (used.has(candidate.toLowerCase())) {
    const suffix = ` (${n})`;
    candidate = xmlText(base.slice(0, 31 - suffix.length)) + suffix;
    n += 1;
  }
  used.add(candidate.toLowerCase());
  return candidate;
}

/** The tab the workbook opens on: the current sheet, else the first visible. */
function activeTabIndex(
  workbook: Xlsx.Workbook,
  sheets: any[],
  worksheets: (Xlsx.Worksheet | null)[]
) {
  const current = worksheets.find(
    (worksheet, i) =>
      worksheet?.state === "visible" && Number(sheets[i]?.status) === 1
  );
  return current
    ? workbook.worksheets.indexOf(current)
    : workbook.worksheets.findIndex((ws) => ws.state === "visible");
}

export type BuiltWorkbook = {
  workbook: Xlsx.Workbook;
  post: XlsxPostProcessInfo;
  /** Exported sheets in workbook order. */
  sheets: any[];
  /** Worksheet part per exported sheet (for the zip post-processors). */
  worksheets: XlsxWorksheetPart[];
};

/**
 * Build a ts-xlsx workbook from TinySheet sheets. Returns the workbook and
 * the post-processing info `postProcessXlsx` needs.
 */
export function buildExcelWorkbookWithInfo(
  sheets: any[],
  options: XlsxExportOptions = {}
): BuiltWorkbook {
  const workbook = new Xlsx.Workbook();
  workbook.properties.creator = options.creator ?? "TinySheet";
  workbook.properties.created = options.timestamp ?? new Date();
  const post: XlsxPostProcessInfo = {
    worksheetIds: [],
    visibleNotes: {},
    features: {},
  };
  const parts: XlsxWorksheetPart[] = [];
  const ordered = sortedSheets(sheets || []);
  const used = new Set<string>();
  used.add(
    prepareValidationLists(
      post,
      ordered.map((sheet) => sheet?.name)
    ).toLowerCase()
  );
  const worksheets: (Xlsx.Worksheet | null)[] = [];

  ordered.forEach((sheet) => {
    if (options.skipHiddenSheets && sheet?.hide === 1) {
      worksheets.push(null);
      return;
    }
    const tab = colorToArgb(sheet?.color);
    const worksheet = workbook.addWorksheet(excelSheetName(sheet?.name, used), {
      state: sheet?.hide === 1 ? "hidden" : "visible",
    });
    if (tab) worksheet.tabColor = { argb: tab };
    worksheets.push(worksheet);
    post.worksheetIds.push(worksheet.id);
    parts.push({
      id: worksheet.id,
      name: worksheet.name,
      path: `xl/worksheets/sheet${worksheet.id}.xml`,
      sheet,
    });
    const ctx: SheetExportContext = {
      workbook,
      worksheet,
      sheet,
      data: sheetCellMatrix(sheet),
      sheets: ordered,
      options,
      post,
    };
    sheetExportFeatures.forEach((feature) => feature.write(ctx));
  });

  // Excel needs at least one visible sheet.
  const visible = workbook.worksheets.filter((ws) => ws.state === "visible");
  if (workbook.worksheets.length > 0 && visible.length === 0) {
    workbook.worksheets[0].state = "visible";
  }
  if (workbook.worksheets.length === 0) workbook.addWorksheet("Sheet1");
  workbook.view.activeTab = activeTabIndex(workbook, ordered, worksheets);

  const wbCtx: WorkbookExportContext = {
    workbook,
    sheets: ordered,
    worksheets,
    options,
    post,
  };
  workbookExportFeatures.forEach((feature) => feature.write(wbCtx));
  return { workbook, post, sheets: ordered, worksheets: parts };
}

export function buildExcelWorkbook(
  sheets: any[],
  options: XlsxExportOptions = {}
): Xlsx.Workbook {
  return buildExcelWorkbookWithInfo(sheets, options).workbook;
}

/** Serialise TinySheet sheets as an .xlsx file. */
export async function exportToXlsx(
  sheets: any[],
  options: XlsxExportOptions = {}
): Promise<Uint8Array> {
  const built = buildExcelWorkbookWithInfo(sheets, options);
  const buffer = writeXlsx(built.workbook);
  // Registered post-processors handle the remaining editor-specific extensions.
  const bytes = await runXlsxPostProcessors(buffer, {
    sheets: built.sheets,
    worksheets: built.worksheets,
    workbook: built.workbook,
    post: built.post,
    options,
  });
  if (!options.preservation) return bytes;
  const result = await preserveWorkbookEdits(
    options.preservation,
    built.worksheets.map((part) => ({ ...part.sheet, name: part.name })),
    bytes,
    built.workbook.worksheets
      .slice(built.worksheets.length)
      .find((ws) => isListSheetName(ws.name))?.name
  );
  result.diagnostics.forEach((diagnostic) => {
    // the lists' sheet comes and goes with the rules
    if (!isListSheetName(diagnostic.sheet)) options.onDiagnostic?.(diagnostic);
  });
  return result.data;
}
