/**
 * Workbook calculation options <-> xlsx `<calcPr>` (xl/workbook.xml).
 *
 * TinySheet keeps them as `sheet.calcSettings` on every sheet (core
 * calculation.ts); the file stores
 *   <calcPr calcId="191029" calcMode="manual" iterate="1"
 *           iterateCount="50" iterateDelta="0.0001" fullCalcOnLoad="1"/>
 * Export writes the complete calculation settings element through the
 * zip post-processor.
 */
import type JSZip from "jszip";
import type { WorkbookExportContext } from "../ToExcel/buildWorkbook";
import type { WorkbookImportContext } from "../ToFortuneSheet/importFeatures";
import { escapeXmlText } from "../chart/xml";
import { elementSpans, isXmlTrue, xmlTag } from "../ToFortuneSheet/xmlScan";

export type CalcSettingsModel = {
  mode?: "auto" | "autoNoTable" | "manual";
  iterate?: boolean;
  maxIterations?: number;
  maxChange?: number;
  fullCalcOnLoad?: boolean;
};

/** Children of `<workbook>` in the order of CT_Workbook. */
const WORKBOOK_CHILDREN = [
  "fileVersion",
  "fileSharing",
  "workbookPr",
  "workbookProtection",
  "bookViews",
  "sheets",
  "functionGroups",
  "externalReferences",
  "definedNames",
  "calcPr",
  "oleSize",
  "customWorkbookViews",
  "pivotCaches",
  "smartTagPr",
  "smartTagTypes",
  "webPublishing",
  "fileRecoveryPr",
  "webPublishObjects",
  "extLst",
];

const MODES = ["auto", "autoNoTable", "manual"];

/** `<calcPr>` of a workbook.xml as calculation options (null: defaults). */
export function readCalcPr(workbookXml: string): CalcSettingsModel | null {
  const el = xmlTag(workbookXml, "calcPr");
  if (!el) return null;
  const out: CalcSettingsModel = {};
  if (MODES.includes(el.calcMode) && el.calcMode !== "auto") {
    out.mode = el.calcMode as CalcSettingsModel["mode"];
  }
  if (isXmlTrue(el.iterate)) out.iterate = true;
  if (el.iterateCount != null && Number.isFinite(Number(el.iterateCount))) {
    out.maxIterations = Number(el.iterateCount);
  }
  if (el.iterateDelta != null && Number.isFinite(Number(el.iterateDelta))) {
    out.maxChange = Number(el.iterateDelta);
  }
  if (isXmlTrue(el.fullCalcOnLoad)) out.fullCalcOnLoad = true;
  return Object.keys(out).length > 0 ? out : null;
}

/** The `<calcPr>` element for calculation options. */
export function calcPrElement(s: CalcSettingsModel, calcId = "191029") {
  const attrs = [`calcId="${calcId}"`];
  if (s.mode && s.mode !== "auto") attrs.push(`calcMode="${s.mode}"`);
  if (s.fullCalcOnLoad) attrs.push('fullCalcOnLoad="1"');
  if (s.iterate) attrs.push('iterate="1"');
  if (s.maxIterations != null && s.maxIterations !== 100) {
    attrs.push(`iterateCount="${Math.round(s.maxIterations)}"`);
  }
  if (s.maxChange != null && s.maxChange !== 0.001) {
    attrs.push(`iterateDelta="${s.maxChange}"`);
  }
  return `<calcPr ${attrs.join(" ")}/>`;
}

/** Replace (or add) the `<calcPr>` element of a workbook.xml. */
export function writeCalcPr(workbookXml: string, s: CalcSettingsModel) {
  const [existing] = elementSpans(workbookXml, "calcPr", { first: true });
  if (existing) {
    const calcId = xmlTag(workbookXml, "calcPr")?.calcId;
    return (
      workbookXml.slice(0, existing.start) +
      calcPrElement(s, calcId && escapeXmlText(calcId)) +
      workbookXml.slice(existing.end)
    );
  }
  const next = elementSpans(workbookXml, WORKBOOK_CHILDREN.join("|")).find(
    ({ name }) =>
      WORKBOOK_CHILDREN.indexOf(name) > WORKBOOK_CHILDREN.indexOf("calcPr")
  );
  const at = next?.start ?? workbookXml.lastIndexOf("</workbook>");
  if (at < 0) return workbookXml;
  return workbookXml.slice(0, at) + calcPrElement(s) + workbookXml.slice(at);
}

/** Workbook export feature: TinySheet calcSettings -> `<calcPr>`. */
export function exportCalcProperties(ctx: WorkbookExportContext) {
  const settings = ctx.sheets.find((s) => s?.calcSettings)?.calcSettings as
    | CalcSettingsModel
    | undefined;
  if (!settings) return;
  if (settings.fullCalcOnLoad) {
    ctx.workbook.fullCalcOnLoad = true;
  }
  ctx.post.fixups = [
    ...(ctx.post.fixups ?? []),
    async (zip: JSZip) => {
      const file = zip.file("xl/workbook.xml");
      if (!file) return;
      zip.file(
        "xl/workbook.xml",
        writeCalcPr(await file.async("string"), settings)
      );
    },
  ];
}

/** Workbook import feature: `<calcPr>` -> calcSettings on every sheet. */
export function importCalcProperties(ctx: WorkbookImportContext) {
  const key = Object.keys(ctx.files).find((k) => /xl\/workbook\.xml$/.test(k));
  const settings = key ? readCalcPr(ctx.files[key]) : null;
  if (!settings) return;
  ctx.sheets.forEach((sheet) => {
    (sheet as any).calcSettings = { ...settings };
  });
}
