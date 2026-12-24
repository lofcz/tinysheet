/**
 * Defined names in xlsx files <-> TinySheet's model (`sheet.definedNames`,
 * see core/src/modules/names.ts).
 *
 * xlsx stores names in xl/workbook.xml:
 *   <definedName name="Rate">0.2</definedName>
 *   <definedName name="Local" localSheetId="1">Sheet2!$A$1</definedName>
 *   <definedName name="Fn">_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2)</definedName>
 * Built-in names (`_xlnm.Print_Area`, `_xlnm._FilterDatabase`, ...) are
 * skipped.
 */

import { looksLikeCellReference } from "@lofcz/tinysheet-core";
import type { WorkbookExportContext } from "../ToExcel/buildWorkbook";
import { formulaParser, isWritableFormula } from "../ToExcel/writableFormula";
import { escapeXmlAttr, xmlText } from "../ToExcel/xlsxParts";
import { toExcelFormula } from "./formulaText";
import {
  decodeXmlEntities,
  decodeXstring,
  isXmlTrue,
  xmlElements,
} from "../ToFortuneSheet/xmlScan";

export type DefinedNameModel = {
  name: string;
  refersTo: string;
  local?: boolean;
  comment?: string;
  hidden?: boolean;
};

export type XlsxDefinedName = {
  name: string;
  /** index into the workbook's <sheets> list for sheet-scoped names */
  localSheetId?: number;
  hidden?: boolean;
  comment?: string;
  /** formula text without "=" as stored in the file, entities decoded */
  text: string;
};

/** Apply `fn` to the parts of a formula outside string literals. */
function mapOutsideStrings(text: string, fn: (part: string) => string) {
  return text
    .split(/("(?:[^"]|"")*")/)
    .map((part, i) => (i % 2 === 1 ? part : fn(part)))
    .join("");
}

/** `_xlfn.LAMBDA(_xlpm.x, _xlpm.x*2)` -> `LAMBDA(x, x*2)` */
export function stripFutureFunctionPrefixes(text: string) {
  return mapOutsideStrings(text, (part) =>
    part.replace(/_xlfn\.(_xlws\.)?/gi, "").replace(/_xlpm\./gi, "")
  );
}

/**
 * Converts the definedName entries of an xlsx file into per-sheet model
 * entries. `sheetNames` lists the workbook's sheets in <sheets> order.
 * Workbook-scoped names go to the first sheet.
 */
export function importDefinedNames(
  names: XlsxDefinedName[],
  sheetNames: string[]
): Map<string, DefinedNameModel[]> {
  const out = new Map<string, DefinedNameModel[]>();
  names.forEach((n) => {
    if (!n.name || /^_xlnm\./i.test(n.name)) return;
    const text = stripFutureFunctionPrefixes((n.text ?? "").trim());
    if (!text) return;
    const local = n.localSheetId != null && !Number.isNaN(n.localSheetId);
    const sheetName = local ? sheetNames[n.localSheetId!] : sheetNames[0];
    if (sheetName == null) return;
    const entry: DefinedNameModel = { name: n.name, refersTo: `=${text}` };
    if (local) entry.local = true;
    if (n.hidden) entry.hidden = true;
    if (n.comment) entry.comment = n.comment;
    const list = out.get(sheetName) ?? [];
    list.push(entry);
    out.set(sheetName, list);
  });
  return out;
}

/** Reads the <definedName> elements of xl/workbook.xml. */
export function readDefinedNamesXml(workbookXml: string): XlsxDefinedName[] {
  return xmlElements(workbookXml, "definedName")
    .filter(({ attrs }) => attrs.name)
    .map(({ attrs, inner }) => ({
      name: decodeXstring(attrs.name),
      localSheetId:
        attrs.localSheetId != null
          ? parseInt(attrs.localSheetId, 10)
          : undefined,
      hidden: isXmlTrue(attrs.hidden),
      comment: attrs.comment != null ? decodeXstring(attrs.comment) : undefined,
      text: decodeXstring(decodeXmlEntities(inner)),
    }));
}

/** Excel's rules for a name (see core's validateDefinedName). */
export function isWritableName(name: string) {
  return (
    name.length <= 255 &&
    /^[A-Za-z_\\\u00C0-\uFFFF][A-Za-z0-9_.\\?\u00C0-\uFFFF]*$/.test(name) &&
    !/^(?:true|false|_xlnm\..*)$/i.test(name) &&
    !looksLikeCellReference(name)
  );
}

type WrittenName = {
  name: string;
  refersTo: string;
  /** Index of the worksheet the name is limited to. */
  scope?: number;
  comment?: string;
  hidden?: boolean;
};

/** The names of the workbook Excel accepts, each once in its scope. */
function writableNames(ctx: WorkbookExportContext): WrittenName[] {
  const out: WrittenName[] = [];
  const seen = new Set<string>();
  // tables share the names of the workbook
  ctx.sheets.forEach((sheet) =>
    (sheet?.tables ?? []).forEach((table: any) =>
      seen.add(`${String(table?.name).toUpperCase()}|`)
    )
  );
  ctx.sheets.forEach((sheet, i) => {
    const worksheet = ctx.worksheets[i];
    const names: DefinedNameModel[] = sheet?.definedNames ?? [];
    names.forEach((d) => {
      if (!d?.name || !d.refersTo || !isWritableName(d.name)) return;
      if (d.local && !worksheet) return;
      if (!isWritableFormula(d.refersTo, ctx.post)) return;
      const scope = d.local
        ? ctx.workbook.worksheets.indexOf(worksheet!)
        : undefined;
      const key = `${d.name.toUpperCase()}|${scope ?? ""}`;
      if (seen.has(key)) return;
      seen.add(key);
      out.push({
        name: d.name,
        refersTo: toExcelFormula(d.refersTo).formula,
        scope,
        comment: d.comment ? xmlText(d.comment).slice(0, 255) : undefined,
        hidden: d.hidden || undefined,
      });
    });
  });
  return out;
}

/** Names ts-xlsx may write itself: it compares each of them with all. */
const MAX_WRITER_NAMES = 1000;

/** Constants and references, which ts-xlsx has nothing to rewrite in. */
const PLAIN_DEFINITION =
  /^(?:#[A-Z/0-9]+[!?]?|-?\d+(?:\.\d+)?|"(?:[^"]|"")*"|\{[^()]*\}|(?:(?:'(?:[^']|'')+'|[A-Za-z_][\w.]*)!)?\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)$/i;

export const isPlainDefinition = (text: string) => PLAIN_DEFINITION.test(text);

/** Workbook writer: ranges, formulas and constants of the name manager. */
export function setDefinedNames(ctx: WorkbookExportContext) {
  const { workbook } = ctx;
  const names = writableNames(ctx);
  const plain: WrittenName[] = [];
  names.forEach((entry, i) => {
    if (
      names.length > MAX_WRITER_NAMES &&
      i > 0 &&
      isPlainDefinition(entry.refersTo) &&
      // a name hiding a function changes how formulas using it are written
      !formulaParser().getFunction(entry.name)
    ) {
      plain.push(entry);
      return;
    }
    const { scope, ...definition } = entry;
    workbook.defineName({
      ...definition,
      ...(scope != null ? { scope: workbook.worksheets[scope].name } : {}),
    });
  });
  if (plain.length === 0) return;
  (ctx.post.fixups ||= []).push(async (zip) => {
    const path = "xl/workbook.xml";
    const xml = await zip.file(path)!.async("string");
    const elements = plain.map(
      ({ name, refersTo, scope, comment, hidden }) =>
        `<definedName name="${escapeXmlAttr(name)}"` +
        (scope != null ? ` localSheetId="${scope}"` : "") +
        (comment ? ` comment="${escapeXmlAttr(comment)}"` : "") +
        (hidden ? ' hidden="1"' : "") +
        `>${escapeXmlAttr(refersTo)}</definedName>`
    );
    const end = xml.indexOf("</definedNames>");
    zip.file(path, xml.slice(0, end) + elements.join("") + xml.slice(end));
  });
}
