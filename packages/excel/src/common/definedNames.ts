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

const FUTURE_FUNCTIONS = ["LAMBDA", "LET"];

/** `LAMBDA(x, x*2)` -> `_xlfn.LAMBDA(_xlpm.x, _xlpm.x*2)` (Excel's file form) */
export function addFutureFunctionPrefixes(text: string) {
  if (!/\b(LAMBDA|LET)\s*\(/i.test(text)) return text;
  // parameter / variable names: LAMBDA(a, b, body), LET(a, 1, b, 2, body)
  const params = new Set<string>();
  /** Open brackets; `arg` counts the arguments of LAMBDA / LET calls. */
  const open: { call?: string; arg: number; start: number }[] = [];
  const token = /"[^"]*"?|\b(?:(LAMBDA|LET)\s*)?\(|[({})]|,/gi;
  for (let m = token.exec(text); m; m = token.exec(text)) {
    const mark = m[0][m[0].length - 1];
    if (m[0][0] === '"') continue;
    if (mark === "(" || mark === "{") {
      open.push({
        call: m[1]?.toUpperCase(),
        arg: 0,
        start: token.lastIndex,
      });
    } else if (mark !== ",") {
      open.pop();
    } else {
      const top = open[open.length - 1];
      if (!top?.call) continue;
      // a longer argument is no name (names have up to 255 characters)
      const name =
        m.index - top.start < 1024 ? text.slice(top.start, m.index).trim() : "";
      if (
        (top.call === "LAMBDA" || top.arg % 2 === 0) &&
        /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name)
      ) {
        params.add(name.toUpperCase());
      }
      top.arg += 1;
      top.start = token.lastIndex;
    }
  }
  return mapOutsideStrings(text, (part) =>
    part.replace(
      /(^|[^A-Za-z0-9_.!$'])([A-Za-z_][A-Za-z0-9_.]*)(?=\s*(\()?)/g,
      (all, lead: string, ident: string, paren?: string) => {
        const upper = ident.toUpperCase();
        if (paren && FUTURE_FUNCTIONS.includes(upper)) {
          return `${lead}_xlfn.${ident}`;
        }
        if (!paren && params.has(upper)) return `${lead}_xlpm.${ident}`;
        return all;
      }
    )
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

/**
 * The definedName models ts-xlsx writes for the names of `sheets`
 * (TinySheet sheets); `worksheetNames` lists the exported worksheets in
 * order (for localSheetId).
 */
export function exportDefinedNames(
  sheets: { name: string; definedNames?: DefinedNameModel[] }[],
  worksheetNames: string[]
): { name: string; localSheetId?: number; ranges: string[] }[] {
  const out: { name: string; localSheetId?: number; ranges: string[] }[] = [];
  const seen = new Set<string>();
  sheets.forEach((sheet) => {
    (sheet.definedNames ?? []).forEach((d) => {
      if (!d?.name || !d.refersTo) return;
      let text = d.refersTo.trim();
      if (text.startsWith("=")) text = text.slice(1);
      text = addFutureFunctionPrefixes(text);
      const localSheetId = d.local
        ? worksheetNames.indexOf(sheet.name)
        : undefined;
      if (d.local && localSheetId! < 0) return;
      const key = `${d.name.toUpperCase()}|${localSheetId ?? ""}`;
      if (seen.has(key)) return;
      seen.add(key);
      out.push(
        localSheetId != null
          ? { name: d.name, localSheetId, ranges: [text] }
          : { name: d.name, ranges: [text] }
      );
    });
  });
  return out;
}

/** Add ranges, formulas and constants through the workbook's public name API. */
export function setDefinedNames(
  workbook: any,
  sheets: { name: string; definedNames?: DefinedNameModel[] }[]
) {
  const names = exportDefinedNames(
    sheets,
    (workbook.worksheets ?? []).map((ws: any) => ws.name)
  );
  if (names.length === 0) return;
  names.forEach((entry) =>
    workbook.defineName({
      name: entry.name,
      refersTo: entry.ranges.join(","),
      ...(entry.localSheetId != null
        ? { scope: workbook.worksheets[entry.localSheetId].name }
        : {}),
    })
  );
}
