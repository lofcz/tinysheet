/**
 * Views and filters of a preserved workbook.
 *
 * mergeXlsxEdits merges what ts-xlsx models. It reads neither split panes,
 * selections and headings nor every kind of filter, so those elements are
 * merged here as they are written: the source's own when the editor left
 * them alone, else the edited ones.
 */
import JSZip from "jszip";
import {
  findElement,
  insertWorksheetElement,
  setTagAttr,
  tagAttr,
} from "../ToExcel/xlsxParts";
import { decodeXmlEntities, xmlTags } from "../ToFortuneSheet/xmlScan";
import { mergeNoteShapes } from "./noteBoxes";
import { internalRelationships, relsPathFor } from "./relationships";

export type SheetMapping = {
  name: string;
  originalName?: string;
  baselineName?: string;
};

type Package = {
  zip: JSZip;
  /** Path of each worksheet part, by lower-case sheet name. */
  sheets: Map<string, string>;
  /** Path of each table part, by lower-case table name. */
  tables: Map<string, string>;
};

const text = async (zip: JSZip, path: string | undefined) =>
  (path && (await zip.file(path)?.async("string"))) || null;

/** The legacy drawing of a worksheet part. */
async function notesDrawing(zip: JSZip, part: string | undefined) {
  if (!part) return null;
  const rels = relsPathFor(part);
  const path = internalRelationships(
    { [rels]: (await text(zip, rels)) ?? "" },
    part
  ).find(({ type }) => type.endsWith("/vmlDrawing"))?.target;
  const xml = await text(zip, path);
  return path && xml ? { path, xml } : null;
}

async function openPackage(bytes: Uint8Array): Promise<Package> {
  const zip = await JSZip.loadAsync(bytes);
  const related = async (part: string) => {
    const path = relsPathFor(part);
    return internalRelationships(
      { [path]: (await text(zip, path)) ?? "" },
      part
    );
  };
  const workbook =
    (await related("")).find(({ type }) => type.endsWith("/officeDocument"))
      ?.target ?? "xl/workbook.xml";
  const targets = new Map(
    (await related(workbook)).map(({ id, target }) => [id, target])
  );
  const sheets = new Map<string, string>();
  xmlTags((await text(zip, workbook)) ?? "", "sheet").forEach(({ attrs }) => {
    const id = Object.keys(attrs).find((key) => key.endsWith(":id"));
    const target = id && targets.get(attrs[id]);
    if (attrs.name && target) sheets.set(attrs.name.toLowerCase(), target);
  });
  const tables = new Map<string, string>();
  await Promise.all(
    zip.file(/tables\/[^/]+\.xml$/).map(async (part) => {
      const open = /<table\b[^>]*>/.exec(await part.async("string"))?.[0];
      const name = open && tagAttr(open, "displayName");
      if (name) tables.set(decodeXmlEntities(name).toLowerCase(), part.name);
    })
  );
  return { zip, sheets, tables };
}

/** The element of the source when the edit left it alone, else the edited. */
function mergedElement(
  name: string,
  source: string | null,
  baseline: string | null,
  edited: string
) {
  const find = (xml: string) => findElement(xml, name)?.text ?? "";
  const next = find(edited);
  if (source == null || baseline == null || find(baseline) !== next)
    return next;
  // an attribute of an extension, as Excel's x14ac:dyDescent, can go
  const original = find(source).replace(/^<sheetFormatPr\b[^>]*>/, (open) =>
    open.replace(/\s[\w.-]+:[\w.-]+\s*=\s*(?:"[^"]*"|'[^']*')/g, "")
  );
  // names of other parts and namespaces of the source mean nothing here
  return /[<\s][\w.-]+:/.test(original) ? null : original;
}

function replaceElement(
  xml: string,
  name: string,
  element: string,
  insert: (xml: string) => string
) {
  const existing = findElement(xml, name);
  if (existing)
    return xml.slice(0, existing.start) + element + xml.slice(existing.end);
  return element ? insert(xml) : xml;
}

function mergeFilterMode(
  xml: string,
  source: string | null,
  baseline: string | null,
  edited: string
) {
  const flag = (part: string | null) =>
    /^(?:1|true)$/.test(
      tagAttr(/<sheetPr\b[^>]*>/.exec(part ?? "")?.[0] ?? "", "filterMode") ??
        ""
    );
  const on =
    source != null && baseline != null && flag(baseline) === flag(edited)
      ? flag(source)
      : flag(edited);
  if (on === flag(xml)) return xml;
  const open = /<sheetPr\b[^>]*>/.exec(xml)?.[0];
  if (!open)
    return insertWorksheetElement(xml, "sheetPr", '<sheetPr filterMode="1"/>');
  return xml.replace(open, () =>
    setTagAttr(open, "filterMode", on ? "1" : "0")
  );
}

export async function mergeViewsAndFilters(
  source: Uint8Array,
  baseline: Uint8Array,
  edited: Uint8Array,
  merged: Uint8Array,
  mapping: SheetMapping[]
): Promise<Uint8Array> {
  const [from, before, after, result] = await Promise.all(
    [source, baseline, edited, merged].map(openPackage)
  );
  let changed = false;
  const save = (path: string, xml: string, next: string) => {
    if (next === xml) return;
    changed = true;
    result.zip.file(path, next, { date: result.zip.file(path)?.date });
  };

  for (const { name, originalName, baselineName } of mapping) {
    const path = result.sheets.get(name.toLowerCase());
    /* eslint-disable no-await-in-loop */
    const xml = await text(result.zip, path);
    const next = await text(after.zip, after.sheets.get(name.toLowerCase()));
    if (!path || !xml || !next || !/<worksheet\b/.test(xml)) continue;
    const old = await text(
      from.zip,
      from.sheets.get(originalName?.toLowerCase() ?? "")
    );
    const base = await text(
      before.zip,
      before.sheets.get(baselineName?.toLowerCase() ?? "")
    );
    /* eslint-enable no-await-in-loop */
    // a source with prefixed elements cannot be compared as text
    const original = old && /<worksheet\b/.test(old) ? old : null;
    let out = xml;
    ["sheetViews", "sheetFormatPr", "autoFilter", "ignoredErrors"].forEach(
      (element) => {
        const chosen = mergedElement(element, original, base, next);
        if (chosen != null)
          out = replaceElement(out, element, chosen, (part) =>
            insertWorksheetElement(part, element, chosen)
          );
      }
    );
    save(path, xml, mergeFilterMode(out, original, base, next));

    // the places of notes are in the legacy drawings
    const [drawn, drawnBefore, drawnAfter] = await Promise.all([
      notesDrawing(result.zip, path),
      notesDrawing(before.zip, before.sheets.get(baselineName?.toLowerCase())),
      notesDrawing(after.zip, after.sheets.get(name.toLowerCase())),
    ]);
    if (drawn && drawnBefore && drawnAfter)
      save(
        drawn.path,
        drawn.xml,
        mergeNoteShapes(drawn.xml, drawnBefore.xml, drawnAfter.xml)
      );
  }

  for (const [name, path] of result.tables) {
    /* eslint-disable no-await-in-loop */
    const xml = await text(result.zip, path);
    const next = await text(after.zip, after.tables.get(name));
    if (!xml || !next) continue;
    const chosen = mergedElement(
      "autoFilter",
      await text(from.zip, from.tables.get(name)),
      await text(before.zip, before.tables.get(name)),
      next
    );
    /* eslint-enable no-await-in-loop */
    if (chosen == null) continue;
    save(
      path,
      xml,
      replaceElement(xml, "autoFilter", chosen, (part) =>
        part.replace(/<table\b[^>]*>/, (open) => open + chosen)
      )
    );
  }
  return changed
    ? result.zip.generateAsync({ type: "uint8array", compression: "DEFLATE" })
    : merged;
}
