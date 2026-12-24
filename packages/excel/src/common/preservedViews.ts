/**
 * Views and filters of a preserved workbook.
 *
 * mergeXlsxEdits merges what ts-xlsx models. It reads neither split panes,
 * selections and headings nor every kind of filter, so those elements are
 * merged here as they are written: the source's own when the editor left
 * them alone, else the edited ones.
 */
import { readXlsxSource } from "@lofcz/ts-xlsx/xlsx";
import JSZip from "jszip";
import {
  escapeXmlAttr,
  findElement,
  insertWorksheetElement,
  PKG_REL_NS,
  setTagAttr,
  tagAttr,
} from "../ToExcel/xlsxParts";
import { decodeXmlEntities, xmlTags } from "../ToFortuneSheet/xmlScan";
import {
  addDifferentialFormats,
  adoptFilterFormats,
  differentialFormats,
  filterWithFormats,
} from "./colorFilter";
import { mergeNoteShapes } from "./noteBoxes";
import {
  internalRelationships,
  readRelationships,
  relsPathFor,
} from "./relationships";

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

/** The source, opened by the reader that already made sense of it. */
function sourcePackage(bytes: Uint8Array) {
  const zip = new JSZip();
  Object.entries(readXlsxSource(bytes).files).forEach(([path, content]) =>
    zip.file(path, content)
  );
  return openPackage(zip);
}

export async function openPackage(zip: JSZip): Promise<Package> {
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

/** Differential formats, which colour filters name by their index. */
type FilterFormats = {
  baseline: string[];
  edited: string[];
  /** Those of the result; the formats of edited filters are added. */
  result: string[];
};

/** The element of the source when the edit left it alone, else the edited. */
function mergedElement(
  name: string,
  source: string | null,
  baseline: string | null,
  edited: string,
  formats: FilterFormats
) {
  const find = (xml: string) => findElement(xml, name)?.text ?? "";
  const next = find(edited);
  if (
    source == null ||
    baseline == null ||
    filterWithFormats(find(baseline), formats.baseline) !==
      filterWithFormats(next, formats.edited)
  )
    return adoptFilterFormats(next, formats.edited, formats.result);
  const original = find(source);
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

type Save = (path: string, xml: string, next: string) => void;

/**
 * Drawings of the source as mergeXlsxEdits hands them on: the anchor of a
 * chart sheet has its position twice, and links of shapes to places in the
 * workbook are without their relationship.
 */
async function repairDrawings(source: JSZip, result: JSZip, save: Save) {
  await Promise.all(
    result.file(/^xl\/drawings\/[^/]+\.xml$/).map(async ({ name }) => {
      const xml = (await text(result, name)) ?? "";
      save(
        name,
        xml,
        xml.replace(
          /(<(\w+:)?pos\b[^>]*\/>\s*<(?:\w+:)?ext\b[^>]*\/>)\s*<\2pos\b[^>]*\/>/g,
          "$1"
        )
      );
      const path = relsPathFor(name);
      const rels = (await text(result, path)) ?? "";
      const known = new Set(readRelationships(rels).map(({ id }) => id));
      const used = new Set(
        Array.from(xml.matchAll(/\sr:\w+="([^"]+)"/g), ([, id]) => id)
      );
      const missing = xmlTags(
        (await text(source, path)) ?? "",
        "Relationship"
      ).filter(
        ({ attrs }) =>
          used.has(attrs.Id) &&
          !known.has(attrs.Id) &&
          /\/hyperlink$/.test(attrs.Type ?? "")
      );
      if (missing.length === 0) return;
      const elements = missing.map(
        ({ attrs }) =>
          `<Relationship${Object.entries(attrs)
            .map(([key, value]) => ` ${key}="${escapeXmlAttr(value)}"`)
            .join("")}/>`
      );
      const base =
        rels || `<Relationships xmlns="${PKG_REL_NS}"></Relationships>`;
      save(
        path,
        rels,
        base
          .replace(
            /<Relationships\b([^>]*)\/>\s*$/,
            "<Relationships$1></Relationships>"
          )
          .replace(/<\/Relationships>/, (end) => elements.join("") + end)
      );
    })
  );
}

/** Declares the prefixes of extensions the source's styles were kept with. */
async function repairStyles(source: JSZip, result: JSZip, save: Save) {
  const path = "xl/styles.xml";
  const xml = await text(result, path);
  const root = xml && /<styleSheet\b[^>]*>/.exec(xml)?.[0];
  const original = await text(source, path);
  if (!xml || !root || !original) return;
  const declarations = new Map(
    Array.from(
      original.matchAll(/\sxmlns:([\w.-]+)="[^"]*"/g),
      ([declaration, prefix]) => [prefix, declaration]
    )
  );
  const missing = Array.from(declarations, ([prefix, declaration]) => ({
    prefix,
    declaration,
  })).filter(
    ({ prefix }) =>
      !xml.includes(`xmlns:${prefix}=`) &&
      new RegExp(`[<\\s]${prefix}:`).test(xml)
  );
  if (missing.length === 0) return;
  const names = missing.map(({ prefix }) => prefix).join(" ");
  const ignorable = /\smc:Ignorable="([^"]*)"/;
  let open = root;
  if (/xmlns:mc=/.test(open)) {
    open = ignorable.test(open)
      ? open.replace(ignorable, ` mc:Ignorable="$1 ${names}"`)
      : open;
  } else if (!missing.some(({ prefix }) => prefix === "mc")) {
    open = open.replace(
      /\/?>$/,
      (end) => ` xmlns:mc="${NS_MC}" mc:Ignorable="${names}"${end}`
    );
  }
  open = open.replace(
    /\/?>$/,
    (end) => missing.map(({ declaration }) => declaration).join("") + end
  );
  save(
    path,
    xml,
    xml.replace(root, () => open)
  );
}

const NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";

export async function mergeViewsAndFilters(
  source: Uint8Array,
  baseline: Uint8Array,
  edited: Uint8Array,
  merged: Uint8Array,
  mapping: SheetMapping[]
): Promise<Uint8Array> {
  const [from, before, after, result] = await Promise.all([
    sourcePackage(source),
    ...[baseline, edited, merged].map(async (bytes) =>
      openPackage(await JSZip.loadAsync(bytes))
    ),
  ]);
  let changed = false;
  const save = (path: string, xml: string, next: string) => {
    if (next === xml) return;
    changed = true;
    result.zip.file(path, next, { date: result.zip.file(path)?.date });
  };

  const styles = "xl/styles.xml";
  const [baselineFormats, editedFormats, resultFormats] = (
    await Promise.all(
      [before, after, result].map(({ zip }) => text(zip, styles))
    )
  ).map(differentialFormats);
  const formats: FilterFormats = {
    baseline: baselineFormats,
    edited: editedFormats,
    result: [...resultFormats],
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
    ["sheetViews", "autoFilter", "ignoredErrors"].forEach((element) => {
      // written with a prefix, it is not where it is looked for here
      if (new RegExp(`<[\\w.-]+:${element}\\b`).test(xml)) return;
      const chosen = mergedElement(element, original, base, next, formats);
      if (chosen != null)
        out = replaceElement(out, element, chosen, (part) =>
          insertWorksheetElement(part, element, chosen)
        );
    });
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
      next,
      formats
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
  const added = formats.result.slice(resultFormats.length);
  const xml = added.length ? await text(result.zip, styles) : null;
  if (xml) save(styles, xml, addDifferentialFormats(xml, added));
  await repairDrawings(from.zip, result.zip, save);
  await repairStyles(from.zip, result.zip, save);
  return changed
    ? result.zip.generateAsync({ type: "uint8array", compression: "DEFLATE" })
    : merged;
}
