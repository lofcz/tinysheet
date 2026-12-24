/**
 * Slicers and timelines of a preserved workbook, when a PivotTable they
 * filter was changed: they name the report, its cache and the items of the
 * cache, and all three are others now.
 */
import type JSZip from "jszip";
import { escapeXmlAttr, findElement } from "../ToExcel/xlsxParts";
import {
  xmlElement,
  xmlElements,
  xmlTag,
  xmlTags,
} from "../ToFortuneSheet/xmlScan";
import { SLICER_CACHES, SLICER_ROOTS } from "./pivotTables";

const EXT_CACHE = "{725AE2AE-9491-48be-B2B4-4EB974FC3084}";
const NS_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";

/** Id slicers know a cache by. */
export const slicerIdOf = (definition: string) =>
  xmlTags(definition, "pivotCacheDefinition").find(
    ({ attrs }) => attrs.pivotCacheId != null
  )?.attrs.pivotCacheId;

const read = async (zip: JSZip, path: string) =>
  (await zip.file(path)?.async("string")) ?? "";

/** The items of a field of a cache, as "s:north". */
function itemsOf(definition: string, name: string) {
  const fields = xmlElements(definition, "cacheField");
  const index = fields.findIndex(
    (f) => f.attrs.name.toLowerCase() === name.toLowerCase()
  );
  const inner = fields[index]?.inner ?? "";
  const list =
    xmlElement(inner, "groupItems") ?? xmlElement(inner, "sharedItems");
  return {
    index,
    keys: xmlTags(list?.inner ?? "", "s|n|b|d|m|e").map(
      ({ name: tag, attrs }) => `${tag}:${attrs.v ?? ""}`.toLowerCase()
    ),
  };
}

/** The items of a field, listed in the cache when its records hold values. */
function listItems(report: ReportParts, field: number) {
  const fields = report.definition.match(
    /<cacheField\b[^>]*\/>|<cacheField\b[\s\S]*?<\/cacheField>/g
  )!;
  const values = new Map<string, number>();
  const records = report.records.replace(/<r>([\s\S]*?)<\/r>/g, (_row, row) => {
    const cells: string[] = row.match(/<[^>]*>/g) ?? [];
    const cell = cells[field];
    if (!values.has(cell)) values.set(cell, values.size);
    cells[field] = `<x v="${values.get(cell)}"/>`;
    return `<r>${cells.join("")}</r>`;
  });
  const listed = fields[field].replace(
    /<sharedItems([^>]*)\/>/,
    (_tag, attrs: string) =>
      `<sharedItems${attrs} count="${values.size}">${[...values.keys()].join("")}</sharedItems>`
  );
  if (listed === fields[field]) return report;
  return {
    ...report,
    records,
    definition: report.definition.replace(fields[field], () => listed),
  };
}

/** Lists the items of a field in the report, which slicers need. */
function listTableItems(table: string, field: number, count: number) {
  let at = -1;
  return table.replace(
    /<pivotField\b[^>]*\/>|<pivotField\b[\s\S]*?<\/pivotField>/g,
    (element) => {
      at += 1;
      if (at !== field || /<items\b/.test(element)) return element;
      const open = /^<pivotField\b[^>]*>/.exec(element)![0];
      const total = /defaultSubtotal="0"/.test(open)
        ? ""
        : '<item t="default"/>';
      const items = Array.from(
        { length: count },
        (_x, i) => `<item x="${i}"/>`
      );
      const list = `<items count="${count + (total ? 1 : 0)}">${items.join("")}${total}</items>`;
      return open.endsWith("/>")
        ? `${open.slice(0, -2)}>${list}</pivotField>`
        : open + list + element.slice(open.length);
    }
  );
}

/** The items a report shows of a field; undefined: it doesn't say. */
function shownItems(table: string, field: number) {
  const inner = xmlElements(table, "pivotField")[field]?.inner ?? "";
  const items = xmlTags(inner, "item").filter(({ attrs }) => attrs.x != null);
  if (!items.length) return undefined;
  const page = xmlTags(table, "pageField").find(
    ({ attrs }) => Number(attrs.fld) === field
  )?.attrs.item;
  return new Set(
    items
      .filter(({ attrs }, i) =>
        page == null ? attrs.h !== "1" : i === Number(page)
      )
      .map(({ attrs }) => Number(attrs.x))
  );
}

export type ReportParts = {
  name: string;
  table: string;
  definition: string;
  records: string;
};

/** The slicers' items in the terms of a changed report. */
function slicerItems(
  xml: string,
  before: string[],
  keys: string[],
  shown?: Set<number>
) {
  const items = findElement(xml, "items");
  if (!items) return xml;
  const list: string[] = [];
  const seen = new Set<number>();
  const add = (x: number, selected: boolean, noData: boolean) => {
    seen.add(x);
    const s = (shown ? shown.has(x) : selected) ? ' s="1"' : "";
    list.push(`<i x="${x}"${s}${noData ? ' nd="1"' : ""}/>`);
  };
  xmlTags(items.text, "i").forEach(({ attrs }) => {
    const x = keys.indexOf(before[Number(attrs.x)]);
    if (x >= 0 && !seen.has(x)) add(x, attrs.s === "1", attrs.nd === "1");
  });
  keys.forEach((_key, x) => {
    if (!seen.has(x)) add(x, true, false);
  });
  return (
    xml.slice(0, items.start) +
    `<items count="${list.length}">${list.join("")}</items>` +
    xml.slice(items.end)
  );
}

/** The slicer without the reports `gone` tells. */
const withoutReports = (
  xml: string,
  gone: (attrs: Record<string, string>) => boolean
) =>
  xml
    .replace(/<(?:\w+:)?pivotTable\b[^>]*\/>/g, (tag) =>
      gone(xmlTag(tag, "pivotTable") ?? {}) ? "" : tag
    )
    .replace(/<((?:\w+:)?pivotTables)\b[^>]*>\s*<\/\1>/, "");

/** Slicers and timelines let go of the reports of deleted sheets. */
export async function forgetSheets(
  zip: JSZip,
  tabIds: Set<string | undefined>
) {
  await Promise.all(
    zip.file(SLICER_CACHES).map(async (part) => {
      const xml = await part.async("string");
      zip.file(
        part.name,
        withoutReports(xml, ({ tabId }) => !tabIds.has(tabId))
      );
    })
  );
}

/**
 * Leads the slicers and timelines of a report to its new parts, which may
 * have to say more for them. A slicer it shares with other reports, or by a
 * field it no longer has, lets go of it, as those of a removed report do.
 */
export async function moveSlicers(
  zip: JSZip,
  tabId: string,
  before: ReportParts,
  after?: ReportParts
): Promise<ReportParts | undefined> {
  const same = (a = "", b = "") => a.toLowerCase() === b.toLowerCase();
  const isIt = (attrs: Record<string, string>) =>
    attrs.tabId === tabId && same(attrs.name, before.name);
  let report = after;
  let cacheId: string | undefined;
  /* eslint-disable no-await-in-loop */
  for (const { name: path } of zip.file(SLICER_CACHES)) {
    let xml = await read(zip, path);
    const tables = xmlTags(xml, "pivotTable");
    if (!tables.some(({ attrs }) => isIt(attrs))) continue;
    const field = xmlTag(xml, SLICER_ROOTS)?.sourceName ?? "";
    let next = report && itemsOf(report.definition, field);
    if (report && next && next.index >= 0 && tables.length === 1) {
      if (/<items\b/.test(xml)) {
        if (!next.keys.length) {
          report = listItems(report, next.index);
          next = itemsOf(report.definition, field);
        }
        report.table = listTableItems(
          report.table,
          next.index,
          next.keys.length
        );
        xml = slicerItems(
          xml,
          itemsOf(before.definition, field).keys,
          next.keys,
          shownItems(report.table, next.index)
        );
      }
      if (cacheId == null) {
        const ids = await Promise.all(
          zip
            .file(/\/pivotCacheDefinition[^/]*\.xml$/)
            .map(async (part) => slicerIdOf(await part.async("string")))
        );
        cacheId = String(Math.max(0, ...ids.map((id) => Number(id ?? 0))) + 1);
      }
      const { name } = report;
      xml = xml
        .replace(/ pivotCacheId="[^"]*"/, ` pivotCacheId="${cacheId}"`)
        .replace(/<(?:\w+:)?pivotTable\b[^>]*>/, (tag) =>
          tag.replace(/ name="[^"]*"/, () => ` name="${escapeXmlAttr(name)}"`)
        );
    } else {
      xml = withoutReports(xml, isIt);
    }
    zip.file(path, xml);
  }
  /* eslint-enable no-await-in-loop */
  if (report && cacheId != null) {
    const ext = `<ext uri="${EXT_CACHE}" xmlns:x14="${NS_X14}"><x14:pivotCacheDefinition pivotCacheId="${cacheId}"/></ext>`;
    report.definition = report.definition.replace(
      /<\/pivotCacheDefinition>\s*$/,
      () => `<extLst>${ext}</extLst></pivotCacheDefinition>`
    );
  }
  return report;
}
