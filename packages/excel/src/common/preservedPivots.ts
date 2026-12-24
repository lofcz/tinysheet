/**
 * PivotTables of a preserved workbook.
 *
 * mergeXlsxEdits keeps the PivotTable parts of the source as they are. Reports
 * the editor left alone stay so, with everything TinySheet doesn't model;
 * the parts of changed and new reports are the edited ones, and those of
 * deleted reports go, with the caches no other report uses.
 */
import type { Sheet } from "@lofcz/tinysheet-core";
import JSZip from "jszip";
import {
  addContentTypeOverride,
  addRelationship,
  escapeXmlAttr,
  relativeTarget,
} from "../ToExcel/xlsxParts";
import { xmlTags } from "../ToFortuneSheet/xmlScan";
import { numFmtDefault } from "./constant";
import {
  CT_CACHE_DEF,
  CT_CACHE_RECORDS,
  CT_PIVOT_TABLE,
  formatRegistry,
  parsePivotTableXml,
  REL_CACHE_DEF,
  REL_CACHE_RECORDS,
  REL_PIVOT_TABLE,
  SLICER_CACHES,
  withPivotCaches,
} from "./pivotTables";
import {
  forgetSheets,
  moveSlicers,
  type ReportParts,
  slicerIdOf,
} from "./preservedSlicers";
import { openPackage, type SheetMapping } from "./preservedViews";
import { internalRelationships, relsPathFor } from "./relationships";

type Package = Awaited<ReturnType<typeof openPackage>>;

const WORKBOOK = "xl/workbook.xml";
const TYPES = "[Content_Types].xml";

type Report = ReportParts & {
  path: string;
  /** What the parts say, to tell changed reports. */
  model: string;
};

const read = async (zip: JSZip, path: string) =>
  (await zip.file(path)?.async("string")) ?? "";

/** The parts of a content type, wherever the writer put them. */
const partsOfType = async (zip: JSZip, type: string) =>
  xmlTags(await read(zip, TYPES), "Override")
    .filter(({ attrs }) => attrs.ContentType === type && attrs.PartName)
    .map(({ attrs }) => attrs.PartName.slice(1));

async function related(zip: JSZip, part: string, type: string) {
  const rels = relsPathFor(part);
  return internalRelationships({ [rels]: await read(zip, rels) }, part).filter(
    (rel) => rel.type.endsWith(type.slice(type.lastIndexOf("/")))
  );
}

/** Codes of the number formats of a workbook, by id. */
const formatCodes = (styles: string) =>
  new Map(
    xmlTags(styles, "numFmt").map(({ attrs }) => [
      attrs.numFmtId,
      attrs.formatCode ?? "",
    ])
  );

/** The reports of a worksheet part; sheetName names the source's sheets. */
async function reportsOf(
  { zip }: Package,
  sheet: string | undefined,
  sheetName: (name: string) => string = (name) => name
): Promise<Report[]> {
  if (!sheet) return [];
  const formats = formatCodes(await read(zip, "xl/styles.xml"));
  const tables = await related(zip, sheet, REL_PIVOT_TABLE);
  const reports = await Promise.all(
    tables.map(async ({ target }) => {
      const table = await read(zip, target);
      const [cache] = await related(zip, target, REL_CACHE_DEF);
      if (!table || !cache) return null;
      const definition = await read(zip, cache.target);
      const [records] = await related(zip, cache.target, REL_CACHE_RECORDS);
      const pivot = parsePivotTableXml(
        table,
        definition,
        (name) => sheetName(name ?? "").toLowerCase(),
        "",
        (id) => formats.get(id) ?? numFmtDefault[id]
      );
      return (
        pivot && {
          name: pivot.name,
          path: target,
          table,
          definition,
          records: records ? await read(zip, records.target) : "",
          model: JSON.stringify(pivot),
        }
      );
    })
  );
  return reports.filter((report): report is Report => report != null);
}

/** The reports of both lists that belong together: by name, else by place. */
function pairs(before: Report[], after: Report[]) {
  const left = [...before];
  const found = new Map<Report, Report>();
  const same = (a: string, b: string) => a.toLowerCase() === b.toLowerCase();
  after.forEach((report) => {
    const at = left.findIndex((x) => same(x.name, report.name));
    if (at >= 0) found.set(report, left.splice(at, 1)[0]);
  });
  after.forEach((report) => {
    if (!found.has(report) && left.length) found.set(report, left.shift()!);
  });
  return { found, gone: left };
}

/** Changes the PivotTable parts of the merged package. */
function partWriter(zip: JSZip, editedStyles: string, styles: string) {
  const registry = formatRegistry(styles);
  const codes = formatCodes(editedStyles);
  // number formats have other ids in the merged workbook
  const withFormats = (xml: string) =>
    xml.replace(/ numFmtId="(\d+)"/g, (attribute, id: string) => {
      const code = codes.get(id);
      return code == null
        ? attribute
        : ` numFmtId="${registry.formatId(code)}"`;
    });
  const free = (path: (n: number) => string) => {
    let n = 1;
    while (zip.file(path(n))) n += 1;
    return path(n);
  };
  const addType = async (path: string, type: string) =>
    zip.file(TYPES, addContentTypeOverride(await read(zip, TYPES), path, type));
  const link = async (from: string, type: string, to: string) => {
    const rels = relsPathFor(from);
    const added = addRelationship(
      (await read(zip, rels)) || null,
      type,
      relativeTarget(from, to)
    );
    zip.file(rels, added.xml);
    return added.id;
  };

  return {
    styles: registry.xml,
    /** Writes a report to its part, or to a new one of the sheet. */
    async write(report: ReportParts, sheet: string, path?: string) {
      const table = path ?? free((n) => `xl/pivotTables/pivotTable${n}.xml`);
      const cache = free((n) => `xl/pivotCache/pivotCacheDefinition${n}.xml`);
      zip.file(cache, withFormats(report.definition));
      await addType(cache, CT_CACHE_DEF);
      const records = free((n) => `xl/pivotCache/pivotCacheRecords${n}.xml`);
      zip.file(records, report.records);
      await addType(records, CT_CACHE_RECORDS);
      // the r:id="rId1" of the definition
      await link(cache, REL_CACHE_RECORDS, records);

      const workbook = await read(zip, WORKBOOK);
      const ids = xmlTags(workbook, "pivotCache").map(({ attrs }) =>
        Number(attrs.cacheId)
      );
      const cacheId = Math.max(0, ...ids) + 1;
      const rid = await link(WORKBOOK, REL_CACHE_DEF, cache);
      zip.file(
        WORKBOOK,
        withPivotCaches(workbook, [
          `<pivotCache cacheId="${cacheId}" r:id="${rid}"/>`,
        ])
      );

      zip.remove(relsPathFor(table));
      zip.file(
        table,
        withFormats(report.table).replace(
          / cacheId="\d+"/,
          ` cacheId="${cacheId}"`
        )
      );
      await link(table, REL_CACHE_DEF, cache);
      if (!path) {
        await addType(table, CT_PIVOT_TABLE);
        await link(sheet, REL_PIVOT_TABLE, table);
      }
    },
    /** Removes a part and what names it; the id of its relationship. */
    async remove(path: string, from: string) {
      zip.remove(path);
      zip.remove(relsPathFor(path));
      const types = await read(zip, TYPES);
      zip.file(
        TYPES,
        types.replace(/<Override\b[^>]*>/g, (tag) =>
          tag.includes(`PartName="/${path}"`) ? "" : tag
        )
      );
      const rels = relsPathFor(from);
      const xml = await read(zip, rels);
      const gone = internalRelationships({ [rels]: xml }, from).find(
        (rel) => rel.target === path
      );
      if (!gone) return null;
      zip.file(
        rels,
        xml.replace(/<Relationship\b[^>]*>/g, (tag) =>
          tag.includes(` Id="${gone.id}"`) ? "" : tag
        )
      );
      return gone.id;
    },
  };
}

/** Removes the caches no report or slicer of the workbook reads. */
async function dropUnusedCaches(
  zip: JSZip,
  remove: (path: string, from: string) => Promise<string | null>
) {
  const reports = await partsOfType(zip, CT_PIVOT_TABLE);
  const readBy = await Promise.all(
    reports.map((part) => related(zip, part, REL_CACHE_DEF))
  );
  const used = new Set(readBy.flat().map(({ target }) => target));
  // those of copied sheets aren't listed in the workbook
  const caches = await partsOfType(zip, CT_CACHE_DEF);
  const slicers = await Promise.all(
    zip.file(SLICER_CACHES).map((part) => part.async("string"))
  );
  const sliced = new Set(
    slicers.flatMap((xml) =>
      xmlTags(xml, "tabular|state").map(({ attrs }) => attrs.pivotCacheId)
    )
  );
  /* eslint-disable no-await-in-loop */
  for (const target of caches.filter((cache) => !used.has(cache))) {
    const id = slicerIdOf(await read(zip, target));
    if (id != null && sliced.has(id)) continue;
    for (const part of await related(zip, target, REL_CACHE_RECORDS)) {
      await remove(part.target, target);
    }
    const rid = await remove(target, WORKBOOK);
    const workbook = await read(zip, WORKBOOK);
    zip.file(
      WORKBOOK,
      workbook
        .replace(/<pivotCache\b[^>]*>/g, (tag) =>
          tag.includes(`:id="${rid}"`) ? "" : tag
        )
        .replace(/<pivotCaches[^>]*>\s*<\/pivotCaches>/, "")
    );
  }
  /* eslint-enable no-await-in-loop */
}

/** Leads the caches to renamed sheets. */
async function renameSources(zip: JSZip, mapping: SheetMapping[]) {
  const names = new Map(
    mapping
      .filter((x) => x.originalName && x.originalName !== x.name)
      .map((x) => [x.originalName!.toLowerCase(), x.name])
  );
  if (!names.size) return false;
  const changes = await Promise.all(
    (await partsOfType(zip, CT_CACHE_DEF)).map(async (part) => {
      const xml = await read(zip, part);
      const next = xml.replace(
        /<(?:\w+:)?(?:worksheetSource|rangeSet)\b[^>]*>/g,
        (tag) => {
          const { attrs } = xmlTags(tag, "worksheetSource|rangeSet")[0];
          // with a relationship it is a sheet of another workbook
          const outside = Object.keys(attrs).some((x) => /^r:id$/.test(x));
          const name = !outside && names.get(attrs.sheet?.toLowerCase());
          return name
            ? tag.replace(
                / sheet=("[^"]*"|'[^']*')/,
                () => ` sheet="${escapeXmlAttr(name)}"`
              )
            : tag;
        }
      );
      if (next !== xml) zip.file(part, next);
      return next !== xml;
    })
  );
  return changes.includes(true);
}

export async function mergePivotTables(
  baseline: Uint8Array,
  edited: Uint8Array,
  merged: Uint8Array,
  mapping: SheetMapping[],
  sheets: Sheet[]
): Promise<Uint8Array> {
  const [before, after] = await Promise.all(
    [baseline, edited].map(async (bytes) =>
      openPackage(await JSZip.loadAsync(bytes))
    )
  );
  const reports = await Promise.all(
    [before, after].map(({ zip: written }) =>
      partsOfType(written, CT_PIVOT_TABLE)
    )
  );
  if (!reports.flat().length) return merged;
  const result = await openPackage(await JSZip.loadAsync(merged));
  const { zip } = result;
  const writer = partWriter(
    zip,
    await read(after.zip, "xl/styles.xml"),
    await read(zip, "xl/styles.xml")
  );
  // the sheets of the sources are told by the names they had
  const oldName = new Map(
    mapping.map((x) => [x.name.toLowerCase(), x.baselineName ?? x.name])
  );
  const tabIds = new Map(
    xmlTags(await read(zip, WORKBOOK), "sheet").map(({ attrs }) => [
      attrs.name?.toLowerCase(),
      attrs.sheetId,
    ])
  );
  let changed = false;
  /* eslint-disable no-await-in-loop */
  for (const { name, baselineName } of mapping) {
    const part = result.sheets.get(name.toLowerCase());
    if (part) {
      const own = await reportsOf(
        before,
        before.sheets.get(baselineName?.toLowerCase() ?? "")
      );
      const now = await reportsOf(
        after,
        after.sheets.get(name.toLowerCase()),
        (x) => oldName.get(x.toLowerCase()) ?? x
      );
      const kept = await reportsOf(result, part);
      const originalOf = (report: Report | undefined) =>
        kept.find((x) => x.name.toLowerCase() === report?.name.toLowerCase());
      const tabId = tabIds.get(name.toLowerCase()) ?? "";
      const { found, gone } = pairs(own, now);
      for (const report of now) {
        const base = found.get(report);
        const original = originalOf(base);
        // a new sheet has parts of its reports, with ids of another workbook
        const copied = base ? undefined : originalOf(report);
        if (copied) await writer.remove(copied.path, part);
        if (!original || base?.model !== report.model) {
          const parts = original
            ? await moveSlicers(zip, tabId, original, report)
            : report;
          await writer.write(parts ?? report, part, original?.path);
          changed = true;
        }
      }
      // a report that can't be described any more keeps its parts
      const still = new Set(
        sheets
          .find((x) => x.name === name)
          ?.pivotTables?.map((x) => x.name.toLowerCase())
      );
      for (const report of gone) {
        const original = originalOf(report);
        if (original && !still.has(report.name.toLowerCase())) {
          await moveSlicers(zip, tabId, original);
          await writer.remove(original.path, part);
          changed = true;
        }
      }
    }
  }
  /* eslint-enable no-await-in-loop */
  // reports of deleted sheets
  const left = new Set(mapping.map((x) => x.baselineName?.toLowerCase()));
  const lost = [...before.sheets].filter(([name]) => !left.has(name));
  for (const [, part] of lost) {
    // eslint-disable-next-line no-await-in-loop
    if ((await related(before.zip, part, REL_PIVOT_TABLE)).length) {
      changed = true;
    }
  }
  if (await renameSources(zip, mapping)) changed = true;
  if (!changed) return merged;
  await forgetSheets(zip, new Set(tabIds.values()));
  await dropUnusedCaches(zip, writer.remove);
  zip.file("xl/styles.xml", writer.styles());
  return zip.generateAsync({
    type: "uint8array",
    compression: "DEFLATE",
    mimeType:
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
}
