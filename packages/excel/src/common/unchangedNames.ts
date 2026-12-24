/**
 * Workbooks with thousands of defined names (old financial models collect
 * them). ts-xlsx compares every name it writes with all others, so the ones
 * nobody edited are kept out of the merge and put back afterwards.
 */
import JSZip from "jszip";
import { formulaParser } from "../ToExcel/writableFormula";
import { setTagAttr, tagAttr } from "../ToExcel/xlsxParts";
import { decodeXmlEntities } from "../ToFortuneSheet/xmlScan";
import { isPlainDefinition } from "./definedNames";
import type { SheetMapping } from "./preservedViews";

/** Fewer names merge in no time. */
const MANY_NAMES = 1000;

const WORKBOOK = "xl/workbook.xml";
const NAME_ELEMENT = /<definedName\b([^>]*)>([^<]*)<\/definedName>/g;

type Packages = {
  source: Uint8Array;
  baseline: Uint8Array;
  edited: Uint8Array;
};

const lower = (name: string | undefined) => (name ?? "").toLowerCase();

/** Names of the sheets, in order. */
const sheetNames = (xml: string) =>
  Array.from(xml.matchAll(/<sheet\b[^>]*>/g), ([tag]) =>
    decodeXmlEntities(tagAttr(tag, "name") ?? "")
  );

/**
 * The names of a workbook part by name and scope. `originalOf` gives the
 * name a sheet of this part has in the source.
 */
function nameElements(
  xml: string,
  originalOf: (sheet: string) => string | undefined
) {
  const sheets = sheetNames(xml);
  const out = new Map<string, { element: string; plain: string | null }>();
  Array.from(xml.matchAll(NAME_ELEMENT)).forEach(([element, attrs, text]) => {
    const name = decodeXmlEntities(tagAttr(attrs, "name") ?? "");
    const index = tagAttr(attrs, "localSheetId");
    const scope = index == null ? "" : originalOf(sheets[Number(index)] ?? "");
    if (!name || scope === undefined || /^_xlnm\./i.test(name)) return;
    out.set(`${name.toUpperCase()}|${lower(scope)}`, {
      element,
      plain:
        isPlainDefinition(decodeXmlEntities(text)) &&
        // a name hiding a function changes how formulas using it are written
        !formulaParser().getFunction(name)
          ? `${text}|${tagAttr(attrs, "comment")}|${tagAttr(attrs, "hidden")}`
          : null,
    });
  });
  return out;
}

async function openWorkbook(bytes: Uint8Array) {
  const zip = await JSZip.loadAsync(bytes);
  return { zip, xml: (await zip.file(WORKBOOK)?.async("string")) ?? "" };
}

/**
 * The packages without the names that are the same in `baseline` and
 * `edited`, and how to put them back into the merged one; null when there
 * are too few to bother.
 */
export async function withoutUnchangedNames(
  { source, baseline, edited }: Packages,
  mapping: SheetMapping[]
) {
  const after = await openWorkbook(edited);
  if ((after.xml.match(/<definedName\b/g)?.length ?? 0) <= MANY_NAMES)
    return null;
  let from: Awaited<ReturnType<typeof openWorkbook>>;
  try {
    from = await openWorkbook(source);
  } catch {
    // a damaged container is left to the reader of the merge
    return null;
  }
  const before = await openWorkbook(baseline);
  const original = (key: "name" | "baselineName") => {
    const names = new Map(
      mapping.map((sheet) => [lower(sheet[key]), sheet.originalName])
    );
    return (sheet: string) => names.get(lower(sheet));
  };
  const kept = nameElements(from.xml, (sheet) => sheet);
  const old = nameElements(before.xml, original("baselineName"));
  const unchanged = new Set<string>();
  const current = nameElements(after.xml, original("name"));
  current.forEach(({ plain }, key) => {
    if (plain && kept.get(key)?.plain && old.get(key)?.plain === plain)
      unchanged.add(key);
  });
  if (unchanged.size === 0) return null;

  const strip = async (
    { zip, xml }: { zip: JSZip; xml: string },
    names: ReturnType<typeof nameElements>
  ) => {
    const elements = new Set(
      Array.from(unchanged, (key) => names.get(key)!.element)
    );
    zip.file(
      WORKBOOK,
      xml
        .replace(NAME_ELEMENT, (element) =>
          elements.has(element) ? "" : element
        )
        .replace(/<definedNames>\s*<\/definedNames>/, "")
    );
    return zip.generateAsync({ type: "uint8array" });
  };
  const [sourceLeft, baselineLeft, editedLeft] = await Promise.all([
    strip(from, kept),
    strip(before, old),
    strip(after, current),
  ]);

  const restore = async (merged: Uint8Array) => {
    const { zip, xml } = await openWorkbook(merged);
    const position = new Map(
      sheetNames(xml).map((name, i) => [
        lower(mapping.find((sheet) => sheet.name === name)?.originalName),
        i,
      ])
    );
    const elements = Array.from(unchanged, (key) => {
      const { element } = kept.get(key)!;
      const scope = key.slice(key.lastIndexOf("|") + 1);
      return scope === ""
        ? element
        : element.replace(/^<[^>]*>/, (tag) =>
            setTagAttr(tag, "localSheetId", String(position.get(scope)))
          );
    }).join("");
    const end = xml.indexOf("</definedNames>");
    zip.file(
      WORKBOOK,
      end >= 0
        ? xml.slice(0, end) + elements + xml.slice(end)
        : xml.replace(
            /<\/externalReferences>|<\/functionGroups>|<functionGroups\b[^>]*\/>|<\/sheets>/g,
            (tag, at: number) =>
              /<(?:externalReferences|functionGroups)\b/.test(xml.slice(at))
                ? tag
                : `${tag}<definedNames>${elements}</definedNames>`
          )
    );
    return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
  };
  return {
    source: sourceLeft,
    baseline: baselineLeft,
    edited: editedLeft,
    restore,
  };
}
