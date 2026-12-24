/**
 * xlsx -> sparklines: reads the worksheet's `x14:sparklineGroups`
 * extension (Excel 2010+) into `sheet.sparklineGroups`, with every option
 * (type, markers, colours, axis, empty/hidden cells, date axis).
 */
import {
  DEFAULT_SPARKLINE_COLORS,
  generateSparklineGroupId,
} from "@lofcz/tinysheet-core";
import type { SheetImportContext } from "./importFeatures";
import { Element, getColor, IStyleCollections } from "./ReadXml";
import {
  elementSpans,
  isXmlTrue,
  xmlElement,
  xmlElements,
  xmlTags,
  xmlText,
} from "./xmlScan";

const COLOR_KEYS: Record<string, string> = {
  Series: "series",
  Negative: "negative",
  Axis: "axis",
  Markers: "markers",
  First: "first",
  Last: "last",
  High: "high",
  Low: "low",
};

const COLOR_TAGS = Object.keys(COLOR_KEYS)
  .map((key) => `color${key}`)
  .join("|");

function columnIndex(letters: string) {
  let n = 0;
  const s = letters.toUpperCase();
  for (let i = 0; i < s.length; i += 1) n = n * 26 + (s.charCodeAt(i) - 64);
  return n - 1;
}

/** First cell of an sqref ("F2", "F2:F9 H1") as 0-based (r, c). */
function sqrefCell(sqref: string) {
  const m = /\$?([A-Za-z]{1,3})\$?(\d+)/.exec(sqref);
  if (!m) return null;
  const cell = { r: parseInt(m[2], 10) - 1, c: columnIndex(m[1]) };
  return cell.r >= 0 && cell.r < 1048576 && cell.c < 16384 ? cell : null;
}

export type SparklineColorResolver = (
  attrs: Record<string, string>
) => string | undefined;

/** Parse the `x14:sparklineGroups` of a worksheet XML. */
export function parseSparklineGroups(
  sheetXml: string,
  resolveColor: SparklineColorResolver = (a) =>
    a.rgb ? `#${a.rgb.slice(-6)}` : undefined
): any[] {
  if (!sheetXml || sheetXml.indexOf("sparklineGroup") < 0) return [];
  const groups: any[] = [];
  xmlElements(sheetXml, "sparklineGroup").forEach(({ attrs: a, inner }) => {
    const sparklines: any[] = [];
    xmlElements(
      xmlElement(inner, "sparklines")?.inner ?? "",
      "sparkline"
    ).forEach((item) => {
      const cell = sqrefCell(xmlText(item.inner, "sqref") ?? "");
      if (cell) {
        sparklines.push({
          ...cell,
          f: (xmlText(item.inner, "f") ?? "").trim(),
        });
      }
    });
    if (sparklines.length > 0) {
      const colors: Record<string, string> = {
        ...DEFAULT_SPARKLINE_COLORS,
      };
      xmlTags(inner, COLOR_TAGS).forEach(({ name, attrs }) => {
        const color = resolveColor(attrs);
        if (color) colors[COLOR_KEYS[name.slice("color".length)]] = color;
      });
      let type = "line";
      if (a.type === "column") type = "column";
      else if (a.type === "stacked") type = "winloss";
      const group: any = {
        id: generateSparklineGroupId(),
        type,
        sparklines,
        colors,
        // the schema default is "zero"; Excel writes "gap" explicitly
        displayEmptyCellsAs: ["gap", "zero", "span"].includes(
          a.displayEmptyCellsAs
        )
          ? a.displayEmptyCellsAs
          : "zero",
      };
      (
        [
          "markers",
          "high",
          "low",
          "first",
          "last",
          "negative",
          "displayXAxis",
          "displayHidden",
          "rightToLeft",
        ] as const
      ).forEach((k) => {
        if (isXmlTrue(a[k])) group[k] = true;
      });
      (["minAxisType", "maxAxisType"] as const).forEach((k) => {
        if (a[k] === "group" || a[k] === "custom") group[k] = a[k];
      });
      if (a.manualMin != null && Number.isFinite(Number(a.manualMin))) {
        group.manualMin = Number(a.manualMin);
      }
      if (a.manualMax != null && Number.isFinite(Number(a.manualMax))) {
        group.manualMax = Number(a.manualMax);
      }
      if (a.lineWeight != null && Number.isFinite(Number(a.lineWeight))) {
        const w = Number(a.lineWeight);
        if (w !== 0.75) group.lineWeight = w;
      }
      if (isXmlTrue(a.dateAxis)) {
        // the group's own `<xm:f>`: outside `<x14:sparklines>`
        const [list] = elementSpans(inner, "sparklines", { first: true });
        const dates = xmlText(
          inner.slice(0, list.start) + inner.slice(list.end),
          "f"
        );
        if (dates) group.dateAxis = dates.trim();
      }
      groups.push(group);
    }
  });
  return groups;
}

function styleColorResolver(styles: IStyleCollections): SparklineColorResolver {
  return (attrs) => {
    if (!attrs.rgb && !attrs.theme && !attrs.indexed) return undefined;
    const text = Object.keys(attrs)
      .map((k) => `${k}="${attrs[k]}"`)
      .join(" ");
    const c = getColor(new Element(`<color ${text}/>`), styles, "b");
    return typeof c === "string" && /^#[0-9a-f]{6}$/i.test(c) ? c : undefined;
  };
}

/** Sheet import feature: `x14:sparklineGroups` -> `sheet.sparklineGroups`. */
export function readSparklines(ctx: SheetImportContext) {
  const xml = ctx.files[ctx.sheetFile];
  if (!xml) return;
  const groups = parseSparklineGroups(xml, styleColorResolver(ctx.styles));
  if (groups.length > 0) (ctx.sheet as any).sparklineGroups = groups;
}
