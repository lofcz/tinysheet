/**
 * Fill, outline, effects and text of chart elements (the Format tab):
 * c:spPr and c:txPr, or cx:spPr and cx:txPr of the Office 2016 charts.
 */
import type { ChartEffects, ChartElementFormat } from "@lofcz/tinysheet-core";
import { legacyShadowEffects } from "@lofcz/tinysheet-core";
import { colorIn, ThemeColors } from "../shapes/color";
import {
  effectsXml,
  readEffects,
  readTextDecor,
  textRunProps,
} from "./effectsXml";
import { child, findAll, XmlNode } from "./xml";

/** px at 96 dpi in EMU. */
const PIXEL = 9525;

const fillXml = (color: string, usual: string) => {
  const hex = color.replace("#", "").toUpperCase();
  return `<a:solidFill><a:srgbClr val="${
    /^[0-9A-F]{6}$/.test(hex) ? hex : usual
  }"/></a:solidFill>`;
};

/** Shape Effects of a format (the old shadow flag as Offset: Bottom Right). */
export function formatEffects(f: ChartElementFormat) {
  return f.effects ?? (f.shadow ? legacyShadowEffects() : undefined);
}

/** The shape properties of a format ("" when it has none). */
export function shapeProps(
  f: ChartElementFormat | undefined,
  prefix: "c" | "cx" = "c"
) {
  if (!f) return "";
  let inner = "";
  if (f.fill === null) inner += "<a:noFill/>";
  else if (f.fill) inner += fillXml(f.fill, "FFFFFF");
  if (f.line === null) inner += "<a:ln><a:noFill/></a:ln>";
  else if (f.line)
    inner += `<a:ln w="${Math.round(
      Math.min(2000, Math.max(0, f.lineWidth ?? 1)) * PIXEL
    )}">${fillXml(f.line, "000000")}</a:ln>`;
  inner += effectsXml(formatEffects(f));
  return inner ? `<${prefix}:spPr>${inner}</${prefix}:spPr>` : "";
}

/** Text properties of an element: fill, outline and Text Effects. */
export function textProps(
  f: ChartElementFormat | undefined,
  prefix: "c" | "cx" = "c"
) {
  const props = textRunProps(f);
  if (!props) return "";
  return `<${prefix}:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr>${props}</a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></${prefix}:txPr>`;
}

/**
 * A colour chosen for an element. The chrome Excel gives every chart (text
 * and background colours, the text ones lightened) is left to the chart
 * style.
 */
export function explicitColor(
  fill: XmlNode | undefined,
  theme: ThemeColors
): string | undefined {
  const scheme = child(fill, "schemeClr");
  const has = (name: string) => !!child(scheme, name);
  switch (scheme?.attrs.val) {
    case "bg1":
    case "lt1":
      if (!has("lumMod")) return undefined;
      break;
    case "tx1":
    case "dk1":
      if (has("lumMod") && has("lumOff")) return undefined;
      break;
    default:
  }
  return colorIn(fill, theme)?.color;
}

/** Text outline and Text Effects of text properties or a title's first run. */
function textDecor(node: XmlNode | undefined, theme: ThemeColors) {
  if (!node) return {};
  const props = [...findAll(node, "rPr"), ...findAll(node, "defRPr")];
  for (const p of props) {
    const decor = readTextDecor(p, theme);
    if (Object.keys(decor).length) return decor;
  }
  return {};
}

/** The text colour of text properties or a title's run, if any. */
function textColor(node: XmlNode | undefined, theme: ThemeColors) {
  if (!node) return undefined;
  // the first run / paragraph properties that give a colour
  const props = [...findAll(node, "rPr"), ...findAll(node, "defRPr")];
  for (const p of props) {
    const color = explicitColor(child(p, "solidFill"), theme);
    if (color) return color;
  }
  return undefined;
}

/** Fill, outline and effects of shape properties (undefined: none set). */
export function shapeFormat(spPr: XmlNode | undefined, theme: ThemeColors) {
  if (!spPr) return undefined;
  const out: {
    fill?: string | null;
    line?: string | null;
    lineWidth?: number;
    effects?: ChartEffects;
  } = {};
  const effects = readEffects(spPr, theme);
  if (effects) out.effects = effects;
  if (child(spPr, "noFill")) out.fill = null;
  else {
    const fill = explicitColor(child(spPr, "solidFill"), theme);
    if (fill) out.fill = fill;
  }
  if (child(spPr, "ln", "noFill")) out.line = null;
  else {
    const line = explicitColor(child(spPr, "ln", "solidFill"), theme);
    if (line) {
      out.line = line;
      const width = Number(child(spPr, "ln")?.attrs.w) / PIXEL;
      if (width > 0 && Math.abs(width - 1) > 0.005)
        out.lineWidth = Math.round(width * 100) / 100;
    }
  }
  return Object.keys(out).length ? out : undefined;
}

/** Text colour, outline and effects together. */
export function textFormat(
  node: XmlNode | undefined,
  theme: ThemeColors
): ChartElementFormat {
  const text = textColor(node, theme);
  return { ...(text ? { text } : {}), ...textDecor(node, theme) };
}
