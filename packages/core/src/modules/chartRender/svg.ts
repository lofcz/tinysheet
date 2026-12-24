/**
 * SVG primitives and text helpers shared by the chart renderers.
 */
// @ts-ignore
import SSF from "../ssf";
import { escapeXml, roundSvgNumber as n } from "./legacy";
import type {
  ChartDataLabelOptions,
  ChartRenderLabels,
  ChartRenderModel,
  ChartRenderSeries,
  ChartStyleSpec,
  ChartLineDash,
  ChartMarker,
} from "./types";

export type Rect = { x: number; y: number; width: number; height: number };

export const TITLE_SIZE = 14;
export const LABEL_SIZE = 10;
export const LEGEND_SIZE = 10;
export const AXIS_TITLE_SIZE = 10;
export const PAD = 8;
/** Excel's default gap width (150% of a bar). */
export const GAP_WIDTH = 1.5;

export const DEFAULT_LABELS: ChartRenderLabels = {
  increase: "Increase",
  decrease: "Decrease",
  total: "Total",
  cumulative: "Cumulative %",
};

export { n, escapeXml };

/** Width of a character in units of the font size. */
function charUnits(str: string, i: number) {
  if (str.charCodeAt(i) > 0x2e80) return 1;
  if ("iljtfI.,:;'!| ".indexOf(str[i]) >= 0) return 0.32;
  if ("mwMW".indexOf(str[i]) >= 0) return 0.85;
  return str[i] >= "A" && str[i] <= "Z" ? 0.64 : 0.54;
}
const ELLIPSIS_UNITS = 0.54;

/** Rough text width for Calibri/Arial-like fonts (no DOM measuring). */
export function estimateTextWidth(str: string, fontSize: number) {
  let units = 0;
  for (let i = 0; i < str.length; i += 1) units += charUnits(str, i);
  return units * fontSize;
}

/** The widest of the texts, at least `least`. */
export function widestText(
  texts: string[],
  fontSize: number,
  least = -Infinity
) {
  let widest = least;
  texts.forEach((text) => {
    widest = Math.max(widest, estimateTextWidth(text, fontSize));
  });
  return widest;
}

/** `out.push(...items)` for any number of items. */
export function pushAll<T>(out: T[], items: T[]) {
  items.forEach((item) => out.push(item));
}

export function truncateText(str: string, maxWidth: number, fontSize: number) {
  if (maxWidth <= 0) return "";
  let units = 0;
  // the longest beginning that leaves room for the ellipsis
  let fits = 0;
  for (let i = 0; i < str.length; i += 1) {
    units += charUnits(str, i);
    if ((units + ELLIPSIS_UNITS) * fontSize <= maxWidth) fits = i + 1;
    if (units * fontSize > maxWidth) {
      return fits <= 1 ? "" : `${str.slice(0, fits)}…`;
    }
  }
  return str;
}

/** Excel "General"-like number text for data labels. */
export function formatChartNumber(value: number) {
  if (!Number.isFinite(value)) return "";
  if (Number.isInteger(value)) return String(value);
  const abs = Math.abs(value);
  if (abs >= 1e11 || abs < 1e-9) return value.toExponential(2);
  const digits = Math.max(0, 10 - Math.floor(Math.log10(abs) + 1));
  return String(parseFloat(value.toFixed(Math.min(digits, 9))));
}

/** Format with an Excel number format code; never throws. */
export function formatWithCode(code: string | undefined, value: number) {
  if (!code || code === "General") return formatChartNumber(value);
  try {
    return String(SSF.format(code, value));
  } catch (e) {
    return formatChartNumber(value);
  }
}

/**
 * A point of a line; `gap`: the line starts anew here (after an empty cell).
 */
export type LinePoint = { x: number; y: number; gap?: boolean };

/**
 * Path data of a line through the points; smoothed: cubic curves whose
 * tangent at each point is parallel to the chord between its neighbours
 * (Catmull-Rom), so the line still runs through every point.
 */
export function linePath(points: LinePoint[], smooth = false) {
  return points
    .map((p, i) => {
      if (i === 0 || p.gap) return `M${n(p.x)} ${n(p.y)}`;
      if (!smooth) return `L${n(p.x)} ${n(p.y)}`;
      const from = points[i - 1];
      const before = i > 1 && !from.gap ? points[i - 2] : from;
      const next = points[i + 1];
      const after = next && !next.gap ? next : p;
      const c = [
        from.x + (p.x - before.x) / 6,
        from.y + (p.y - before.y) / 6,
        p.x - (after.x - from.x) / 6,
        p.y - (after.y - from.y) / 6,
        p.x,
        p.y,
      ];
      return `C${c.map(n).join(" ")}`;
    })
    .join(" ");
}

export type TextOptions = {
  size: number;
  fill: string;
  anchor?: "start" | "middle" | "end";
  weight?: string;
  baseline?: string;
  rotate?: number;
  family: string;
};

export function svgText(
  x: number,
  y: number,
  content: string,
  opts: TextOptions
) {
  if (!content) return "";
  const rotate =
    opts.rotate != null
      ? ` transform="rotate(${opts.rotate} ${n(x)} ${n(y)})"`
      : "";
  return `<text x="${n(x)}" y="${n(y)}" font-family="${escapeXml(
    opts.family
  )}" font-size="${opts.size}"${
    opts.weight ? ` font-weight="${opts.weight}"` : ""
  } fill="${escapeXml(opts.fill)}" text-anchor="${opts.anchor || "start"}"${
    opts.baseline ? ` dominant-baseline="${opts.baseline}"` : ""
  }${rotate}>${escapeXml(content)}</text>`;
}

export function line(
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  stroke: string,
  width = 1,
  extra = ""
) {
  return `<line x1="${n(x1)}" y1="${n(y1)}" x2="${n(x2)}" y2="${n(
    y2
  )}" stroke="${escapeXml(stroke)}" stroke-width="${width}"${extra}/>`;
}

export function rect(r: Rect, fill: string, extra = "") {
  return `<rect x="${n(r.x)}" y="${n(r.y)}" width="${n(
    Math.max(0, r.width)
  )}" height="${n(Math.max(0, r.height))}" fill="${escapeXml(fill)}"${extra}/>`;
}

export function circle(
  cx: number,
  cy: number,
  r: number,
  fill: string,
  extra = ""
) {
  return `<circle cx="${n(cx)}" cy="${n(cy)}" r="${n(r)}" fill="${escapeXml(
    fill
  )}"${extra}/>`;
}

/** Stroke / opacity attributes for filled marks under a chart style. */
export function fillExtra(style: ChartStyleSpec | undefined, radius = 0) {
  let out = "";
  if (style?.fillOpacity != null && style.fillOpacity < 1)
    out += ` fill-opacity="${style.fillOpacity}"`;
  if (style?.seriesOutline)
    out += ` stroke="${escapeXml(style.seriesOutline)}" stroke-width="${
      style.seriesOutlineWidth ?? 1
    }"`;
  if (radius > 0) out += ` rx="${n(radius)}"`;
  return out;
}

export function finite(v: number | null | undefined): v is number {
  return v != null && Number.isFinite(v);
}

export function categoryCount(model: ChartRenderModel) {
  let count = model.categories.length;
  model.series.forEach((s) => {
    // the points of a scatter series are no categories
    if (model.type === "combo" && s.xValues) return;
    count = Math.max(count, s.values.length);
  });
  return count;
}

export function categoryLabel(model: ChartRenderModel, i: number) {
  const label = model.categories[i];
  return label != null && label !== "" ? label : String(i + 1);
}

export function pointColor(series: ChartRenderSeries, index: number) {
  return series.pointColors?.[index] || series.color;
}

export function renderLabels(model: ChartRenderModel): ChartRenderLabels {
  return { ...DEFAULT_LABELS, ...(model.labels ?? {}) };
}

/**
 * Data label text: series name, category, value and percentage (in Excel's
 * order), joined by the separator.
 */
/** Whether point `i` of a series carries a data label. */
export function labelVisible(
  model: ChartRenderModel,
  series: ChartRenderSeries,
  i: number
) {
  if (!model.dataLabelOptions?.lastPointOnly) return true;
  if (!finite(series.values[i])) return false;
  for (let k = i + 1; k < series.values.length; k += 1)
    if (finite(series.values[k])) return false;
  return true;
}

export function dataLabelText(
  model: ChartRenderModel,
  series: ChartRenderSeries,
  i: number,
  value: number,
  extra: { category?: string; percent?: number } = {}
) {
  const o: ChartDataLabelOptions = model.dataLabelOptions ?? {};
  const parts: string[] = [];
  if (o.showSeriesName) parts.push(series.name);
  if (o.showCategory)
    parts.push(extra.category ?? categoryLabel(model, i) ?? "");
  if (o.showValue !== false) {
    if (o.numberFormat) parts.push(formatWithCode(o.numberFormat, value));
    else {
      const label = series.labels?.[i];
      parts.push(
        label != null && label !== "" ? label : formatChartNumber(value)
      );
    }
  }
  if (o.showPercent && extra.percent != null) {
    parts.push(`${Math.round(extra.percent * 100)}%`);
  }
  return parts.filter((p) => p !== "").join(o.separator ?? ", ");
}

const DASHES: Record<ChartLineDash, number[]> = {
  solid: [],
  dash: [4, 3],
  dot: [1, 1],
  dashDot: [4, 3, 1, 3],
  lgDash: [8, 3],
  sysDash: [3, 1],
  sysDot: [1, 1],
};

/** A preset dash; its lengths are multiples of the line's width. */
export function dashAttr(dash: ChartLineDash | undefined, width: number) {
  const pattern = dash ? DASHES[dash] : undefined;
  return Array.isArray(pattern) && pattern.length
    ? ` stroke-dasharray="${pattern.map((v) => n(v * width)).join(" ")}"`
    : "";
}

/**
 * A marker around a point. `radius` is that of a marker of the default size
 * of 5 points; `usual` the line of a circle that has none of its own.
 */
export function markerSvg(
  marker: ChartMarker | undefined,
  x: number,
  y: number,
  radius: number,
  color: string,
  usual = ""
) {
  const symbol = marker?.symbol ?? "circle";
  const size = Number(marker?.size ?? 5);
  const r = (radius * Math.min(72, Math.max(2, size || 5))) / 5;
  const { fill, line: own } = marker ?? {};
  const width = Number(marker?.lineWidth ?? 0.75) || 0.75;
  const inside = fill === null ? "none" : (fill ?? color);
  const stroke = (usualColor: string) =>
    own === null
      ? ""
      : ` stroke="${escapeXml(own ?? usualColor)}" stroke-width="${width}"`;
  const path = (d: string, extra: string, paint = inside) =>
    `<path d="${d}" fill="${escapeXml(paint)}"${extra}/>`;
  const outline = own === undefined ? usual : stroke(color);
  const at = (dx: number, dy: number) => `${n(x + dx * r)} ${n(y + dy * r)}`;
  /** Strokes from point to point, for what has no inside. */
  const strokes = (...ends: [number, number, number, number][]) =>
    path(
      ends.map(([a, b, c, d]) => `M${at(a, b)} L${at(c, d)}`).join(" "),
      own === null
        ? ""
        : ` stroke="${escapeXml(own ?? color)}" stroke-width="${
            marker?.lineWidth == null ? n(Math.max(1, r / 3)) : width
          }"`,
      "none"
    );
  const cross: [number, number, number, number][] = [
    [-1, -1, 1, 1],
    [-1, 1, 1, -1],
  ];
  switch (symbol) {
    case "square":
      return path(
        `M${at(-1, -1)} L${at(1, -1)} L${at(1, 1)} L${at(-1, 1)} Z`,
        outline
      );
    case "diamond":
      return path(
        `M${at(0, -1)} L${at(1, 0)} L${at(0, 1)} L${at(-1, 0)} Z`,
        outline
      );
    case "triangle":
      return path(`M${at(0, -1)} L${at(1, 1)} L${at(-1, 1)} Z`, outline);
    case "x":
      return strokes(...cross);
    case "star":
      return strokes(...cross, [0, -1, 0, 1]);
    case "plus":
      return strokes([0, -1, 0, 1], [-1, 0, 1, 0]);
    case "dash":
    case "dot": {
      const half = symbol === "dash" ? 1 : 0.5;
      return path(
        `M${at(-half, -0.25)} L${at(half, -0.25)} L${at(half, 0.25)} L${at(-half, 0.25)} Z`,
        outline
      );
    }
    default:
      return circle(x, y, r, inside, outline);
  }
}

/** The marker of a point; null: it has none. */
export function markerOf(s: ChartRenderSeries, i: number) {
  const own = s.pointMarkers?.[i];
  return own === undefined ? s.marker : own;
}
