/**
 * Pure SVG chart renderer: column, bar, line, area (clustered, stacked and
 * 100% stacked), combo (per-series column/line/area with a secondary axis),
 * pie, doughnut, scatter, bubble, radar, waterfall, histogram, Pareto,
 * box and whisker, funnel and stock. Output is a standalone SVG string so it can be inlined
 * in the sheet's chart layer, turned into a data URI for an image, or
 * rasterised for export.
 */
import { computeErrorAmounts } from "./stats";
import {
  frameChrome,
  layoutCategoryFrame,
  crossedAt,
  layoutXYFrame,
  makeValueAxis,
  tagged,
  CategoryFrame,
  OverPlot,
  ValueAxis,
} from "./frame";
import {
  barLabelPlace,
  drawErrorBars,
  drawTrendlines,
  drawTrendNotes,
  pointLabelPlace,
  TrendContext,
  trendlineTypeLabel,
} from "./marks";
import { renderBoxWhisker } from "./boxWhisker";
import {
  renderFunnel,
  renderHistogram,
  renderRadar,
  renderStock,
  renderWaterfall,
} from "./special";
import {
  categoryCount,
  categoryLabel,
  circle,
  dashAttr,
  dataLabelText,
  escapeXml,
  estimateTextWidth,
  fillExtra,
  finite,
  formatChartNumber,
  GAP_WIDTH,
  LABEL_SIZE,
  LEGEND_SIZE,
  line,
  n,
  PAD,
  pointColor,
  pushAll,
  rect,
  Rect,
  renderLabels,
  svgText,
  TITLE_SIZE,
  truncateText,
  labelVisible,
  linePath,
  LinePoint,
  markerOf,
  markerSvg,
  widestText,
} from "./svg";
import { dateAxisOf, dateInBounds } from "./dateAxis";
import { splitCombination } from "./combine";
import { chartGroupKey, isScattered, onSecondary } from "./groups";
import { chartThemes } from "./theme";
import {
  ChartReflection,
  chartAreaSvgEffects,
  effectDefs,
  effectsAttr,
  legacyShadowEffects,
} from "./effects";
import type {
  ChartElementFormat,
  ChartGrouping,
  ChartFormatKey,
  ChartFormats,
  ChartLineDash,
  ChartMarker,
  ChartRenderModel,
  ChartRenderSeries,
  ChartSeriesType,
  ChartTheme,
  ChartType,
  ChartTrendline,
} from "./types";

export { estimateTextWidth, formatChartNumber };

type LegendKind = "box" | "line" | "lineMarker" | "marker" | "dotted";
type LegendItem = {
  label: string;
  color: string;
  kind: LegendKind;
  /** The entry was deleted from the legend. */
  hidden?: boolean;
  dash?: ChartLineDash;
  marker?: ChartMarker;
};

const DOUGHNUT_HOLE = 0.5;

/** The filter of a series' Shape Effects (the old shadow flag too). */
function seriesFx(s: ChartRenderSeries) {
  return effectsAttr(s.effects ?? (s.shadow ? legacyShadowEffects() : null));
}

/** Shape effects of a formatted element (the old shadow flag too). */
function elementFx(f: ChartElementFormat | undefined) {
  return effectsAttr(f?.effects ?? (f?.shadow ? legacyShadowEffects() : null));
}

/**
 * The Format tab on the drawn elements: shape effects on each element's
 * group, and its text outline and text effects on its texts.
 */
function decorateElements(body: string, formats: ChartFormats) {
  let out = body;
  // a secondary axis without a format looks like the primary one
  const all: ChartFormats = {
    ...(formats.categoryAxis && {
      secondaryCategoryAxis: formats.categoryAxis,
    }),
    ...(formats.valueAxis && { secondaryValueAxis: formats.valueAxis }),
    ...formats,
  };
  (Object.keys(all) as ChartFormatKey[]).forEach((key) => {
    const f = all[key];
    if (!f) return;
    if (key === "chartArea") {
      const fx = effectsAttr(
        chartAreaSvgEffects(
          f.effects ?? (f.shadow ? legacyShadowEffects() : null)
        )
      );
      if (fx) {
        out = out.replace(
          ' data-chart-el="chartArea"',
          `${fx} data-chart-el="chartArea"`
        );
      }
      return;
    }
    // the plot area's rect carries its effects (frame.ts)
    if (key === "plotArea") return;
    const groupFx = elementFx(f);
    let textAttr = effectsAttr(f.textEffects);
    if (f.textOutline) {
      textAttr += ` stroke="${escapeXml(
        f.textOutline
      )}" stroke-width="0.75" paint-order="stroke"`;
    }
    const reflection = f.textEffects?.reflection;
    if (!groupFx && !textAttr && !reflection) return;
    const re = new RegExp(`<g data-chart-el="${key}"([^>]*)>([\\s\\S]*?)</g>`);
    out = out.replace(re, (_m, attrs: string, inner: string) => {
      let body = textAttr
        ? inner.replace(/<text /g, `<text${textAttr} `)
        : inner;
      if (reflection) body += reflectTexts(body, reflection);
      return `<g data-chart-el="${key}"${attrs}${groupFx}>${body}</g>`;
    });
  });
  return out;
}

/**
 * Text Effects › Reflection: a faded mirror image of each (unrotated) text
 * below its baseline.
 */
function reflectTexts(body: string, r: ChartReflection) {
  const out: string[] = [];
  const dist = (r.dist ?? 0) * (96 / 72);
  const opacity = 0.45 * (1 - (r.transparency ?? 0.5)) * (r.size ?? 0.5) * 2;
  body.replace(/<text ([^>]*)>([^<]*)<\/text>/g, (m, attrs: string) => {
    if (/transform=/.test(attrs)) return m;
    const y = /\by="([\d.-]+)"/.exec(attrs);
    if (!y) return m;
    const base = Number(y[1]) + dist + 2;
    out.push(
      m.replace(
        "<text ",
        `<text transform="matrix(1 0 0 -1 0 ${
          Math.round(base * 2 * 100) / 100
        })" opacity="${Math.round(Math.min(0.6, opacity) * 100) / 100}" aria-hidden="true" `
      )
    );
    return m;
  });
  return out.join("");
}

/** Element id of a series (its index in the chart). */
function seriesEl(s: ChartRenderSeries, fallback: number) {
  return `series:${s.index ?? fallback}`;
}

/** Outline of point `i` of a series: the point's own, else the series'. */
function pointOutline(s: ChartRenderSeries, i?: number) {
  if (i != null && s.pointOutlines && i in s.pointOutlines) {
    return s.pointOutlines[i];
  }
  return s.outline;
}

/** ` stroke=…` of a series (point) outline (none unless formatted). */
function outlineAttr(s: ChartRenderSeries, i?: number) {
  const line = pointOutline(s, i);
  if (!line) return "";
  return ` stroke="${escapeXml(line)}" stroke-width="1"`;
}

const CATEGORY_TYPES: ChartType[] = ["column", "bar", "line", "area", "combo"];

function isCategoryChart(type: ChartType) {
  return CATEGORY_TYPES.includes(type);
}

type Kind = "column" | "bar" | "line" | "area";

function seriesKind(model: ChartRenderModel, s: ChartRenderSeries): Kind {
  switch (model.type) {
    case "bar":
      return "bar";
    case "combo":
      return (s.type ?? "column") as ChartSeriesType;
    case "line":
    case "area":
      return model.type;
    default:
      return "column";
  }
}

function usesPointLegend(model: ChartRenderModel) {
  if (model.type === "pie" || model.type === "doughnut") return true;
  return (
    !!model.varyColors &&
    model.series.length === 1 &&
    (model.type === "column" || model.type === "bar")
  );
}

/** The legend entry of a trendline. */
export function trendlineName(t: ChartTrendline, series: string) {
  return t.name || `${trendlineTypeLabel(t)} (${series})`;
}

function trendLegendItems(model: ChartRenderModel): LegendItem[] {
  const out: LegendItem[] = [];
  model.series.forEach((s) => {
    s.trendlines?.forEach((t) => {
      out.push({
        label: trendlineName(t, s.name),
        color: t.color || s.color,
        kind: "dotted",
        hidden: t.legendHidden,
      });
    });
  });
  return out;
}

function seriesItem(s: ChartRenderSeries, kind: LegendKind): LegendItem {
  return {
    label: s.name,
    color: s.color,
    kind,
    hidden: s.legendHidden,
    dash: s.lineDash,
    marker: s.marker,
  };
}

/** What a series of a line or scatter chart is drawn with. */
function lineParts(model: ChartRenderModel, s: ChartRenderSeries) {
  const scatter = model.type === "scatter";
  const lines = s.lines ?? (scatter ? !!model.scatterLines : true);
  // points of a scatter chart without lines would not be seen at all
  const markers = s.markers ?? (model.markers !== false || (scatter && !lines));
  return { lines, markers };
}

function lineLegendKind(model: ChartRenderModel, s: ChartRenderSeries) {
  const { lines, markers } = lineParts(model, s);
  if (!lines) return "marker";
  return markers ? "lineMarker" : "line";
}

function legendItems(model: ChartRenderModel): LegendItem[] {
  const labels = renderLabels(model);
  if (usesPointLegend(model)) {
    const first = model.series[0];
    if (!first) return [];
    const count = categoryCount(model);
    const items: LegendItem[] = [];
    for (let i = 0; i < count; i += 1) {
      items.push({
        label: categoryLabel(model, i),
        color: pointColor(first, i),
        kind: "box",
        hidden: model.hiddenLegendPoints?.includes(i),
      });
    }
    return items;
  }
  const first = model.series[0];
  switch (model.type) {
    case "waterfall": {
      const [inc, dec, tot] = model.waterfallColors ?? [
        "#4472C4",
        "#ED7D31",
        "#A5A5A5",
      ];
      return [
        { label: labels.increase, color: inc, kind: "box" },
        { label: labels.decrease, color: dec, kind: "box" },
        { label: labels.total, color: tot, kind: "box" },
      ];
    }
    case "histogram":
    case "funnel":
      return first
        ? [{ label: first.name, color: first.color, kind: "box" }]
        : [];
    case "pareto":
      return first
        ? [
            { label: first.name, color: first.color, kind: "box" },
            {
              label: labels.cumulative,
              color: model.series[1]?.color ?? "#ED7D31",
              kind: "line",
            },
          ]
        : [];
    case "stock":
    case "bubble":
      return model.series.map((s) => ({
        label: s.name,
        color: s.color,
        kind: "marker" as LegendKind,
        hidden: s.legendHidden,
      }));
    case "radar": {
      const style = model.radarStyle ?? "marker";
      let kind: LegendKind = "line";
      if (style === "filled") kind = "box";
      else if (style === "marker") kind = "lineMarker";
      return model.series.map((s) => {
        if (kind !== "lineMarker") return seriesItem(s, kind);
        if (s.lines === false) return seriesItem(s, "marker");
        return seriesItem(s, s.markers === false ? "line" : kind);
      });
    }
    case "scatter":
      return [
        ...model.series.map((s) => seriesItem(s, lineLegendKind(model, s))),
        ...trendLegendItems(model),
      ];
    default:
      break;
  }
  return [
    ...model.series.map((s) => {
      const k = seriesKind(model, s);
      return seriesItem(s, k === "line" ? lineLegendKind(model, s) : "box");
    }),
    ...trendLegendItems(model),
  ];
}

function renderLegendSwatch(item: LegendItem, x: number, cy: number) {
  const c = escapeXml(item.color);
  // the entries have room for a marker of up to 7 points
  const small = item.marker && {
    ...item.marker,
    size: Math.min(7, item.marker.size ?? 5),
  };
  switch (item.kind) {
    case "line":
    case "lineMarker": {
      let out = line(x, cy, x + 16, cy, item.color, 2, dashAttr(item.dash, 2));
      if (item.kind === "lineMarker")
        out += markerSvg(small, x + 8, cy, 3, item.color);
      return { svg: out, width: 16 };
    }
    case "dotted":
      return {
        svg: `<line x1="${n(x)}" y1="${n(cy)}" x2="${n(x + 16)}" y2="${n(
          cy
        )}" stroke="${c}" stroke-width="1.75" stroke-dasharray="2 3"/>`,
        width: 16,
      };
    case "marker":
      return { svg: markerSvg(small, x + 4, cy, 3.5, item.color), width: 8 };
    default:
      return {
        svg: rect({ x, y: cy - 4, width: 8, height: 8 }, item.color),
        width: 8,
      };
  }
}

/** Groups of series from the back of a chart to the front. */
const LAYERS: Kind[] = ["area", "column", "bar", "line"];

function byLayer(
  a: { kind: Kind; secondary: boolean },
  b: { kind: Kind; secondary: boolean }
) {
  return (
    LAYERS.indexOf(a.kind) - LAYERS.indexOf(b.kind) ||
    Number(a.secondary) - Number(b.secondary)
  );
}

/** How the series of a chart type on an axis are grouped. */
function groupingOf(
  model: ChartRenderModel,
  kind: Kind,
  secondary: boolean
): ChartGrouping {
  const own = model.groupings?.[chartGroupKey(kind, secondary)];
  return own ?? model.grouping ?? "clustered";
}

/**
 * The order the legend lists the series in, as Excel does: areas, columns,
 * lines, those on the primary axis first. Beside the chart a stack is listed
 * from its top. Clustered bars are listed from the top of a group down,
 * stacked ones from the left.
 */
function legendOrder(model: ChartRenderModel, beside: boolean): number[] {
  const order = model.series.map((_, i) => i);
  if (model.type === "bar" && !model.series.some((s) => s.secondary)) {
    const backwards =
      (model.grouping ?? "clustered") !== "clustered"
        ? beside && !!model.valueAxis?.reversed
        : !model.categoryAxisOptions?.reversed;
    return backwards ? order.reverse() : order;
  }
  const layers = model.series.map((s) => {
    const kind = seriesKind(model, s);
    const secondary = onSecondary(model, s);
    const stacked = groupingOf(model, kind, secondary) !== "clustered";
    if (kind === "bar" && !stacked)
      return {
        kind,
        secondary,
        step: model.categoryAxisOptions?.reversed ? 1 : -1,
      };
    return { kind, secondary, step: beside && stacked ? -1 : 1 };
  });
  return order.sort(
    (a, b) => byLayer(layers[a], layers[b]) || (a - b) * layers[a].step
  );
}

/**
 * Lays out and draws the legend; returns the rectangle left for the plot.
 */
function layoutLegend(
  model: ChartRenderModel,
  area: Rect,
  theme: ChartTheme,
  out: string[]
): Rect {
  const position = model.legend ?? "right";
  let items = legendItems(model);
  if (isCategoryChart(model.type) && !usesPointLegend(model)) {
    const order = legendOrder(
      model,
      position === "right" || position === "left"
    );
    items.splice(0, order.length, ...order.map((i) => items[i]));
  }
  items = items.filter((it) => !it.hidden);
  if (position === "none" || items.length === 0) return area;
  const rowH = 16;
  const format = model.formats?.legend;
  const textFill = format?.text ?? theme.text;
  const box = (r: Rect) => {
    if (!format?.fill && !format?.line) return;
    out.push(
      rect(
        r,
        format.fill ?? "transparent",
        format.line
          ? ` stroke="${escapeXml(format.line)}" stroke-width="1"`
          : ""
      )
    );
  };
  if (position === "right" || position === "left") {
    const maxText = widestText(
      items.map((it) => it.label),
      LEGEND_SIZE
    );
    const swatchW = items.some(
      (it) => it.kind.startsWith("line") || it.kind === "dotted"
    )
      ? 16
      : 8;
    const legendW = Math.min(maxText + swatchW + 12, area.width * 0.4);
    const visibleRows = Math.max(1, Math.floor(area.height / rowH));
    const shown = items.slice(0, visibleRows);
    const totalH = shown.length * rowH;
    const x0 =
      position === "right" ? area.x + area.width - legendW + 4 : area.x + 2;
    let y = area.y + Math.max(0, (area.height - totalH) / 2) + rowH / 2;
    box({ x: x0 - 3, y: y - rowH / 2 - 2, width: legendW, height: totalH + 4 });
    shown.forEach((item) => {
      const swatch = renderLegendSwatch(item, x0, y);
      out.push(swatch.svg);
      out.push(
        svgText(
          x0 + swatch.width + 5,
          y,
          truncateText(
            item.label,
            legendW - swatch.width - 7 + 0.01,
            LEGEND_SIZE
          ),
          {
            size: LEGEND_SIZE,
            fill: textFill,
            baseline: "central",
            family: theme.fontFamily,
          }
        )
      );
      y += rowH;
    });
    return position === "right"
      ? { ...area, width: area.width - legendW - 4 }
      : { ...area, x: area.x + legendW + 4, width: area.width - legendW - 4 };
  }
  // top / bottom: wrap items into centred rows
  const maxRowW = area.width;
  const rows: { items: LegendItem[]; width: number }[] = [];
  let current: { items: LegendItem[]; width: number } = {
    items: [],
    width: 0,
  };
  items.forEach((item) => {
    const w = Math.min(
      estimateTextWidth(item.label, LEGEND_SIZE) + 30,
      maxRowW
    );
    if (current.items.length > 0 && current.width + w > maxRowW) {
      rows.push(current);
      current = { items: [], width: 0 };
    }
    current.items.push(item);
    current.width += w;
  });
  if (current.items.length) rows.push(current);
  const maxRows = Math.max(1, Math.floor((area.height * 0.4) / rowH));
  const shownRows = rows.slice(0, maxRows);
  const legendH = shownRows.length * rowH + 4;
  let y =
    position === "top"
      ? area.y + rowH / 2
      : area.y + area.height - legendH + rowH / 2 + 2;
  const widest = shownRows.reduce((w, r) => Math.max(w, r.width), 0);
  box({
    x: area.x + Math.max(0, (area.width - widest) / 2) - 3,
    y: y - rowH / 2 - 1,
    width: Math.min(widest, area.width) + 6,
    height: shownRows.length * rowH + 2,
  });
  shownRows.forEach((row) => {
    let x = area.x + Math.max(0, (area.width - row.width) / 2);
    row.items.forEach((item) => {
      const w = Math.min(
        estimateTextWidth(item.label, LEGEND_SIZE) + 30,
        maxRowW
      );
      const swatch = renderLegendSwatch(item, x, y);
      out.push(swatch.svg);
      out.push(
        svgText(
          x + swatch.width + 5,
          y,
          truncateText(item.label, w - swatch.width - 12, LEGEND_SIZE),
          {
            size: LEGEND_SIZE,
            fill: textFill,
            baseline: "central",
            family: theme.fontFamily,
          }
        )
      );
      x += w;
    });
    y += rowH;
  });
  return position === "top"
    ? { ...area, y: area.y + legendH, height: area.height - legendH }
    : { ...area, height: area.height - legendH };
}

// ---------------------------------------------------------------------------
// Category charts: column, bar, line, area, combo
// ---------------------------------------------------------------------------

type Spans = ([number, number] | null)[];

type Group = {
  kind: Kind;
  secondary: boolean;
  /** Scatter series: every point has its own place. */
  scattered: boolean;
  grouping: ChartGrouping;
  /** Series indices in the group. */
  members: number[];
  spans: Map<number, Spans>;
};

function stackGroup(
  model: ChartRenderModel,
  group: Group,
  count: number,
  track: (v: number, secondary: boolean) => void
) {
  const { grouping } = group;
  const bars = group.kind === "column" || group.kind === "bar";
  group.members.forEach((si) => group.spans.set(si, []));
  if (grouping === "clustered") {
    group.members.forEach((si) => {
      const s = model.series[si];
      const spans = group.spans.get(si)!;
      for (let i = 0; i < count; i += 1) {
        const v = s.values[i];
        if (finite(v)) {
          spans[i] = [0, v];
          track(v, group.secondary);
        } else spans[i] = null;
      }
    });
    return;
  }
  for (let i = 0; i < count; i += 1) {
    let total = 0;
    if (grouping === "percentStacked") {
      group.members.forEach((si) => {
        const v = model.series[si].values[i];
        if (finite(v)) total += Math.abs(v);
      });
    }
    // Bars stack positives up and negatives down from zero; lines and
    // areas keep one running total and treat blanks as zero.
    let pos = 0;
    let neg = 0;
    let running = 0;
    group.members.forEach((si) => {
      const spans = group.spans.get(si)!;
      let v = model.series[si].values[i];
      if (!finite(v)) {
        if (bars) {
          spans[i] = null;
          return;
        }
        v = 0;
      }
      if (grouping === "percentStacked") v = total === 0 ? 0 : v / total;
      let start: number;
      if (!bars) {
        start = running;
        running += v;
      } else if (v >= 0) {
        start = pos;
        pos += v;
      } else {
        start = neg;
        neg += v;
      }
      spans[i] = [start, start + v];
      track(start + v, group.secondary);
    });
    track(0, group.secondary);
  }
}

type BelowOptions = OverPlot & {
  /** Others that the value axis reaches. */
  values?: number[];
  /** Least room on the left of the plot. */
  minLeft?: number;
};

function renderCategory(
  model: ChartRenderModel,
  area: Rect,
  theme: ChartTheme,
  out: string[],
  o: BelowOptions = {}
) {
  const style = model.style ?? {};
  // a secondary category axis that is shown has its own categories
  const second = ownCategories(model);
  const count = categoryCount(
    second
      ? { ...model, series: model.series.filter((s) => !onSecondary(model, s)) }
      : model
  );
  const horizontal = model.type === "bar";

  // Group series by how they are drawn and which axis they use.
  const groupMap = new Map<string, Group>();
  model.series.forEach((s, si) => {
    const kind = seriesKind(model, s);
    const secondary = onSecondary(model, s);
    const scattered = isScattered(model, s);
    const key = `${kind}:${secondary ? 1 : 0}:${scattered}`;
    let g = groupMap.get(key);
    if (!g) {
      const own = scattered ? "clustered" : groupingOf(model, kind, secondary);
      g = {
        kind,
        secondary,
        scattered,
        grouping: own,
        members: [],
        spans: new Map(),
      };
      groupMap.set(key, g);
    }
    g.members.push(si);
  });
  const groups = Array.from(groupMap.values());
  const ext = {
    p: [Infinity, -Infinity],
    s: [Infinity, -Infinity],
  };
  // without the secondary axis all is on the scale of the primary one
  const oneScale = !!model.hideSecondaryValueAxis && !second;
  const track = (v: number, secondary: boolean) => {
    const e = secondary && !oneScale ? ext.s : ext.p;
    if (v < e[0]) e[0] = v;
    if (v > e[1]) e[1] = v;
  };
  let secondCount = second?.length ?? 0;
  model.series.forEach((s) => {
    if (second && onSecondary(model, s))
      secondCount = Math.max(secondCount, s.values.length);
  });
  const countOf = (g: Group) => {
    if (g.scattered)
      return Math.max(...g.members.map((i) => model.series[i].values.length));
    return g.secondary && second ? secondCount : count;
  };
  groups.forEach((g) => stackGroup(model, g, countOf(g), track));
  // error bars extend the value axis
  model.series.forEach((s) => {
    const secondary = onSecondary(model, s);
    const own = groupingOf(model, seriesKind(model, s), secondary);
    if (!s.errorBars || own !== "clustered") return;
    computeErrorAmounts(s.errorBars, s.values).forEach((a) => {
      if (!a) return;
      track(a.center + a.plus, secondary);
      track(a.center - a.minus, secondary);
    });
  });
  o.values?.forEach((v) => track(v, false));
  const hasSecondary = !oneScale && groups.some((g) => g.secondary);
  const fixExt = (e: number[]) => (Number.isFinite(e[0]) ? e : [0, 1]);
  const [pmin, pmax] = fixExt(ext.p);
  // 0–100% when nothing but 100% stacks stand on the axis
  const percent = (side: boolean) => {
    const on = groups.filter((g) => oneScale || g.secondary === side);
    return on.length > 0 && on.every((g) => g.grouping === "percentStacked");
  };
  const primary = makeValueAxis(
    pmin,
    pmax,
    model.valueAxis,
    percent(false),
    model.axisFormats?.value
  );
  const secondary = hasSecondary
    ? makeValueAxis(
        fixExt(ext.s)[0],
        fixExt(ext.s)[1],
        model.secondaryValueAxis,
        percent(true),
        model.axisFormats?.secondary
      )
    : undefined;
  const labels: string[] = [];
  for (let i = 0; i < count; i += 1) labels.push(categoryLabel(model, i));
  const allArea = groups.every((g) => g.kind === "area");
  const bars = groups.some((g) => g.kind === "column" || g.kind === "bar");
  const catOptions = model.categoryAxisOptions;
  // Data table: a row of categories and a row per series under the plot
  const table = model.dataTable && !horizontal ? model.dataTable : null;
  const tableSize = dataTableSize(model, area);
  const frame = layoutCategoryFrame(area, theme, {
    count,
    labels,
    primary,
    secondary,
    horizontal,
    // a data table has a column for each category under its band
    edgeToEdge:
      catOptions?.crossBetween && !table
        ? catOptions.crossBetween === "midCat"
        : allArea,
    wideBands: bars,
    categoryAxis: catOptions,
    secondaryCategoryAxis: model.secondaryCategoryAxis && {
      ...model.secondaryCategoryAxis,
      ...dateAxisOf(
        model.secondaryCategoryDates,
        model.secondaryCategoryAxis.date
      ),
      visible: !!second,
      labels: Array.from({ length: secondCount }, (_, i) =>
        String(second?.[i] || i + 1)
      ),
      edgeToEdge:
        (model.secondaryCategoryAxis.crossBetween ??
          catOptions?.crossBetween ??
          (allArea ? "midCat" : "between")) === "midCat",
    },
    ...dateAxisOf(model.categoryDates, catOptions?.date),
    ...frameChrome(model),
    style,
    plot: o.plot,
    over: o.over,
    ...(table
      ? {
          bottomReserve: tableSize.rowH * (model.series.length + 1) + 4,
          minLeft: tableSize.nameW,
        }
      : { minLeft: o.minLeft }),
  });
  out.push(...frame.pre);
  if (table) {
    out.push(
      renderDataTable(model, frame, theme, area, {
        ...tableSize,
        count,
        labels,
      })
    );
  }

  const dataLabels: string[] = [];
  const overlays: string[] = [];
  const tc: TrendContext = { plot: frame.plot, theme, notes: [] };
  const family = theme.fontFamily;
  const opts = model.dataLabelOptions ?? {};
  const percentOf = (v: number | undefined, least: number, most: number) =>
    v != null && Number.isFinite(v)
      ? Math.min(most, Math.max(least, v)) / 100
      : undefined;
  const sorted = groups.slice().sort(byLayer);

  sorted.forEach((g) => {
    const stacked = g.grouping !== "clustered";
    const cats = g.secondary ? frame.secondaryCategories : frame;
    const points = countOf(g);
    const backwards =
      g.secondary && second
        ? (model.secondaryCategoryAxis?.reversed ?? catOptions?.reversed)
        : catOptions?.reversed;
    const vPos = (v: number) => frame.vPos(v, g.secondary);
    const base = frame.baseline(g.secondary);
    if (g.kind === "column" || g.kind === "bar") {
      const clustered = !stacked;
      const gap =
        percentOf(
          g.secondary ? model.secondaryGapWidth : model.gapWidth,
          0,
          500
        ) ??
        style.gapWidth ??
        GAP_WIDTH;
      const overlap =
        percentOf(
          g.secondary ? model.secondaryOverlap : model.overlap,
          -100,
          100
        ) ?? (clustered ? 0 : 1);
      // in bar widths, without the gap
      const barsWide = g.members.length - (g.members.length - 1) * overlap;
      const barW = cats.band / (barsWide + gap);
      const reversed = !!(g.secondary && secondary ? secondary : primary).scale
        .reversed;
      // the bars of a category follow the axis: from the left, in bar charts
      // from the bottom up
      const mirrored = !!backwards !== horizontal;
      const { plot } = frame;
      const from = horizontal ? plot.y : plot.x;
      const to = from + (horizontal ? plot.height : plot.width);
      g.members.forEach((si, member) => {
        const gi = mirrored ? g.members.length - 1 - member : member;
        const s = model.series[si];
        const spans = g.spans.get(si)!;
        const centers: (number | null)[] = [];
        const marks: string[] = [];
        for (let i = 0; i < points; i += 1) {
          const span = spans[i];
          if (!span) {
            centers[i] = null;
            continue;
          }
          const [a, b] = clustered ? [base, span[1]] : span;
          const p1 = vPos(a);
          const p2 = vPos(b);
          const offset =
            cats.bandStart(i) + ((gap / 2) * barW + gi * barW * (1 - overlap));
          // bars on the ends of the axis reach past the plot
          const cut = offset < from - 0.01 || offset + barW > to + 0.01;
          const start = cut ? Math.max(from, offset) : offset;
          const width = cut ? Math.min(to, offset + barW) - start : barW;
          if (width < 0) continue;
          centers[i] = offset + barW / 2;
          const color =
            model.varyColors && model.series.length === 1
              ? pointColor(s, i)
              : s.pointColors?.[i] || s.color;
          const r: Rect = horizontal
            ? {
                x: Math.min(p1, p2),
                y: start,
                width: Math.abs(p2 - p1),
                height: width,
              }
            : {
                x: start,
                y: Math.min(p1, p2),
                width,
                height: Math.abs(p2 - p1),
              };
          marks.push(
            rect(
              r,
              color,
              fillExtra(style, style.barRadius) + outlineAttr(s, i)
            )
          );
          if (model.dataLabels && labelVisible(model, s, i)) {
            const raw = s.values[i] as number;
            const place = barLabelPlace(
              r,
              horizontal,
              opts.position,
              !clustered,
              b >= a !== reversed
            );
            dataLabels.push(
              svgText(place.x, place.y, dataLabelText(model, s, i, raw), {
                size: LABEL_SIZE,
                fill: place.inside && !clustered ? "#ffffff" : theme.text,
                anchor: place.anchor,
                baseline: place.baseline,
                family,
              })
            );
          }
        }
        if (!stacked)
          drawErrorBars(
            overlays,
            s,
            s.values,
            (i) => centers[i] ?? null,
            vPos,
            horizontal,
            theme
          );
        if (!stacked)
          drawTrendlines(
            overlays,
            s,
            s.values.map((_, i) => cats.slot(i) + 1),
            s.values,
            (x, y) => {
              const c = cats.slotCoord(x - 1);
              return frame.point(c, vPos(y));
            },
            tc
          );
        out.push(tagged(seriesEl(s, si), marks, seriesFx(s)));
      });
      return;
    }
    // line and area
    const isArea = g.kind === "area";
    const lineW = style.lineWidth ?? 2.25;
    const markerR = style.markerSize ?? 3.5;
    g.members.forEach((si, member) => {
      const s = model.series[si];
      const spans = g.spans.get(si)!;
      const xAt = (i: number) =>
        g.scattered ? cats.slotCoord(s.xValues![i]! - 1) : cats.catCoord(i);
      const marks: string[] = [];
      if (isArea) {
        const top: string[] = [];
        const bottom: string[] = [];
        for (let i = 0; i < points; i += 1) {
          const span = spans[i];
          // the first area of a stack reaches to the axis (Excel); stacked
          // bars start at zero wherever the axis crosses
          const a = span && stacked && member > 0 ? span[0] : base;
          const b = span ? span[1] : a;
          top.push(`${n(xAt(i))},${n(vPos(b))}`);
          bottom.unshift(`${n(xAt(i))},${n(vPos(a))}`);
        }
        if (top.length) {
          const extra = fillExtra({
            ...style,
            fillOpacity: style.fillOpacity ?? 0.85,
          });
          marks.push(
            `<polygon points="${top.join(" ")} ${bottom.join(
              " "
            )}" fill="${escapeXml(s.color)}"${extra}${outlineAttr(s)}/>`
          );
        }
      } else {
        const path: LinePoint[] = [];
        let gap = false;
        for (let i = 0; i < points; i += 1) {
          const span = spans[i];
          if (!span || (!stacked && !finite(s.values[i]))) {
            // #N/A and "connect data points with line" pass over the gap
            if (!s.connect?.[i]) gap = true;
            continue;
          }
          path.push({ x: xAt(i), y: vPos(span[1]), gap });
          gap = false;
        }
        const parts = lineParts(model, s);
        if (path.length && parts.lines) {
          const width = s.lineWidth ?? lineW;
          const dash = dashAttr(s.lineDash, width);
          marks.push(
            `<path d="${linePath(path, s.smooth)}" fill="none" stroke="${escapeXml(
              s.color
            )}" stroke-width="${Number(width)}" stroke-linejoin="round" stroke-linecap="${
              dash ? "butt" : "round"
            }"${dash}/>`
          );
        }
        if (model.dropLines && !stacked && !g.scattered) {
          for (let i = 0; i < points; i += 1) {
            const span = spans[i];
            if (!span || !finite(s.values[i])) continue;
            const [x1, y1] = frame.point(xAt(i), vPos(span[1]));
            const [x2, y2] = frame.point(xAt(i), vPos(base));
            overlays.push(line(x1, y1, x2, y2, theme.axisLine, 0.75));
          }
        }
        if (parts.markers) {
          for (let i = 0; i < points; i += 1) {
            const span = spans[i];
            const marker = markerOf(s, i);
            if (!span || !finite(s.values[i]) || marker === null) continue;
            marks.push(
              markerSvg(
                marker,
                xAt(i),
                vPos(span[1]),
                markerR,
                s.color,
                ` stroke="${escapeXml(
                  s.outline ?? theme.background
                )}" stroke-width="0.75"`
              )
            );
          }
        }
      }
      out.push(tagged(seriesEl(s, si), marks, seriesFx(s)));
      if (model.dataLabels) {
        for (let i = 0; i < points; i += 1) {
          const span = spans[i];
          const raw = s.values[i];
          if (!span || !finite(raw) || !labelVisible(model, s, i)) continue;
          const place = pointLabelPlace(xAt(i), vPos(span[1]), opts.position);
          dataLabels.push(
            svgText(place.x, place.y, dataLabelText(model, s, i, raw), {
              size: LABEL_SIZE,
              fill: theme.text,
              anchor: place.anchor,
              baseline: place.baseline,
              family,
            })
          );
        }
      }
      if (!stacked) {
        drawErrorBars(overlays, s, s.values, xAt, vPos, false, theme);
        if (g.scattered)
          drawErrorBars(
            overlays,
            s,
            s.xValues!,
            (i) => (finite(s.values[i]) ? vPos(s.values[i]) : null),
            (x) => cats.slotCoord(x - 1),
            true,
            theme,
            s.xErrorBars ?? null
          );
        drawTrendlines(
          overlays,
          s,
          g.scattered ? s.xValues! : s.values.map((_, i) => cats.slot(i) + 1),
          s.values,
          (x, y) => [cats.slotCoord(x - 1), vPos(y)],
          tc
        );
      }
    });
  });

  // high-low lines and up / down bars join the line series per category
  // (of the primary axis, or of the secondary one when only it has lines)
  const linesOn = (secondary: boolean) =>
    model.series.filter(
      (s) =>
        seriesKind(model, s) === "line" &&
        !isScattered(model, s) &&
        onSecondary(model, s) === secondary
    );
  const onPrimary = linesOn(false);
  const across = onPrimary.length === 0;
  const lineSeries = across ? linesOn(true) : onPrimary;
  if ((model.hiLowLines || model.upDownBars) && lineSeries.length > 1) {
    const vPos = (v: number) => frame.vPos(v, across);
    for (let i = 0; i < count; i += 1) {
      const vals = lineSeries
        .map((s) => s.values[i])
        .filter((v): v is number => finite(v));
      if (vals.length < 2) continue;
      const c = frame.catCoord(i);
      if (model.hiLowLines) {
        const [x1, y1] = frame.point(c, vPos(Math.max(...vals)));
        const [x2, y2] = frame.point(c, vPos(Math.min(...vals)));
        out.push(line(x1, y1, x2, y2, theme.axisLine, 1));
      }
      const first = lineSeries[0].values[i];
      const last = lineSeries[lineSeries.length - 1].values[i];
      if (model.upDownBars && finite(first) && finite(last)) {
        const w = frame.band * 0.3;
        const p1 = vPos(first);
        const p2 = vPos(last);
        const up = last >= first;
        const r: Rect = horizontal
          ? {
              x: Math.min(p1, p2),
              y: c - w / 2,
              width: Math.abs(p2 - p1),
              height: w,
            }
          : {
              x: c - w / 2,
              y: Math.min(p1, p2),
              width: w,
              height: Math.abs(p2 - p1),
            };
        out.push(
          rect(
            r,
            up ? theme.background : theme.text,
            ` stroke="${escapeXml(theme.text)}" stroke-width="0.75"`
          )
        );
      }
    }
  }

  pushAll(out, overlays);
  pushAll(out, frame.post);
  drawTrendNotes(out, tc);
  pushAll(out, dataLabels);
  return { ...frame, axis: primary };
}

const SECONDARY_TAGS = new RegExp(
  ' data-chart-el="(value|category)(Axis|AxisTitle)"',
  "g"
);

/** Horizontal bars have their data table below the labels of their values. */
function renderBarTable(
  model: ChartRenderModel,
  area: Rect,
  theme: ChartTheme,
  out: string[]
) {
  const size = dataTableSize(model, area);
  const height = size.rowH * (model.series.length + 1) + 4;
  const { plot } = renderCombination(
    { ...model, dataTable: undefined },
    // (a title of the values stands above the table, not on it)
    { ...area, height: area.height - height - 4 },
    theme,
    out,
    size.nameW
  );
  const count = categoryCount(model);
  const labels = Array.from({ length: count }, (_, i) =>
    categoryLabel(model, i)
  );
  const bottom = area.y + area.height - height;
  out.push(
    renderDataTable(
      model,
      { plot: { ...plot, y: bottom, height: 0 }, band: plot.width / count },
      theme,
      area,
      { ...size, count, labels }
    )
  );
}

/** A category chart, or the two that a combination is drawn as. */
function renderCombination(
  model: ChartRenderModel,
  area: Rect,
  theme: ChartTheme,
  out: string[],
  minLeft?: number
): { plot: Rect } {
  const parts = splitCombination(model);
  if (!parts) return renderCategory(model, area, theme, out, { minLeft });
  const { base, over } = parts;
  if (!over) return renderCategory(base.model, area, theme, out, { minLeft });
  const values: number[] = [];
  over.model.series.forEach((s) =>
    s.values.forEach((y, i) => {
      const x = s.xValues?.[i];
      if (!finite(y) || (over.xy && !finite(x))) return;
      if (over.sharedX) values.push(x as number);
      if (over.sharedY === "value") values.push(y);
    })
  );
  if (over.xy)
    over.model.series.forEach((s) => {
      const [across, up] = errorsOf(s, s.xValues ?? []);
      if (over.sharedX) pushAll(values, across);
      if (over.sharedY === "value") pushAll(values, up);
    });
  const named = (secondary: boolean, parts: string[]) =>
    secondary
      ? parts.map((p) =>
          p.replace(
            SECONDARY_TAGS,
            (_m, axis: string, rest: string) =>
              ` data-chart-el="secondary${
                axis === "value" ? "Value" : "Category"
              }${rest}"`
          )
        )
      : parts;
  const draw = (plot?: Rect) => {
    const below: string[] = [];
    const above: string[] = [];
    const frame = renderCategory(base.model, area, theme, below, {
      plot,
      values,
      minLeft,
    });
    const place: XYPlace = { plot, over: true };
    // the shared scale, crossed where the axes of these series cross
    if (over.sharedX)
      place.x = crossedAt(frame.axis, over.model.categoryAxisOptions);
    if (over.sharedY === "value")
      place.y = crossedAt(frame.axis, over.model.valueAxis);
    if (over.sharedY === "category") place.yPos = (y) => frame.slotCoord(y - 1);
    const other = over.xy
      ? renderXY(over.model, area, theme, above, place)
      : renderCategory(over.model, area, theme, above, { plot, over: true });
    // the plot area, the gridlines of both, then the marks: those of the
    // primary axes first
    const marks = [
      named(base.secondary, below.splice(frame.pre.length)),
      named(over.secondary, above.splice(other.pre.length)),
    ];
    if (base.secondary) marks.reverse();
    return {
      svg: [
        ...named(base.secondary, below),
        ...named(over.secondary, above),
        ...marks.flat(),
      ],
      plots: [frame.plot, other.plot],
    };
  };
  // both leave room for their axes; the plot area is what is left by both
  const [a, b] = draw().plots;
  const x = Math.max(a.x, b.x);
  const y = Math.max(a.y, b.y);
  const plot: Rect = {
    x,
    y,
    width: Math.max(10, Math.min(a.x + a.width, b.x + b.width) - x),
    height: Math.max(10, Math.min(a.y + a.height, b.y + b.height) - y),
  };
  pushAll(out, draw(plot).svg);
  return { plot };
}

type TableSize = { rowH: number; keyW: number; nameW: number };

/** Rows of a data table and its columns for the keys and names of series. */
function dataTableSize(model: ChartRenderModel, area: Rect): TableSize {
  const keyW = model.dataTable?.legendKeys ? 12 : 0;
  const names = model.series.map((s) => estimateTextWidth(s.name, LABEL_SIZE));
  return {
    rowH: LABEL_SIZE + 6,
    keyW,
    nameW: Math.min(area.width * 0.3, Math.max(...names, 10) + keyW + 10),
  };
}

/** The data table under a category chart's plot (Add Chart Element). */
function renderDataTable(
  model: ChartRenderModel,
  frame: Pick<CategoryFrame, "plot" | "band">,
  theme: ChartTheme,
  area: Rect,
  o: TableSize & { count: number; labels: string[] }
) {
  const { plot } = frame;
  const { rowH, keyW, count } = o;
  const family = theme.fontFamily;
  const top = plot.y + plot.height;
  const left = area.x;
  const right = plot.x + plot.width;
  const rows = model.series.length + 1;
  const parts: string[] = [];
  const border = theme.gridline;
  // borders: rows, the name column and the category columns
  for (let r = 0; r <= rows; r += 1) {
    const y = top + r * rowH;
    parts.push(line(r === 0 ? plot.x : left, y, right, y, border));
  }
  parts.push(line(left, top + rowH, left, top + rows * rowH, border));
  for (let i = 0; i <= count; i += 1) {
    const x = plot.x + i * frame.band;
    parts.push(line(x, top, x, top + rows * rowH, border));
  }
  const cell = (x: number, y: number, text: string, anchor = "middle") =>
    svgText(x, y + rowH / 2, truncateText(text, frame.band - 4, LABEL_SIZE), {
      size: LABEL_SIZE,
      fill: theme.mutedText,
      anchor: anchor as "middle" | "start",
      baseline: "central",
      family,
    });
  const column = (i: number) =>
    plot.x +
    ((model.categoryAxisOptions?.reversed ? count - 1 - i : i) + 0.5) *
      frame.band;
  for (let i = 0; i < count; i += 1) {
    parts.push(cell(column(i), top, o.labels[i] ?? ""));
  }
  model.series.forEach((s, si) => {
    const y = top + (si + 1) * rowH;
    if (keyW)
      parts.push(
        rect({ x: left + 3, y: y + rowH / 2 - 4, width: 8, height: 8 }, s.color)
      );
    parts.push(
      svgText(
        left + 3 + keyW,
        y + rowH / 2,
        truncateText(s.name, plot.x - left - keyW - 6, LABEL_SIZE),
        {
          size: LABEL_SIZE,
          fill: theme.text,
          baseline: "central",
          family,
        }
      )
    );
    for (let i = 0; i < count; i += 1) {
      const v = s.values[i];
      if (!finite(v)) continue;
      const label = s.labels?.[i];
      parts.push(
        cell(
          column(i),
          y,
          label != null && label !== "" ? label : formatChartNumber(v)
        )
      );
    }
  });
  return tagged("dataTable", parts);
}

// ---------------------------------------------------------------------------
// XY charts: scatter and bubble
// ---------------------------------------------------------------------------

/** How far the error bars of a scatter series reach, across and up. */
function errorsOf(s: ChartRenderSeries, xs: (number | null)[]) {
  const reach = (
    bars: ChartRenderSeries["errorBars"],
    values: (number | null)[]
  ) =>
    bars
      ? computeErrorAmounts(bars, values).flatMap((a) =>
          a ? [a.center - a.minus, a.center + a.plus] : []
        )
      : [];
  return [reach(s.xErrorBars, xs), reach(s.errorBars, s.values)];
}

/** Where a scatter chart over another one takes its places from. */
type XYPlace = OverPlot & {
  x?: ValueAxis;
  y?: ValueAxis;
  yPos?: (y: number) => number;
};

function renderXY(
  model: ChartRenderModel,
  area: Rect,
  theme: ChartTheme,
  out: string[],
  place: XYPlace = {}
) {
  const style = model.style ?? {};
  const bubble = model.type === "bubble";
  let xmin = Infinity;
  let xmax = -Infinity;
  let ymin = Infinity;
  let ymax = -Infinity;
  const xsOf = (s: ChartRenderSeries) =>
    s.values.map((_, i) => (s.xValues ? s.xValues[i] : i + 1));
  model.series.forEach((s) => {
    const xs = xsOf(s);
    let first = Infinity;
    let last = -Infinity;
    s.values.forEach((y, i) => {
      const x = xs[i];
      if (!finite(x) || !finite(y)) return;
      first = Math.min(first, x);
      last = Math.max(last, x);
      ymin = Math.min(ymin, y);
      ymax = Math.max(ymax, y);
    });
    xmin = Math.min(xmin, first);
    xmax = Math.max(xmax, last);
    // a forecast reaches as far as its own series and period
    s.trendlines?.forEach((t) => {
      if (t.type === "movingAverage" || !Number.isFinite(first)) return;
      xmin = Math.min(xmin, first - Math.max(0, t.backward ?? 0));
      xmax = Math.max(xmax, last + Math.max(0, t.forward ?? 0));
    });
    const [errorsX, errorsY] = errorsOf(s, xs);
    errorsX.forEach((x) => {
      xmin = Math.min(xmin, x);
      xmax = Math.max(xmax, x);
    });
    errorsY.forEach((y) => {
      ymin = Math.min(ymin, y);
      ymax = Math.max(ymax, y);
    });
  });
  if (!Number.isFinite(xmin)) {
    xmin = 0;
    xmax = 1;
  }
  if (!Number.isFinite(ymin)) {
    ymin = 0;
    ymax = 1;
  }
  const frame = layoutXYFrame(area, theme, {
    plot: place.plot,
    over: place.over,
    x:
      place.x ??
      makeValueAxis(
        xmin,
        xmax,
        { ...model.categoryAxisScale, ...model.categoryAxisOptions },
        false,
        model.axisFormats?.category
      ),
    y:
      place.y ??
      makeValueAxis(
        ymin,
        ymax,
        model.valueAxis,
        false,
        model.axisFormats?.value
      ),
    xTitle: model.categoryAxisTitle,
    yTitle: model.valueAxisTitle,
    gridlines: model.gridlines,
    style,
    hideXAxis: model.hideCategoryAxis || !!place.x,
    hideYAxis: model.hideValueAxis || !!place.y || !!place.yPos,
    xGridlines: model.categoryGridlines,
    minorGridlines: model.minorGridlines,
    minorXGridlines: model.minorCategoryGridlines,
    formats: model.formats,
  });
  out.push(...frame.pre);
  const { plot, xPos } = frame;
  const yPos = place.yPos ?? frame.yPos;
  const labels: string[] = [];
  const overlays: string[] = [];
  const tc: TrendContext = { plot, theme, notes: [] };
  const opts = model.dataLabelOptions ?? {};
  let maxSize = 0;
  if (bubble) {
    model.series.forEach((s) =>
      s.sizes?.forEach((v) => {
        if (finite(v) && v > maxSize) maxSize = v;
      })
    );
  }
  const rMax =
    Math.min(plot.width, plot.height) *
    0.125 *
    ((model.bubbleScale ?? 100) / 100);
  model.series.forEach((s, si) => {
    const xs = xsOf(s);
    const pts: [number, number, number][] = [];
    for (let i = 0; i < s.values.length; i += 1) {
      const x = xs[i];
      const y = s.values[i];
      if (finite(x) && finite(y)) pts.push([xPos(x), yPos(y), i]);
    }
    const marks: string[] = [];
    if (bubble) {
      pts.forEach(([x, y, i]) => {
        const size = s.sizes?.[i];
        if (!finite(size) || size <= 0 || maxSize <= 0) return;
        const r = Math.max(1.5, rMax * Math.sqrt(size / maxSize));
        marks.push(
          circle(
            x,
            y,
            r,
            pointColor(s, i),
            fillExtra({
              ...style,
              fillOpacity: style.fillOpacity ?? 0.75,
              seriesOutline: style.seriesOutline ?? s.color,
            })
          )
        );
      });
    } else {
      const parts = lineParts(model, s);
      if (parts.lines && pts.length > 1) {
        // an empty cell leaves a gap, unless the line passes over it
        const breaks = (from: number, to: number) => {
          for (let i = from + 1; i < to; i += 1)
            if (!finite(s.values[i]) && !s.connect?.[i]) return true;
          return false;
        };
        marks.push(
          `<path d="${linePath(
            pts.map(([x, y, at], i) => ({
              x,
              y,
              gap: i > 0 && breaks(pts[i - 1][2], at),
            })),
            s.smooth
          )}" fill="none" stroke="${escapeXml(s.color)}" stroke-width="${Number(
            s.lineWidth ?? style.lineWidth ?? 2
          )}"${dashAttr(s.lineDash, s.lineWidth ?? style.lineWidth ?? 2)}/>`
        );
      }
      if (parts.markers) {
        pts.forEach(([x, y, i]) => {
          const marker = markerOf(s, i);
          if (marker === null) return;
          marks.push(
            markerSvg(
              marker,
              x,
              y,
              style.markerSize ?? 3.5,
              s.color,
              outlineAttr(s)
            )
          );
        });
      }
    }
    out.push(tagged(seriesEl(s, si), marks, seriesFx(s)));
    if (model.dataLabels) {
      pts.forEach(([x, y, i]) => {
        if (!labelVisible(model, s, i)) return;
        const place = pointLabelPlace(
          x,
          y,
          opts.position ?? (bubble ? "center" : "right"),
          5
        );
        labels.push(
          svgText(
            place.x,
            bubble || opts.position ? place.y : y - 5,
            dataLabelText(model, s, i, s.values[i] as number, {
              category: formatChartNumber(xs[i] as number),
            }),
            {
              size: LABEL_SIZE,
              fill: theme.text,
              anchor: place.anchor,
              baseline: bubble || opts.position ? place.baseline : undefined,
              family: theme.fontFamily,
            }
          )
        );
      });
    }
    drawErrorBars(
      overlays,
      s,
      s.values,
      (i) => (finite(xs[i]) ? xPos(xs[i] as number) : null),
      yPos,
      false,
      theme
    );
    drawErrorBars(
      overlays,
      s,
      xs,
      (i) => (finite(s.values[i]) ? yPos(s.values[i]) : null),
      xPos,
      true,
      theme,
      s.xErrorBars ?? null
    );
    drawTrendlines(overlays, s, xs, s.values, (x, y) => [xPos(x), yPos(y)], tc);
  });
  pushAll(out, overlays);
  pushAll(out, frame.post);
  drawTrendNotes(out, tc);
  pushAll(out, labels);
  return frame;
}

// ---------------------------------------------------------------------------
// Pie and doughnut
// ---------------------------------------------------------------------------

function arcPath(
  cx: number,
  cy: number,
  r0: number,
  r1: number,
  a0: number,
  a1: number
) {
  const sweep = a1 - a0;
  if (sweep >= Math.PI * 2 - 1e-6) {
    // full ring: two half arcs
    const outer = `M${n(cx)} ${n(cy - r1)} A${n(r1)} ${n(r1)} 0 1 1 ${n(
      cx
    )} ${n(cy + r1)} A${n(r1)} ${n(r1)} 0 1 1 ${n(cx)} ${n(cy - r1)} Z`;
    if (r0 <= 0) return outer;
    return `${outer} M${n(cx)} ${n(cy - r0)} A${n(r0)} ${n(r0)} 0 1 0 ${n(
      cx
    )} ${n(cy + r0)} A${n(r0)} ${n(r0)} 0 1 0 ${n(cx)} ${n(cy - r0)} Z`;
  }
  const large = sweep > Math.PI ? 1 : 0;
  const p = (r: number, a: number) =>
    `${n(cx + r * Math.cos(a))} ${n(cy + r * Math.sin(a))}`;
  if (r0 <= 0) {
    return `M${n(cx)} ${n(cy)} L${p(r1, a0)} A${n(r1)} ${n(
      r1
    )} 0 ${large} 1 ${p(r1, a1)} Z`;
  }
  return `M${p(r1, a0)} A${n(r1)} ${n(r1)} 0 ${large} 1 ${p(r1, a1)} L${p(
    r0,
    a1
  )} A${n(r0)} ${n(r0)} 0 ${large} 0 ${p(r0, a0)} Z`;
}

function renderPie(
  model: ChartRenderModel,
  area: Rect,
  theme: ChartTheme,
  out: string[]
) {
  const doughnut = model.type === "doughnut";
  const rings = doughnut ? model.series : model.series.slice(0, 1);
  if (rings.length === 0) return;
  const opts = model.dataLabelOptions ?? {};
  const outside = !doughnut && opts.position === "outsideEnd";
  const cx = area.x + area.width / 2;
  const cy = area.y + area.height / 2;
  const radius = Math.max(
    4,
    Math.min(area.width, area.height) / 2 - (outside ? LABEL_SIZE + 10 : 4)
  );
  const hole = doughnut ? radius * DOUGHNUT_HOLE : 0;
  const ringW = (radius - hole) / rings.length;
  const labels: string[] = [];
  const outline = model.style?.seriesOutline ?? theme.sliceSeparator;
  const outlineW = model.style?.seriesOutlineWidth ?? 1;
  rings.forEach((s, ri) => {
    const r0 = hole + ri * ringW;
    const r1 = r0 + ringW;
    let total = 0;
    s.values.forEach((v) => {
      if (finite(v)) total += Math.abs(v);
    });
    if (total <= 0) return;
    let angle = -Math.PI / 2;
    const slices: string[] = [];
    s.values.forEach((v, i) => {
      if (!finite(v) || v === 0) return;
      const sweep = (Math.abs(v) / total) * Math.PI * 2;
      const color = pointColor(s, i);
      const own = pointOutline(s, i);
      const sliceLine = own === undefined ? outline : own;
      slices.push(
        `<path d="${arcPath(
          cx,
          cy,
          r0,
          r1,
          angle,
          angle + sweep
        )}" fill="${escapeXml(color)}" fill-rule="evenodd" stroke="${escapeXml(
          sliceLine ?? "none"
        )}" stroke-width="${outlineW}"/>`
      );
      if (model.dataLabels && labelVisible(model, s, i)) {
        const mid = angle + sweep / 2;
        let lr = doughnut ? (r0 + r1) / 2 : radius * 0.65;
        if (!doughnut && opts.position === "center") lr = radius * 0.5;
        if (!doughnut && opts.position === "insideEnd") lr = radius * 0.82;
        if (outside) lr = radius + 8;
        const lx = cx + lr * Math.cos(mid);
        let anchor: "start" | "middle" | "end" = "middle";
        if (outside) anchor = Math.cos(mid) >= 0 ? "start" : "end";
        labels.push(
          svgText(
            lx,
            cy + lr * Math.sin(mid),
            dataLabelText(model, s, i, v, {
              percent: Math.abs(v) / total,
            }),
            {
              size: LABEL_SIZE,
              fill: outside ? theme.text : "#ffffff",
              anchor,
              baseline: "central",
              family: theme.fontFamily,
            }
          )
        );
      }
      angle += sweep;
    });
    out.push(tagged(seriesEl(s, ri), slices, seriesFx(s)));
  });
  pushAll(out, labels);
}

// ---------------------------------------------------------------------------

export function hasChartData(model: ChartRenderModel) {
  return model.series.some((s) => s.values.some((v) => finite(v)));
}

/**
 * The model without what is not plotted: filtered / hidden series and the
 * points of hidden rows or filtered categories.
 */
function visibleModel(model: ChartRenderModel): ChartRenderModel {
  let m = model;
  if (m.series.some((s) => s.hidden)) {
    m = { ...m, series: m.series.filter((s) => !s.hidden) };
  }
  const hidden = m.hiddenPoints;
  if (hidden?.some(Boolean)) {
    const shown: number[] = [];
    const count = categoryCount(m);
    for (let i = 0; i < count; i += 1) if (!hidden[i]) shown.push(i);
    m = pickPoints(m, shown);
  }
  return inOrderOfDate(m);
}

/**
 * The model with these points only, in this order; `axis`: of the series
 * on this category axis, by default of all.
 */
function pickPoints(
  model: ChartRenderModel,
  order: number[],
  axis?: "primary" | "secondary"
): ChartRenderModel {
  const pick = <T>(arr: T[] | undefined): T[] | undefined =>
    arr && order.filter((i) => i < arr.length).map((i) => arr[i]);
  const pickDates = (dates: ChartRenderModel["categoryDates"]) =>
    dates && { ...dates, values: pick(dates.values) ?? [] };
  // waterfall totals and outlines follow their points
  const newIndex: number[] = [];
  order.forEach((from, to) => {
    newIndex[from] = to;
  });
  const pickErrors = (bars: ChartRenderSeries["errorBars"]) =>
    bars && {
      ...bars,
      plusValues: pick(bars.plusValues),
      minusValues: pick(bars.minusValues),
    };
  const pickOwn = <T>(own: Record<number, T> | undefined) =>
    own &&
    (Object.fromEntries(
      Object.entries(own)
        .map(([k, v]) => [newIndex[Number(k)], v] as const)
        .filter(([k]) => k != null)
    ) as Record<number, T>);
  return {
    ...model,
    ...(axis !== "secondary"
      ? {
          categories: pick(model.categories) ?? [],
          categoryDates: pickDates(model.categoryDates),
        }
      : {}),
    ...(axis !== "primary"
      ? {
          secondaryCategories: pick(model.secondaryCategories),
          secondaryCategoryDates: pickDates(model.secondaryCategoryDates),
        }
      : {}),
    waterfallTotals: model.waterfallTotals
      ?.map((i) => newIndex[i])
      .filter((i) => i != null),
    hiddenLegendPoints: model.hiddenLegendPoints
      ?.map((i) => newIndex[i])
      .filter((i) => i != null),
    series: model.series.map((s) =>
      (axis && (axis === "secondary") !== onOwnCategories(model, s)) ||
      isScattered(model, s)
        ? s
        : {
            ...s,
            values: pick(s.values) ?? [],
            labels: pick(s.labels),
            xValues: pick(s.xValues),
            pointColors: pick(s.pointColors),
            pointOutlines: pickOwn(s.pointOutlines),
            pointMarkers: pickOwn(s.pointMarkers),
            sizes: pick(s.sizes),
            connect: pick(s.connect),
            errorBars: pickErrors(s.errorBars),
            xErrorBars: pickErrors(s.xErrorBars),
          }
    ),
  };
}

/** The categories of a secondary category axis that is shown. */
function ownCategories(model: ChartRenderModel) {
  return model.secondaryCategoryAxis?.visible
    ? model.secondaryCategories
    : undefined;
}

/** Whether a series stands on a category axis of the secondary series. */
function onOwnCategories(model: ChartRenderModel, s: ChartRenderSeries) {
  return !!ownCategories(model) && onSecondary(model, s);
}

/**
 * Points of a date axis from the first date to the last; those without a
 * date or out of the axis' bounds are left out. Charts with a data table
 * keep a column for each category.
 */
function inOrderOfDate(model: ChartRenderModel): ChartRenderModel {
  return onDates(onDates(model, "primary"), "secondary");
}

function onDates(
  model: ChartRenderModel,
  axis: "primary" | "secondary"
): ChartRenderModel {
  const secondary = axis === "secondary";
  const field = secondary ? "secondaryCategoryDates" : "categoryDates";
  const dates = model[field];
  if (!dates) return model;
  const options = secondary
    ? model.secondaryCategoryAxis?.date
    : model.categoryAxisOptions?.date;
  const mine = (s: ChartRenderSeries) =>
    onOwnCategories(model, s) === secondary;
  const labels = secondary ? model.secondaryCategories : model.categories;
  const count = model.series.reduce(
    (most, s) => (mine(s) ? Math.max(most, s.values.length) : most),
    labels?.length ?? 0
  );
  const order = dates.values
    .map((date, i) => ({ date, i }))
    .filter(
      (x): x is { date: number; i: number } =>
        finite(x.date) && x.i < count && dateInBounds(x.date, options ?? {})
    )
    .sort((a, b) => a.date - b.date || a.i - b.i)
    .map((x) => x.i);
  if (!options || model.dataTable || !order.length)
    return { ...model, [field]: undefined };
  // (a shorter list would lose its place in another order)
  const filled = (values: (number | null)[]) =>
    Array.from({ length: count }, (_, i) => values[i] ?? null);
  return pickPoints(
    {
      ...model,
      series: model.series.map((s) =>
        mine(s) ? { ...s, values: filled(s.values) } : s
      ),
    },
    order,
    axis
  );
}

/** Render a chart model to a standalone SVG string. */
export function renderChartSvg(
  input: ChartRenderModel,
  width: number,
  height: number,
  theme: ChartTheme = chartThemes.light
) {
  const w = Math.max(1, Math.round(width));
  const h = Math.max(1, Math.round(height));
  const out: string[] = [];
  const model = visibleModel(input);
  const formats = model.formats ?? {};
  const chartArea = formats.chartArea;
  let chartFill = theme.background;
  if (chartArea?.fill !== undefined) chartFill = chartArea.fill ?? "none";
  let chartLine: string | null = theme.border;
  if (chartArea?.line !== undefined) chartLine = chartArea.line;
  out.push(
    rect(
      { x: 0.5, y: 0.5, width: w - 1, height: h - 1 },
      chartFill === "none" ? "transparent" : chartFill,
      `${
        chartLine
          ? ` stroke="${escapeXml(chartLine)}" stroke-width="${Number(
              chartArea?.lineWidth ?? 1
            )}"`
          : ""
      } data-chart-el="chartArea"`
    )
  );
  let area: Rect = {
    x: PAD,
    y: PAD,
    width: w - PAD * 2,
    height: h - PAD * 2,
  };
  const title = model.title?.trim();
  if (title) {
    const text = truncateText(title, w - PAD * 2, TITLE_SIZE);
    const f = formats.title;
    const tw = estimateTextWidth(text, TITLE_SIZE);
    const box: Rect = {
      x: w / 2 - tw / 2 - 4,
      y: PAD - 1,
      width: tw + 8,
      height: TITLE_SIZE + 7,
    };
    const titleOut: string[] = [];
    if (f?.fill || f?.line) {
      titleOut.push(
        rect(
          box,
          f.fill ?? "transparent",
          f.line ? ` stroke="${escapeXml(f.line)}" stroke-width="1"` : ""
        )
      );
    }
    titleOut.push(
      svgText(w / 2, PAD + TITLE_SIZE, text, {
        size: TITLE_SIZE,
        fill: f?.text ?? theme.text,
        anchor: "middle",
        weight: model.style?.titleBold ? "700" : undefined,
        family: theme.fontFamily,
      })
    );
    out.push(tagged("title", titleOut));
    if (!model.titleOverlay) {
      area = {
        ...area,
        y: area.y + TITLE_SIZE + 10,
        height: area.height - TITLE_SIZE - 10,
      };
    }
  }

  if (area.width > 20 && area.height > 20 && model.series.length > 0) {
    const legendStart = out.length;
    area = layoutLegend(model, area, theme, out);
    if (out.length > legendStart) {
      out.push(tagged("legend", out.splice(legendStart)));
    }
    const { type } = model;
    const lying =
      type === "bar" ||
      (type === "combo" && model.series.some((s) => s.type === "bar"));
    if (lying && model.dataTable && categoryCount(model) > 0)
      renderBarTable(model, area, theme, out);
    else if (isCategoryChart(type)) renderCombination(model, area, theme, out);
    else if (type === "scatter" || type === "bubble")
      renderXY(model, area, theme, out);
    else if (type === "radar") renderRadar(model, area, theme, out);
    else if (type === "waterfall") renderWaterfall(model, area, theme, out);
    else if (type === "histogram" || type === "pareto")
      renderHistogram(model, area, theme, out);
    else if (type === "boxWhisker") renderBoxWhisker(model, area, theme, out);
    else if (type === "funnel") renderFunnel(model, area, theme, out);
    else if (type === "stock") renderStock(model, area, theme, out);
    else renderPie(model, area, theme, out);
  }

  let body = decorateElements(out.join(""), formats);
  body = effectDefs(body) + body;
  const label = escapeXml(title || model.type);
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}" role="img" aria-label="${label}">${body}</svg>`;
}

export type { CategoryFrame };
