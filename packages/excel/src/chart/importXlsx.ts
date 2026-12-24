/**
 * Read a DrawingML chart part (xl/charts/chartN.xml) into a live TinySheet
 * chart object: column, bar, line, area, combo (several chart groups, with
 * a secondary axis), pie, doughnut, scatter, bubble, radar and stock
 * charts, with trendlines, error bars and data label options. Returns null
 * for chart families the renderer cannot draw (surface, pie-of-pie, 3-D
 * only variants...), so the importer can fall back to a static image.
 * Office 2016 chart types live in chartex parts (./chartEx.ts).
 */
import type {
  Chart,
  ChartCategoryAxisOptions,
  ChartDateAxisOptions,
  ChartTimeUnit,
  ChartDataLabelOptions,
  ChartElementFormat,
  ChartErrorBars,
  ChartGrouping,
  ChartLegendPosition,
  ChartMarker,
  ChartMarkerSymbol,
  ChartRange,
  ChartSeries,
  ChartSeriesType,
  ChartTrendline,
  ChartType,
  ChartSecondaryCategoryAxis,
  ChartTickLabelPosition,
  ChartTitleKey,
  ChartValueAxisOptions,
} from "@lofcz/tinysheet-core";
import {
  chartGroupKey,
  chartSecondaryCrossings,
  defaultTickLabelPosition,
  LABELS_AT,
} from "@lofcz/tinysheet-core";
import { readLegendEntries } from "./legendEntries";
import { child, children, find, findAll, parseXml, val, XmlNode } from "./xml";
import { readEffects } from "./effectsXml";
import { explicitColor, shapeFormat, textFormat } from "./elementFormats";
import { colorIn, DEFAULT_THEME_COLORS, ThemeColors } from "../shapes/color";
import { readDash } from "../shapes/importXlsx";
import { BlankBudget, blankBudget, pointIndex, pointList } from "./pointList";

export type ImportedChart = Omit<
  Chart,
  "id" | "left" | "top" | "width" | "height"
>;

const SUPPORTED: Record<string, ChartType> = {
  barChart: "column",
  bar3DChart: "column",
  lineChart: "line",
  line3DChart: "line",
  areaChart: "area",
  area3DChart: "area",
  pieChart: "pie",
  pie3DChart: "pie",
  doughnutChart: "doughnut",
  scatterChart: "scatter",
  radarChart: "radar",
  bubbleChart: "bubble",
  stockChart: "stock",
};

/** Groups that can be combined into a combo chart. */
const COMBINABLE: Record<string, ChartSeriesType> = {
  barChart: "column",
  bar3DChart: "column",
  lineChart: "line",
  line3DChart: "line",
  areaChart: "area",
  area3DChart: "area",
};

/**
 * A CT_Boolean child: `missing` without the element, true when it is there
 * without a value (its default), else what the xsd:boolean says.
 */
function flag(node: XmlNode | undefined, name: string, missing: boolean) {
  const el = child(node, name);
  if (!el) return missing;
  return !isOff(el.attrs.val);
}

const isOff = (value: string | undefined) => value === "0" || value === "false";

/** Fill colour of a shape (area/bar fill, else its outline for lines). */
function shapeColor(
  spPr: XmlNode | undefined,
  preferLine: boolean,
  theme: ThemeColors
) {
  const fill = colorIn(child(spPr, "solidFill"), theme)?.color;
  const lineFill = colorIn(child(spPr, "ln", "solidFill"), theme)?.color;
  return preferLine ? (lineFill ?? fill) : (fill ?? lineFill);
}

function richText(node: XmlNode | undefined): string {
  if (!node) return "";
  return findAll(node, "t")
    .map((t) => t.text)
    .join("")
    .trim();
}

function cachePoints(
  cache: XmlNode | undefined,
  blanks: BlankBudget
): string[] {
  if (!cache) return [];
  const count = parseInt(val(cache, "ptCount") ?? "", 10);
  const points: { index: number; value: string }[] = [];
  children(cache, "pt").forEach((pt, i) => {
    const index = pt.attrs.idx == null ? i : pointIndex(pt.attrs.idx);
    if (index != null)
      points.push({ index, value: child(pt, "v")?.text ?? "" });
  });
  return pointList(points, Number.isFinite(count) ? count : 0, blanks);
}

type DataSource = {
  ref?: string;
  /** c15:fullRef: the whole range of a reference the Chart Filters cut. */
  fullRef?: string;
  cache: string[];
};

/** `c:cat` / `c:val` / `c:xVal` / `c:yVal` / `c:bubbleSize` data source. */
function dataSource(
  node: XmlNode | undefined,
  blanks: BlankBudget
): DataSource | undefined {
  if (!node) return undefined;
  const ref = child(node, "numRef") ?? child(node, "strRef");
  if (ref) {
    const cache = child(ref, "numCache") ?? child(ref, "strCache");
    const full = find(child(ref, "extLst"), "sqref")?.text.trim();
    return {
      ref: child(ref, "f")?.text.trim(),
      cache: cachePoints(cache, blanks),
      ...(full ? { fullRef: full } : {}),
    };
  }
  const multi = child(node, "multiLvlStrRef");
  if (multi) {
    // Multi-level categories: keep the innermost level's labels.
    const lvl = find(multi, "lvl");
    return {
      ref: child(multi, "f")?.text.trim(),
      cache: cachePoints(lvl, blanks),
    };
  }
  const lit = child(node, "numLit") ?? child(node, "strLit");
  if (lit) return { cache: cachePoints(lit, blanks) };
  return undefined;
}

function toNumber(text: string): number | null {
  if (text == null || text.trim() === "") return null;
  const n = Number(text);
  return Number.isFinite(n) ? n : null;
}

export type ImportChartOptions = {
  /** Resolve an A1 reference (`Sheet1!$A$1:$A$4`) to a range, or null. */
  resolveRange: (ref: string) => ChartRange | null;
  /** The workbook theme's colours (default: the Office theme's). */
  theme?: ThemeColors;
};

type ReadOptions = ImportChartOptions & {
  blanks: BlankBudget;
  theme: ThemeColors;
  /** Whether a series without c:smooth is smoothed. */
  smooth: boolean;
};

function numberVal(node: XmlNode | undefined, ...path: string[]) {
  const raw = val(node, ...path);
  if (raw == null) return undefined;
  const n = parseFloat(raw);
  return Number.isFinite(n) ? n : undefined;
}

const TREND_TYPES: Record<string, ChartTrendline["type"]> = {
  linear: "linear",
  exp: "exponential",
  log: "logarithmic",
  poly: "polynomial",
  power: "power",
  movingAvg: "movingAverage",
};

function readTrendline(
  node: XmlNode,
  theme: ThemeColors
): ChartTrendline | null {
  const type = TREND_TYPES[val(node, "trendlineType") ?? "linear"];
  if (!type) return null;
  const t: ChartTrendline = { type };
  const order = numberVal(node, "order");
  const period = numberVal(node, "period");
  const forward = numberVal(node, "forward");
  const backward = numberVal(node, "backward");
  const intercept = numberVal(node, "intercept");
  if (type === "polynomial") t.order = order ?? 2;
  if (type === "movingAverage") t.period = period ?? 2;
  if (forward) t.forward = forward;
  if (backward) t.backward = backward;
  if (intercept != null) t.intercept = intercept;
  if (flag(node, "dispEq", false)) t.displayEquation = true;
  if (flag(node, "dispRSqr", false)) t.displayRSquared = true;
  const name = child(node, "name")?.text;
  if (name) t.name = name;
  const color = shapeColor(child(node, "spPr"), true, theme);
  if (color) t.color = color;
  return t;
}

const ERR_TYPES: Record<string, ChartErrorBars["type"]> = {
  fixedVal: "fixed",
  percentage: "percentage",
  stdDev: "stdDev",
  stdErr: "stdErr",
  cust: "custom",
};

function readErrorBars(
  nodes: XmlNode[],
  direction: "x" | "y",
  opts: ReadOptions
): ChartSeries["errorBars"] | undefined {
  const node = nodes.find((n) => (val(n, "errDir") ?? "y") === direction);
  if (!node) return undefined;
  const type = ERR_TYPES[val(node, "errValType") ?? "fixedVal"];
  if (!type) return undefined;
  const out: NonNullable<ChartSeries["errorBars"]> = { type };
  const include = val(node, "errBarType");
  if (include === "plus" || include === "minus") out.include = include;
  if (flag(node, "noEndCap", false)) out.endCap = false;
  const value = numberVal(node, "val");
  if (value != null) out.value = value;
  if (type === "custom") {
    (["plus", "minus"] as const).forEach((side) => {
      const src = dataSource(child(node, side), opts.blanks);
      const range = src?.ref ? opts.resolveRange(src.ref) : null;
      if (range) out[side] = range;
    });
  }
  const color = shapeColor(child(node, "spPr"), true, opts.theme);
  if (color) out.color = color;
  return out;
}

type ReadSeries = ChartSeries & {
  hiddenPoints?: number[];
  /** The only labelled point (c:dLbl), when one is. */
  lastLabel?: number;
  /** Number of points (the values' cache). */
  pointCount?: number;
};

/**
 * Indices of the cells of `full` that `shown` (a union of parts) omits.
 * A series is one row or column; a block (no chart has one) omits nothing.
 */
function hiddenPoints(full: ChartRange, shown: ChartRange): number[] {
  const vertical = full.column[0] === full.column[1];
  if (!vertical && full.row[0] !== full.row[1]) return [];
  const [start, end] = vertical ? full.row : full.column;
  const parts: [number, number][] = [shown, ...(shown.areas ?? [])]
    .filter((a) => {
      const [line, across] = vertical
        ? [full.column[0], a.column]
        : [full.row[0], a.row];
      return (
        a.sheetId === full.sheetId && line >= across[0] && line <= across[1]
      );
    })
    .map((a) => (vertical ? a.row : a.column))
    .sort((a, b) => a[0] - b[0]);
  const out: number[] = [];
  let next = start;
  parts.forEach(([from, to]) => {
    for (; next < from && next <= end; next += 1) out.push(next - start);
    next = Math.max(next, to + 1);
  });
  for (; next <= end; next += 1) out.push(next - start);
  return out;
}

const MARKERS = new Set<string>([
  "circle",
  "square",
  "diamond",
  "triangle",
  "x",
  "star",
  "dot",
  "dash",
  "plus",
]);

/** The order in which Excel gives series their automatic markers. */
const AUTO_MARKERS: ChartMarkerSymbol[] = [
  "diamond",
  "square",
  "triangle",
  "x",
  "star",
  "circle",
  "plus",
  "dot",
  "dash",
];

/** What a c:marker says; `automatic`: its symbol if it does not say one. */
function readMarker(
  node: XmlNode | undefined,
  automatic: ChartMarkerSymbol | undefined,
  color: string | undefined,
  theme: ThemeColors
): ChartMarker {
  const out: ChartMarker = {};
  const symbol = val(node, "symbol") ?? "";
  if (MARKERS.has(symbol)) out.symbol = symbol as ChartMarkerSymbol;
  else if (automatic) out.symbol = automatic;
  const size = numberVal(node, "size");
  if (size != null) out.size = Math.min(72, Math.max(2, size));
  const spPr = child(node, "spPr");
  const ln = child(spPr, "ln");
  const fill = colorIn(child(spPr, "solidFill"), theme)?.color;
  const line = colorIn(child(ln, "solidFill"), theme)?.color;
  if (child(spPr, "noFill")) out.fill = null;
  else if (fill) out.fill = fill;
  if (child(ln, "noFill")) out.line = null;
  else if (line) out.line = line;
  const width = Number(ln?.attrs.w) / 12700;
  if (out.line && width > 0)
    out.lineWidth = Math.min(1584, Math.round(width * 100) / 100);
  return out;
}

/** Without what markers have anyway: a circle in the colour of the series. */
function withoutUsual(marker: ChartMarker, color: string | undefined) {
  const out = { ...marker };
  const same = (c: string | null | undefined) =>
    !!c && c.toUpperCase() === color?.toUpperCase();
  if (out.symbol === "circle") delete out.symbol;
  if (out.size === 5) delete out.size;
  if (same(out.fill)) delete out.fill;
  if (same(out.line) && out.fill === undefined) delete out.line;
  if (!out.line || out.lineWidth === 0.75) delete out.lineWidth;
  return out;
}

function readSeries(
  ser: XmlNode,
  type: ChartType,
  opts: ReadOptions
): ReadSeries {
  const series: ReadSeries = { values: null };
  const tx = child(ser, "tx");
  if (tx) {
    const strRef = child(tx, "strRef");
    if (strRef) {
      const f = child(strRef, "f")?.text.trim();
      const range = f ? opts.resolveRange(f) : null;
      if (range) series.nameRef = range;
      const cached = cachePoints(child(strRef, "strCache"), opts.blanks).join(
        " "
      );
      if (cached) series.cache = { ...series.cache, name: cached };
      if (!range && cached) series.name = cached;
    } else {
      const literal = child(tx, "v")?.text;
      if (literal != null) series.name = literal;
    }
  }
  const spPr = child(ser, "spPr");
  const color = shapeColor(
    spPr,
    type === "line" || type === "scatter" || type === "radar",
    opts.theme
  );
  if (color && type !== "stock") series.color = color;
  if (type === "stock") {
    const marker = shapeColor(child(ser, "marker", "spPr"), false, opts.theme);
    if (marker) series.color = marker;
  }
  const lineLike = type === "line" || type === "scatter" || type === "radar";
  if (lineLike && spPr && child(spPr, "ln", "noFill")) series.lines = false;
  else if (lineLike) {
    const ln = child(spPr, "ln");
    const width = Number(ln?.attrs.w) / 12700;
    if (width > 0 && Math.abs(width - 2.25) > 0.005)
      series.lineWidth = Math.min(1584, Math.round(width * 100) / 100);
    const dash = readDash(ln);
    if (dash && dash !== "solid") series.lineDash = dash;
  }
  // outline of bars / slices / areas / bubbles: none (<a:ln><a:noFill/>)
  // or an explicit colour
  const outlineOf = (sp: XmlNode | undefined) => {
    if (!sp) return undefined;
    if (child(sp, "ln", "noFill")) return null;
    return explicitColor(child(sp, "ln", "solidFill"), opts.theme);
  };
  if (!lineLike && type !== "stock") {
    const outline = outlineOf(spPr);
    if (outline !== undefined) series.outline = outline;
  }
  const effects = readEffects(spPr, opts.theme);
  if (effects) series.effects = effects;

  const points: { index: number; value: string }[] = [];
  const pointOutlines: Record<number, string | null> = {};
  children(ser, "dPt").forEach((dPt) => {
    const idx = pointIndex(val(dPt, "idx"));
    if (idx == null) return;
    const c = shapeColor(child(dPt, "spPr"), false, opts.theme);
    if (c) points.push({ index: idx, value: c });
    if (!lineLike) {
      const line = outlineOf(child(dPt, "spPr"));
      if (line !== undefined && line !== series.outline) {
        pointOutlines[idx] = line;
      }
    }
  });
  if (Object.keys(pointOutlines).length) series.pointOutlines = pointOutlines;
  if (points.length) {
    series.pointColors = pointList(points, 0, opts.blanks);
  }

  // labels on one point only (Quick Layout 6: the last category)
  const serLabels = child(ser, "dLbls");
  const pointLabels = children(serLabels, "dLbl").filter(anyLabelShown);
  if (pointLabels.length === 1 && !anyLabelShown(serLabels)) {
    series.lastLabel = parseInt(val(pointLabels[0], "idx") ?? "-1", 10);
    const values = child(ser, "val") ?? child(ser, "yVal");
    const count = parseInt(
      val(values, "numRef", "numCache", "ptCount") ??
        val(values, "numLit", "ptCount") ??
        "",
      10
    );
    if (Number.isFinite(count)) series.pointCount = count;
  }

  if (lineLike) {
    const look = child(ser, "marker");
    const symbol = val(look, "symbol");
    // Excel chooses by the number of the series where the file does not say
    const automatic = AUTO_MARKERS[Number(val(ser, "idx") ?? 0) % 9];
    const { color } = series;
    const marker = readMarker(look, automatic, color, opts.theme);
    series.markers = symbol !== "none";
    if (series.markers) {
      const own = withoutUsual(marker, color);
      if (Object.keys(own).length) series.marker = own;
      const pointMarkers: Record<number, ChartMarker | null> = {};
      children(ser, "dPt").forEach((dPt) => {
        const idx = pointIndex(val(dPt, "idx"));
        const node = child(dPt, "marker");
        if (idx == null || !node) return;
        const point =
          val(node, "symbol") === "none"
            ? null
            : { ...marker, ...readMarker(node, undefined, color, opts.theme) };
        if (JSON.stringify(point) !== JSON.stringify(marker))
          pointMarkers[idx] = point && withoutUsual(point, color);
      });
      if (Object.keys(pointMarkers).length) series.pointMarkers = pointMarkers;
    }
  }

  if (
    (type === "line" || type === "scatter") &&
    flag(ser, "smooth", opts.smooth)
  )
    series.smooth = true;

  const trendlines = children(ser, "trendline")
    .map((t) => readTrendline(t, opts.theme))
    .filter((t): t is ChartTrendline => !!t);
  if (trendlines.length) series.trendlines = trendlines;
  const bars = children(ser, "errBars");
  const errorBars = readErrorBars(bars, "y", opts);
  if (errorBars) series.errorBars = errorBars;
  const xErrorBars = readErrorBars(bars, "x", opts);
  // (horizontal bars have no other error bars than theirs)
  if (xErrorBars && ser.children.some((c) => c.name === "yVal"))
    series.xErrorBars = xErrorBars;
  else if (xErrorBars && !errorBars) series.errorBars = xErrorBars;

  const cat = dataSource(child(ser, "cat") ?? child(ser, "xVal"), opts.blanks);
  const values = dataSource(
    child(ser, "val") ?? child(ser, "yVal"),
    opts.blanks
  );
  // a reference cut by the Chart Filters: the whole range, and the points
  // left out become hidden categories
  const whole = (src: DataSource) =>
    src.fullRef ? opts.resolveRange(src.fullRef) : null;
  if (cat) {
    const full = whole(cat);
    const range = full ?? (cat.ref ? opts.resolveRange(cat.ref) : null);
    if (range) series.categories = range;
    if (cat.cache.length && !full)
      series.cache = { ...series.cache, categories: cat.cache };
  }
  if (values) {
    const full = whole(values);
    const shown = values.ref ? opts.resolveRange(values.ref) : null;
    series.values = full ?? shown;
    if (full && shown) {
      const hidden = hiddenPoints(full, shown);
      if (hidden.length && hidden.length <= opts.blanks.left) {
        opts.blanks.left -= hidden.length;
        series.hiddenPoints = hidden;
      }
    }
    if (values.cache.length && !full)
      series.cache = { ...series.cache, values: values.cache.map(toNumber) };
  }
  const sizes = dataSource(child(ser, "bubbleSize"), opts.blanks);
  if (sizes) {
    const range =
      whole(sizes) ?? (sizes.ref ? opts.resolveRange(sizes.ref) : null);
    if (range) series.sizes = range;
    if (sizes.cache.length)
      series.cache = { ...series.cache, sizes: sizes.cache.map(toNumber) };
  }
  return series;
}

/** The text of a c:title, and the cells it shows. */
function readTitle(
  node: XmlNode | undefined,
  opts: Pick<ReadOptions, "blanks" | "resolveRange">
) {
  const text = richText(child(node, "tx"));
  if (text) return { text };
  const linked = child(node, "tx", "strRef");
  const f = child(linked, "f")?.text.trim();
  return {
    text: cachePoints(child(linked, "strCache"), opts.blanks).join(" "),
    ref: (f && opts.resolveRange(f)) || undefined,
  };
}

function legendPosition(chart: XmlNode): ChartLegendPosition {
  const legend = child(chart, "legend");
  if (!legend) return "none";
  switch (val(legend, "legendPos")) {
    case "l":
      return "left";
    case "t":
      return "top";
    case "b":
      return "bottom";
    default:
      return "right";
  }
}

/**
 * Format Axis › Number: an own format code (sourceLinked="0"); linked to
 * source (the default) keeps nothing, the cells' formats apply.
 */
function axisNumberFormat(axis: XmlNode | undefined) {
  const fmt = child(axis, "numFmt");
  const code = fmt?.attrs.formatCode;
  if (!fmt || !code || !isOff(fmt.attrs.sourceLinked)) return undefined;
  return { numberFormat: code, sourceLinked: false };
}

function axisBounds(axis: XmlNode | undefined) {
  const min = numberVal(axis, "scaling", "min");
  const max = numberVal(axis, "scaling", "max");
  const majorUnit = numberVal(axis, "majorUnit");
  const minorUnit = numberVal(axis, "minorUnit");
  const logBase = numberVal(axis, "scaling", "logBase");
  const scale = {
    ...(min != null ? { min } : {}),
    ...(max != null ? { max } : {}),
    ...(majorUnit != null ? { majorUnit } : {}),
    ...(minorUnit != null && minorUnit > 0 ? { minorUnit } : {}),
    ...(logBase != null && logBase >= 2 && logBase <= 1000 ? { logBase } : {}),
  };
  return Object.keys(scale).length ? scale : undefined;
}

/**
 * The order of an axis and where the axis across it crosses, which that
 * other axis holds (c:crosses, c:crossesAt).
 */
function axisCrossing(
  axis: XmlNode | undefined,
  across: XmlNode | undefined
): Pick<ChartValueAxisOptions, "reversed" | "crosses" | "crossesAt"> {
  const crosses = val(across, "crosses");
  const at = numberVal(across, "crossesAt");
  return {
    ...(val(axis, "scaling", "orientation") === "maxMin"
      ? { reversed: true }
      : {}),
    ...(crosses === "min" || crosses === "max" ? { crosses } : {}),
    ...(at != null ? { crossesAt: at } : {}),
  };
}

const LABEL_POSITIONS = ["nextTo", "low", "high", "none"] as const;

/** Where an axis' labels stand, unless that is the usual place. */
function labelPosition(
  axis: XmlNode | undefined,
  usual: ChartTickLabelPosition
) {
  const node = child(axis, "tickLblPos");
  const position =
    LABEL_POSITIONS.find((p) => p === node?.attrs.val) ?? "nextTo";
  return axis && position !== usual ? { labelPosition: position } : {};
}

const TIME_UNITS: ChartTimeUnit[] = ["days", "months", "years"];

/** Units and bounds of a c:dateAx; a c:catAx that is a text axis by choice. */
function axisType(axis: XmlNode | undefined): ChartCategoryAxisOptions {
  const auto = flag(axis, "auto", true);
  if (axis?.name !== "dateAx") {
    const interval = numberVal(axis, "tickLblSkip");
    return {
      ...(axis?.name === "catAx" && !auto ? { text: true } : {}),
      ...(interval != null && interval >= 1
        ? { labelInterval: Math.round(interval) }
        : {}),
    };
  }
  const unit = (name: string) => {
    const node = child(axis, name);
    if (!node) return undefined;
    return TIME_UNITS.find((u) => u === (node.attrs.val ?? "days"));
  };
  const date: ChartDateAxisOptions = {
    baseUnit: unit("baseTimeUnit"),
    majorUnit: numberVal(axis, "majorUnit"),
    majorTimeUnit: unit("majorTimeUnit"),
    minorUnit: numberVal(axis, "minorUnit"),
    minorTimeUnit: unit("minorTimeUnit"),
    min: numberVal(axis, "scaling", "min"),
    max: numberVal(axis, "scaling", "max"),
    auto: auto ? undefined : false,
  };
  return {
    date: Object.fromEntries(
      Object.entries(date).filter(([, v]) => v !== undefined)
    ),
  };
}

/**
 * The secondary category axis, as far as it differs from what a chart has
 * without one: hidden, as the primary axis, the value axis across from the
 * primary one.
 */
function secondaryCategory(
  axis: XmlNode | undefined,
  valueAxis: XmlNode | undefined,
  primary: ChartCategoryAxisOptions,
  usualFor: (reversed?: boolean) => ReturnType<typeof chartSecondaryCrossings>,
  between: string,
  title: string
): ChartSecondaryCategoryAxis | undefined {
  if (!axis) return undefined;
  const visible = !flag(axis, "delete", false);
  const {
    reversed = false,
    crosses,
    crossesAt,
  } = axisCrossing(axis, valueAxis);
  const { date, text, labelInterval } = axisType(axis);
  const usual = usualFor();
  // the place where the other axis stands follows the direction of this one
  const onCategories =
    reversed === usual.reversed
      ? usual.onCategories
      : usualFor(reversed).onCategories;
  // zero is no category: the axis crosses at the first
  const at = crossesAt == null ? (crosses ?? "min") : undefined;
  const crossBetween = val(valueAxis, "crossBetween");
  const out: ChartSecondaryCategoryAxis = {
    ...(visible ? { visible } : {}),
    ...(title ? { title } : {}),
    ...(child(axis, "majorGridlines") ? { gridlines: true } : {}),
    ...(child(axis, "minorGridlines") ? { minorGridlines: true } : {}),
    ...(reversed !== usual.reversed ? { reversed } : {}),
    ...(at && at !== onCategories ? { crosses: at } : {}),
    ...(crossesAt != null ? { crossesAt } : {}),
    ...((crossBetween === "between" || crossBetween === "midCat") &&
    crossBetween !== between
      ? { crossBetween }
      : {}),
    ...labelPosition(axis, "nextTo"),
    ...axisNumberFormat(axis),
    ...(text ? { text } : {}),
    ...(labelInterval ? { labelInterval } : {}),
    ...(date &&
    (visible || JSON.stringify(date) !== JSON.stringify(primary.date))
      ? { date }
      : {}),
  };
  return Object.keys(out).length ? out : undefined;
}

/** Scale, order, crossing and number format of a value axis. */
function valueAxisOptions(
  axis: XmlNode | undefined,
  across: XmlNode | undefined
): ChartValueAxisOptions | undefined {
  const options = {
    ...axisBounds(axis),
    ...axisCrossing(axis, across),
    ...axisNumberFormat(axis),
  };
  return Object.keys(options).length ? options : undefined;
}

const POSITIONS: Record<string, ChartDataLabelOptions["position"]> = {
  ctr: "center",
  inEnd: "insideEnd",
  inBase: "insideBase",
  outEnd: "outsideEnd",
  t: "above",
  b: "below",
  l: "left",
  r: "right",
  bestFit: "bestFit",
};

function readLabelOptions(dLbls: XmlNode | undefined) {
  if (!dLbls) return undefined;
  const o: ChartDataLabelOptions = {};
  if (!flag(dLbls, "showVal", true)) o.showValue = false;
  if (flag(dLbls, "showCatName", false)) o.showCategory = true;
  if (flag(dLbls, "showSerName", false)) o.showSeriesName = true;
  if (flag(dLbls, "showPercent", false)) o.showPercent = true;
  const pos = POSITIONS[val(dLbls, "dLblPos") ?? ""];
  if (pos) o.position = pos;
  const fmt = child(dLbls, "numFmt")?.attrs.formatCode;
  if (
    fmt &&
    fmt !== "General" &&
    !["1", "true"].includes(child(dLbls, "numFmt")!.attrs.sourceLinked)
  )
    o.numberFormat = fmt;
  const sep = child(dLbls, "separator")?.text;
  if (sep != null && sep !== "") o.separator = sep;
  return Object.keys(o).length ? o : undefined;
}

function anyLabelShown(dLbls: XmlNode | undefined) {
  return ["showVal", "showCatName", "showSerName", "showPercent"].some((k) =>
    flag(dLbls, k, false)
  );
}

/** Parse chart XML; null when the chart type is not supported. */
export function importChartXml(
  xml: string,
  options: ImportChartOptions
): ImportedChart | null {
  const root = parseXml(xml);
  const chart = find(root, "chart");
  const plot = child(chart, "plotArea");
  const opts: ReadOptions = {
    ...options,
    blanks: blankBudget(),
    theme: options.theme ?? DEFAULT_THEME_COLORS,
    smooth: !!val(plot, "scatterChart", "scatterStyle")?.startsWith("smooth"),
  };
  if (!chart || !plot) return null;
  const allGroups = plot.children.filter((c) => c.name.endsWith("Chart"));
  if (allGroups.length === 0 || !SUPPORTED[allGroups[0].name]) return null;
  // the axes of the first bars, lines or areas are the primary ones
  const first = allGroups.find((g) => COMBINABLE[g.name]) ?? allGroups[0];
  let type = SUPPORTED[first.name];
  const isBar = (g: XmlNode) =>
    /^bar(3D)?Chart$/.test(g.name) && val(g, "barDir") === "bar";
  if (isBar(first)) type = "bar";

  // Combination charts: several bar / line / area groups, or groups on a
  // secondary axis. The value axis of the first group is the primary one.
  const valAxes = children(plot, "valAx");
  const primaryAxisIds = children(first, "axId").map((a) => a.attrs.val);
  const isSecondary = (g: XmlNode) => {
    const ids = children(g, "axId").map((a) => a.attrs.val);
    return ids.length > 0 && !ids.every((id) => primaryAxisIds.includes(id));
  };
  // the prices of a stock chart with volume are lines over its columns
  // and scatter series stand over other groups
  const xyOver = (g: XmlNode) =>
    g.name === "scatterChart" && !!COMBINABLE[first.name];
  const kindOf = (g: XmlNode): ChartSeriesType | undefined => {
    if (xyOver(g) || (g.name === "stockChart" && first.name === "barChart"))
      return "line";
    return isBar(g) ? "bar" : COMBINABLE[g.name];
  };
  const groups = allGroups.filter((g) => SUPPORTED[g.name]);
  const kinds = new Set(groups.map(kindOf).filter(Boolean));
  const combinable = groups.every(kindOf);
  const combo = combinable && kinds.size > 1;
  if (combo) type = "combo";

  const out: ImportedChart = { type, series: [] };
  const groupingOf = (g: XmlNode): ChartGrouping => {
    const raw = val(g, "grouping");
    return raw === "stacked" || raw === "percentStacked" ? raw : "clustered";
  };
  if (
    type === "column" ||
    type === "bar" ||
    type === "line" ||
    type === "area" ||
    type === "combo"
  ) {
    out.grouping = groupingOf(first);
    // the other groups of a combination stack for themselves
    const groupings: NonNullable<Chart["groupings"]> = {};
    if (combinable) {
      const first = chartGroupKey(kindOf(groups[0])!, false);
      groups.forEach((g) => {
        if (xyOver(g)) return;
        const key = chartGroupKey(kindOf(g)!, isSecondary(g));
        if (key !== first && groupingOf(g) !== out.grouping)
          groupings[key] ??= groupingOf(g);
      });
    }
    if (Object.keys(groupings).length) out.groupings = groupings;
  }

  const used = combinable ? groups : [first];
  const all: ReadSeries[] = [];
  const orders: number[] = [];
  used.forEach((g) => {
    const gType: ChartType = combinable ? kindOf(g)! : type;
    const secondary = combinable && isSecondary(g);
    // series hidden by the Chart Filters live in a c15 extension
    const filtered = children(child(g, "extLst"), "ext").flatMap((ext) =>
      ext.children
        .filter((c) => /^filtered\w+Series$/.test(c.name))
        .map((c) => child(c, "ser"))
        .filter((s): s is XmlNode => !!s)
    );
    const read = (ser: XmlNode, hidden: boolean) => {
      const s = readSeries(ser, gType, opts);
      if (combo) s.type = kindOf(g);
      if (combo && xyOver(g)) s.scatter = true;
      if (secondary) s.secondary = true;
      if (hidden) s.filtered = true;
      const order = parseInt(val(ser, "order") ?? "", 10);
      orders.push(Number.isFinite(order) ? order : all.length);
      all.push(s);
    };
    children(g, "ser").forEach((ser) => read(ser, false));
    filtered.forEach((ser) => read(ser, true));
  });
  // plot order (filtered series were read after the others)
  if (all.some((s) => s.filtered)) {
    const sorted = all
      .map((s, i) => ({ s, o: orders[i], i }))
      .sort((a, b) => a.o - b.o || a.i - b.i)
      .map((e) => e.s);
    all.splice(0, all.length, ...sorted);
  }

  // a series' own labels stand before those of its group
  let shownLabels =
    used
      .flatMap((g) => children(g, "ser"))
      .map((ser) => child(ser, "dLbls"))
      .find(anyLabelShown) ??
    used.map((g) => child(g, "dLbls")).find(anyLabelShown);
  // every series labelled on its last point only
  const lastOnly =
    !shownLabels &&
    all.length > 0 &&
    all.every(
      (s) =>
        s.lastLabel != null &&
        s.lastLabel >= 0 &&
        s.lastLabel === (s.pointCount ?? s.lastLabel + 1) - 1
    );
  if (lastOnly) {
    const ser0 = used
      .flatMap((g) => children(g, "ser"))
      .map((x) => children(child(x, "dLbls"), "dLbl").find(anyLabelShown))
      .find(Boolean);
    shownLabels = ser0;
  }
  let anyMarker = false;
  let anyLines = false;
  // columns and areas of a combination have neither
  const lined = all.filter((s) => !combo || s.type === "line");
  const webbed =
    type === "radar" &&
    val(first, "radarStyle") !== "filled" &&
    lined.length > 0;
  lined.forEach((s) => {
    if (s.markers !== false) anyMarker = true;
    if (s.lines !== false) anyLines = true;
  });
  all.forEach((s) => {
    const clean: ChartSeries & Record<string, unknown> = { ...s };
    delete clean.markers;
    delete clean.lines;
    delete clean.hiddenPoints;
    delete clean.lastLabel;
    delete clean.pointCount;
    out.series.push(clean);
  });
  const hiddenCats = all.find((s) => s.hiddenPoints?.length)?.hiddenPoints;
  if (hiddenCats) out.hiddenCategories = hiddenCats;
  if (shownLabels) out.dataLabels = true;
  const labelOptions = readLabelOptions(shownLabels);
  if (labelOptions || lastOnly) {
    out.dataLabelOptions = {
      ...labelOptions,
      ...(lastOnly ? { lastPointOnly: true } : {}),
    };
  }

  // Office draws lines and markers unless a series has none: c:marker of the
  // group is ignored, and every c:scatterStyle has both ([MS-OI29500]
  // 2.1.1495, 2.1.1594)
  if (type === "line" || type === "combo")
    out.markers = lined.length === 0 || anyMarker;
  // what a series has unlike the others
  if (type === "line" || type === "combo" || type === "scatter" || webbed) {
    if (type === "scatter") {
      out.markers = anyMarker;
      out.scatterLines = anyLines;
    }
    const lines = type !== "scatter" || !!out.scatterLines;
    all.forEach((s, i) => {
      if (!lined.includes(s)) return;
      const markers = s.markers !== false;
      const usual = webbed ? anyMarker : out.markers;
      if (markers !== usual) out.series[i].markers = markers;
      if (lines && s.lines === false) out.series[i].lines = false;
    });
  }
  // bars: gap and overlap, where they are not what a chart has anyway
  used.forEach((g) => {
    if (!/^bar(3D)?Chart$/.test(g.name)) return;
    const secondary = combinable && isSecondary(g);
    const stacked = groupingOf(g) !== "clustered";
    const within = (v: number, least: number, most: number) =>
      Math.min(most, Math.max(least, v));
    const gap = within(numberVal(g, "gapWidth") ?? 150, 0, 500);
    if (gap !== 150) out[secondary ? "secondaryGapWidth" : "gapWidth"] = gap;
    // without the element bars stand side by side, stacked ones too
    const overlap = within(numberVal(g, "overlap") ?? 0, -100, 100);
    // (3-D bars have no overlap: stacked ones lie on each other)
    if (g.name === "barChart" && overlap !== (stacked ? 100 : 0))
      out[secondary ? "secondaryOverlap" : "overlap"] = overlap;
  });
  if (type === "radar") {
    const style = val(first, "radarStyle") ?? "marker";
    if (style === "filled") out.radarStyle = "filled";
    else if (style === "standard" || !anyMarker) out.radarStyle = "line";
    else out.radarStyle = "marker";
  }
  if (type === "bubble") {
    const scale = numberVal(first, "bubbleScale");
    if (scale != null && scale !== 100) out.bubbleScale = scale;
  }
  if (type === "stock") {
    out.stockVariant =
      child(first, "upDownBars") || all.length >= 4 ? "ohlc" : "hlc";
  }
  if (child(first, "varyColors"))
    out.varyColors = flag(first, "varyColors", true);

  // Titles
  const titleNode = child(chart, "title");
  const links: NonNullable<Chart["titleLinks"]> = {};
  const readLinked = (key: ChartTitleKey, node: XmlNode | undefined) => {
    const { text, ref } = readTitle(node, opts);
    if (ref) links[key] = { ref, text: text || " " };
    return ref ? text || " " : text;
  };
  let title = readLinked("title", titleNode);
  if (
    !title &&
    all.length === 1 &&
    (titleNode
      ? !flag(chart, "autoTitleDeleted", false)
      : !flag(chart, "autoTitleDeleted", true))
  ) {
    // Excel's automatic title is the series name; it needs no c:title.
    title = all[0].name ?? all[0].cache?.name ?? "";
  }
  if (title) out.title = title;

  const catAxes = [...children(plot, "catAx"), ...children(plot, "dateAx")];
  let categoryAxis: XmlNode | undefined =
    catAxes.find((a) => primaryAxisIds.includes(val(a, "axId"))) ?? catAxes[0];
  let valueAxis: XmlNode | undefined =
    valAxes.find((a) => primaryAxisIds.includes(val(a, "axId"))) ?? valAxes[0];
  if (type === "scatter" || type === "bubble") {
    categoryAxis =
      valAxes.find((a) => val(a, "axPos") === "b" || val(a, "axPos") === "t") ??
      valAxes[0];
    valueAxis = valAxes.find((a) => a !== categoryAxis) ?? valAxes[1];
  }
  const catTitle = readLinked(
    "categoryAxisTitle",
    child(categoryAxis, "title")
  );
  const valTitle = readLinked("valueAxisTitle", child(valueAxis, "title"));
  if (catTitle) out.categoryAxisTitle = catTitle;
  if (valTitle) out.valueAxisTitle = valTitle;
  const catFormat = axisNumberFormat(categoryAxis);
  if (catFormat) out.categoryAxisFormat = catFormat;
  if (type === "scatter" || type === "bubble") {
    const scale = axisBounds(categoryAxis);
    if (scale) out.categoryAxisScale = scale;
  }
  let secondAxes: (XmlNode | undefined)[] = [];
  if (type !== "pie" && type !== "doughnut") {
    out.gridlines = !!child(valueAxis, "majorGridlines");
    const bounds = valueAxisOptions(valueAxis, categoryAxis);
    if (bounds) out.valueAxis = bounds;
    const between = val(valueAxis, "crossBetween");
    const usual = type === "area" ? "midCat" : "between";
    const category: ChartCategoryAxisOptions = {
      ...axisCrossing(categoryAxis, valueAxis),
      ...axisType(categoryAxis),
      ...(type !== "scatter" &&
      type !== "bubble" &&
      type !== "radar" &&
      between !== usual &&
      (between === "between" || between === "midCat")
        ? { crossBetween: between }
        : {}),
    };
    if (Object.keys(category).length) out.categoryAxisOptions = category;
    const usualAt = (axis: "category" | "value") =>
      defaultTickLabelPosition({ ...out, type }, axis);
    const valueLabels = labelPosition(valueAxis, usualAt("value"));
    const categoryLabels = labelPosition(categoryAxis, usualAt("category"));
    if (valueLabels.labelPosition)
      out.valueAxis = { ...out.valueAxis, ...valueLabels };
    if (categoryLabels.labelPosition)
      out.categoryAxisOptions = { ...category, ...categoryLabels };
  } else {
    out.gridlines = false;
  }
  if (all.some((s) => s.secondary)) {
    // (a scatter group has one more, its X axis)
    const crossesValues = (a: XmlNode) =>
      valAxes.some((b) => val(b, "axId") === val(a, "crossAx"));
    const secondaryAxis = valAxes.find(
      (a) =>
        a !== valueAxis &&
        !primaryAxisIds.includes(val(a, "axId")) &&
        !(/^[bt]$/.test(val(a, "axPos") ?? "") && crossesValues(a))
    );
    const secTitle = readLinked(
      "secondaryValueAxisTitle",
      child(secondaryAxis, "title")
    );
    if (secTitle) out.secondaryValueAxisTitle = secTitle;
    if (child(secondaryAxis, "majorGridlines")) out.secondaryGridlines = true;
    if (child(secondaryAxis, "minorGridlines"))
      out.secondaryMinorGridlines = true;
    // scatter series have an X axis of values; one that is deleted leaves
    // them to the axis of the other series
    const points = used.filter(isSecondary).every(xyOver);
    const across = [...(points ? valAxes : catAxes)].find(
      (a) =>
        a !== categoryAxis &&
        a !== valueAxis &&
        val(a, "axId") === val(secondaryAxis, "crossAx")
    );
    const bounds: ChartValueAxisOptions = {
      ...valueAxisOptions(secondaryAxis, across),
      ...labelPosition(secondaryAxis, "nextTo"),
    };
    const drafted = { ...out, type, series: all } as Chart;
    const usual = (reversed?: boolean) =>
      chartSecondaryCrossings({
        ...drafted,
        ...(reversed === undefined
          ? {}
          : { secondaryCategoryAxis: { reversed } }),
      });
    if (Object.keys(bounds).length) drafted.secondaryValueAxis = bounds;
    if (points && bounds.crosses === usual().onValues) delete bounds.crosses;
    if (Object.keys(bounds).length) out.secondaryValueAxis = bounds;
    const primary = out.categoryAxisOptions ?? {};
    const second = secondaryCategory(
      across,
      secondaryAxis,
      primary,
      usual,
      // (points stand on the ticks of their axis)
      (points && val(secondaryAxis, "crossBetween")) ||
        (primary.crossBetween ?? (type === "area" ? "midCat" : "between")),
      readLinked("secondaryCategoryAxisTitle", child(across, "title"))
    );
    if (second && points) {
      // the axes cross at zero, which is no first category
      if (val(secondaryAxis, "crosses") === "autoZero") {
        delete second.crosses;
        second.crossesAt = 0;
      }
      const scale = second.visible && axisBounds(across);
      if (scale) out.secondaryCategoryAxisScale = scale;
    }
    // labels that were not placed (see secondLabels in chartXml.ts)
    if (
      second?.labelPosition === LABELS_AT[usual().onValues] &&
      !points &&
      bounds.crossesAt === 0
    ) {
      delete second.labelPosition;
      delete out.secondaryValueAxis?.crossesAt;
      if (!Object.keys(bounds).length) delete out.secondaryValueAxis;
    }
    if (second) out.secondaryCategoryAxis = second;
    secondAxes = [across, secondaryAxis];
  }
  if (Object.keys(links).length) out.titleLinks = links;
  out.legend = legendPosition(chart);
  readLegendEntries(out, child(chart, "legend"));
  readElements(out, chart, plot, used, {
    categoryAxis,
    valueAxis,
    secondaryCategoryAxis: secondAxes[0],
    secondaryValueAxis: secondAxes[1],
    theme: opts.theme,
  });
  const chartArea = readChartAreaFormat(root, opts.theme);
  if (chartArea) out.formats = { ...out.formats, chartArea };
  return out;
}

/**
 * Chart elements: axes shown, gridlines, data table, drop / high-low
 * lines, up/down bars, title overlay, hidden and empty cell settings and
 * the Format tab's fills, outlines and text colours.
 */
function readElements(
  out: ImportedChart,
  chart: XmlNode,
  plot: XmlNode,
  used: XmlNode[],
  {
    categoryAxis,
    valueAxis,
    secondaryCategoryAxis,
    secondaryValueAxis,
    theme,
  }: Record<
    | "categoryAxis"
    | "valueAxis"
    | "secondaryCategoryAxis"
    | "secondaryValueAxis",
    XmlNode | undefined
  > & { theme: ThemeColors }
) {
  const deleted = (axis: XmlNode | undefined) => flag(axis, "delete", false);
  const axes: NonNullable<ImportedChart["axes"]> = {};
  if (deleted(categoryAxis)) axes.category = false;
  if (deleted(valueAxis)) axes.value = false;
  if (deleted(secondaryValueAxis)) axes.secondaryValue = false;
  if (Object.keys(axes).length) out.axes = axes;
  if (child(categoryAxis, "majorGridlines")) out.categoryGridlines = true;
  if (child(categoryAxis, "minorGridlines")) out.minorCategoryGridlines = true;
  if (child(valueAxis, "minorGridlines")) out.minorGridlines = true;
  const dTable = child(plot, "dTable");
  if (dTable) {
    out.dataTable = { legendKeys: flag(dTable, "showKeys", true) };
  }
  if (out.type !== "stock") {
    const lineGroup = used.find((g) => /^(line|stock)Chart$/.test(g.name));
    if (used.some((g) => child(g, "dropLines"))) out.dropLines = true;
    if (lineGroup && child(lineGroup, "hiLowLines")) out.hiLowLines = true;
    if (lineGroup && child(lineGroup, "upDownBars")) out.upDownBars = true;
  }
  const titleNode = child(chart, "title");
  if (flag(titleNode, "overlay", false)) out.titleOverlay = true;
  const blanksAs = child(chart, "dispBlanksAs");
  const blanks = blanksAs && (blanksAs.attrs.val ?? "zero");
  if (blanks === "zero" || blanks === "span") out.displayBlanksAs = blanks;
  if (!flag(chart, "plotVisOnly", true)) out.plotVisibleOnly = false;
  const naAsBlank = find(child(chart, "extLst"), "dispNaAsBlank");
  if (naAsBlank && !isOff(naAsBlank.attrs.val)) out.displayNaAsBlank = true;

  const formats: NonNullable<ImportedChart["formats"]> = {};
  const set = (
    key: keyof NonNullable<ImportedChart["formats"]>,
    f: ChartElementFormat | undefined
  ) => {
    if (f && Object.keys(f).length) formats[key] = { ...formats[key], ...f };
  };
  set("plotArea", shapeFormat(child(plot, "spPr"), theme));
  if (titleNode) {
    set("title", {
      ...shapeFormat(child(titleNode, "spPr"), theme),
      ...textFormat(child(titleNode, "tx"), theme),
    });
  }
  const legend = child(chart, "legend");
  if (legend) {
    set("legend", {
      ...shapeFormat(child(legend, "spPr"), theme),
      ...textFormat(child(legend, "txPr"), theme),
    });
  }
  (
    [
      ["categoryAxis", categoryAxis],
      ["valueAxis", valueAxis],
      ["secondaryCategoryAxis", secondaryCategoryAxis],
      ["secondaryValueAxis", secondaryValueAxis],
    ] as const
  ).forEach(([key, axis]) => {
    if (!axis) return;
    const shape = shapeFormat(child(axis, "spPr"), theme);
    set(key, {
      ...(shape?.line !== undefined ? { line: shape.line } : {}),
      ...(shape?.lineWidth ? { lineWidth: shape.lineWidth } : {}),
      ...(shape?.effects ? { effects: shape.effects } : {}),
      ...textFormat(child(axis, "txPr"), theme),
    });
    const titleTx = child(axis, "title", "tx");
    set(`${key}Title`, {
      ...textFormat(titleTx, theme),
    });
    // without a format of its own a secondary axis looks like the primary
    if (key === "secondaryValueAxis" && !formats[key] && formats.valueAxis)
      formats[key] = {};
    if (
      key === "secondaryCategoryAxis" &&
      !formats[key] &&
      formats.categoryAxis &&
      out.secondaryCategoryAxis?.visible
    )
      formats[key] = {};
  });
  const { line, lineWidth } =
    shapeFormat(child(valueAxis, "majorGridlines", "spPr"), theme) ?? {};
  if (line !== undefined)
    set("majorGridlines", { line, ...(lineWidth ? { lineWidth } : {}) });
  if (Object.keys(formats).length) out.formats = formats;
}

/**
 * The chart area's fill and outline (chartSpace/spPr), unless they are the
 * defaults TinySheet writes (white fill, light grey outline).
 */
export function readChartAreaFormat(root: XmlNode, theme: ThemeColors) {
  const space = find(root, "chartSpace");
  const f = shapeFormat(child(space, "spPr"), theme);
  if (!f) return undefined;
  if (f.fill === "#FFFFFF") delete f.fill;
  if (f.line === "#D9D9D9" && !f.lineWidth) delete f.line;
  return Object.keys(f).length ? f : undefined;
}
