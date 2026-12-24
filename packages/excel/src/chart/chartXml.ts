/**
 * DrawingML chart part (xl/charts/chartN.xml) for one TinySheet chart:
 * column, bar, line, area and combo charts (with a secondary axis), pie,
 * doughnut, scatter, bubble, radar and stock charts, with trendlines,
 * error bars and data label options. Element order follows the
 * ECMA-376 schema, which Excel enforces.
 *
 * Waterfall, histogram, Pareto and funnel charts are Office 2016 "chartex"
 * parts, written by ./chartEx.ts.
 */
import {
  Chart,
  chartColor,
  chartRangeToText,
  chartTitleLink,
  chartTitleText,
  ChartTitleKey,
  ChartDataLabelPosition,
  ChartRange,
  ChartRenderModel,
  ChartSeries,
  ChartTrendline,
  ChartCategoryAxisOptions,
  ChartDateAxisOptions,
  ChartLineDash,
  ChartMarker,
  ChartMarkerSymbol,
  ChartTickLabelPosition,
  chartAxisFormats,
  chartAxisFor,
  chartGroupKey,
  chartSecondaryCrossings,
  chartSecondaryXHasValues,
  LABELS_AT,
  defaultTickLabelPosition,
  ChartElementFormat,
  legacyShadowEffects,
  readChartRange,
  resolveChartModel,
  Sheet,
} from "@lofcz/tinysheet-core";
import { legendEntriesXml } from "./legendEntries";
import { escapeXmlText as esc } from "./xml";
import { effectsXml, textRunProps } from "./effectsXml";
import { shapeProps, textProps } from "./elementFormats";

export const NS_C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
export const NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main";
export const NS_R =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

export type SheetsCtx = { luckysheetfile: Sheet[] };

/** A reference as files have it: names of the workbook as `[0]!Name`. */
export const referenceText = (ctx: SheetsCtx, range: ChartRange) =>
  (range.name != null && !range.sheetId ? "[0]!" : "") +
  chartRangeToText(ctx, range);

/**
 * `c:userShapes` of a chart with shapes drawn in it (its r:id is the one
 * the package writer gives the chart drawing part: "rIdUserShapes").
 */
export const USER_SHAPES_RID = "rIdUserShapes";
function userShapesRef(chart: Chart) {
  return chart.shapes?.length
    ? `<c:userShapes r:id="${USER_SHAPES_RID}"/>`
    : "";
}

export function hex(color: string | undefined, fallback: string) {
  const c = color && /^#?[0-9a-f]{6}$/i.test(color) ? color : fallback;
  return c.replace("#", "").toUpperCase();
}

export function solidFill(color: string) {
  return `<a:solidFill><a:srgbClr val="${color}"/></a:solidFill>`;
}

export function richTitle(
  text: string,
  size = 1400,
  o: {
    overlay?: boolean;
    color?: string;
    format?: ChartElementFormat;
    spPr?: string;
    /** The cells it shows. */
    link?: string;
  } = {}
) {
  const end = `<c:overlay val="${o.overlay ? 1 : 0}"/>${o.spPr ?? ""}`;
  if (o.link)
    return `<c:title><c:tx><c:strRef><c:f>${esc(o.link)}</c:f><c:strCache>${strCache(
      [text]
    )}</c:strCache></c:strRef></c:tx>${end}${textProps(o.format)}</c:title>`;
  // text fill, outline and effects (WordArt Styles) of the run
  const props = textRunProps({
    ...o.format,
    text: o.format?.text ?? o.color,
  });
  return (
    `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${size}" b="0"/></a:pPr>` +
    `<a:r><a:rPr lang="en-US" sz="${size}" b="0"${
      props ? `>${props}</a:rPr>` : "/>"
    }<a:t>${esc(text)}</a:t></a:r></a:p></c:rich></c:tx>${end}</c:title>`
  );
}

function numCache(values: (number | null)[], format = "General") {
  let pts = "";
  values.forEach((v, i) => {
    if (v != null && Number.isFinite(v))
      pts += `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`;
  });
  return `<c:formatCode>${esc(format)}</c:formatCode><c:ptCount val="${
    values.length
  }"/>${pts}`;
}

function strCache(values: string[]) {
  let pts = "";
  // as Excel, without the points of empty cells
  values.forEach((v, i) => {
    if (v || values.length === 1)
      pts += `<c:pt idx="${i}"><c:v>${esc(v ?? "")}</c:v></c:pt>`;
  });
  return `<c:ptCount val="${values.length}"/>${pts}`;
}

/** Office 2013 chart extensions (filtered series, full references). */
export const NS_C15 = "http://schemas.microsoft.com/office/drawing/2012/chart";
const EXT_C15 = "{02D57815-91ED-43cb-92C2-25804820EDAC}";
/** Office 2016 display options (Show #N/A as an empty cell). */
const NS_C16R3 = "http://schemas.microsoft.com/office/drawing/2017/03/chart";
const EXT_C16R3 = "{56B9EC1D-385E-4148-901F-78D8002777C0}";

/**
 * A one-row / one-column reference without the points `hidden` (the
 * categories unchecked in the Chart Filters): Excel writes the visible
 * cells as a union and keeps the whole range in a c15:fullRef.
 */
function visiblePart(
  range: ChartRange,
  hidden: Set<number> | undefined
): ChartRange | null {
  if (!hidden?.size || range.areas?.length) return null;
  const vertical = range.column[0] === range.column[1];
  const horizontal = range.row[0] === range.row[1];
  if (!vertical && !horizontal) return null;
  const [a, b] = vertical ? range.row : range.column;
  const runs: [number, number][] = [];
  for (let i = a; i <= b; i += 1) {
    if (hidden.has(i - a)) continue;
    const last = runs[runs.length - 1];
    if (last && last[1] === i - 1) last[1] = i;
    else runs.push([i, i]);
  }
  if (
    runs.length === 0 ||
    (runs.length === 1 && runs[0][0] === a && runs[0][1] === b)
  )
    return null;
  const areas = runs.map((run) =>
    vertical
      ? { sheetId: range.sheetId, row: run, column: range.column }
      : { sheetId: range.sheetId, row: range.row, column: run }
  );
  const [first, ...rest] = areas;
  return { ...first, ...(rest.length ? { areas: rest } : {}) };
}

function refXml(
  ctx: SheetsCtx,
  kind: "num" | "str",
  range: ChartRange,
  cache: string,
  full?: ChartRange
) {
  const ext = full
    ? `<c:extLst><c:ext uri="${EXT_C15}" xmlns:c15="${NS_C15}"><c15:fullRef><c15:sqref>${esc(
        referenceText(ctx, full)
      )}</c15:sqref></c15:fullRef></c:ext></c:extLst>`
    : "";
  return `<c:${kind}Ref><c:f>${esc(
    referenceText(ctx, range)
  )}</c:f><c:${kind}Cache>${cache}</c:${kind}Cache>${ext}</c:${kind}Ref>`;
}

/** The values of a series, without the empty cells it plots as zero. */
export function cellValues(
  ctx: SheetsCtx,
  range: ChartRange | null | undefined,
  values: (number | null)[]
) {
  if (!range || !values.includes(0)) return values;
  const cells = readChartRange(ctx, range);
  return values.map((v, i) =>
    v === 0 && cells[i]?.numeric == null ? null : v
  );
}

function numSource(
  ctx: SheetsCtx,
  range: ChartRange | null | undefined,
  values: (number | null)[],
  hidden?: Set<number>
) {
  if (range) {
    const cells = readChartRange(ctx, range);
    // the number format of the first number is that of the cache
    const format = cells.find((c) => c.numeric != null)?.format;
    const visible = visiblePart(range, hidden);
    if (visible) {
      const shown = values.filter((_, i) => !hidden!.has(i));
      return refXml(ctx, "num", visible, numCache(shown, format), range);
    }
    return refXml(ctx, "num", range, numCache(values, format));
  }
  return `<c:numLit>${numCache(values)}</c:numLit>`;
}

function strSource(
  ctx: SheetsCtx,
  range: ChartRange | null | undefined,
  values: string[],
  hidden?: Set<number>
) {
  if (range) {
    const visible = visiblePart(range, hidden);
    if (visible) {
      const shown = values.filter((_, i) => !hidden!.has(i));
      return refXml(ctx, "str", visible, strCache(shown), range);
    }
    return refXml(ctx, "str", range, strCache(values));
  }
  return `<c:strLit>${strCache(values)}</c:strLit>`;
}

const FILTERED_XML: Record<string, string> = {
  bar: "filteredBarSeries",
  line: "filteredLineSeries",
  stock: "filteredLineSeries",
  area: "filteredAreaSeries",
  pie: "filteredPieSeries",
  doughnut: "filteredPieSeries",
  scatter: "filteredScatterSeries",
  radar: "filteredRadarSeries",
  bubble: "filteredBubbleSeries",
};

/**
 * The series of a chart group, split into plotted `<c:ser>` elements and
 * the c15 extension holding the ones hidden by the Chart Filters (written
 * last in the group, as Excel does).
 */
function groupSeries(
  chart: Chart,
  kind: GroupKind,
  members: number[],
  ser: (kind: GroupKind, index: number) => string
) {
  let shown = "";
  let filtered = "";
  members.forEach((i) => {
    const xml = ser(kind, i);
    if (chart.series[i]?.filtered) {
      filtered += `<c15:${FILTERED_XML[kind]}>${xml
        .replace(/^<c:ser>/, "<c15:ser>")
        .replace(/<\/c:ser>$/, "</c15:ser>")}</c15:${FILTERED_XML[kind]}>`;
    } else shown += xml;
  });
  const ext = filtered
    ? `<c:extLst><c:ext uri="${EXT_C15}" xmlns:c15="${NS_C15}">${filtered}</c:ext></c:extLst>`
    : "";
  return { shown, ext };
}

type GroupKind =
  | "bar"
  | "line"
  | "area"
  | "pie"
  | "doughnut"
  | "scatter"
  | "radar"
  | "bubble"
  | "stock";

const TREND_XML: Record<ChartTrendline["type"], string> = {
  linear: "linear",
  exponential: "exp",
  logarithmic: "log",
  polynomial: "poly",
  power: "power",
  movingAverage: "movingAvg",
};

function trendlineXml(t: ChartTrendline, color: string) {
  let x = "<c:trendline>";
  if (t.name) x += `<c:name>${esc(t.name)}</c:name>`;
  x += `<c:spPr><a:ln w="19050" cap="rnd">${solidFill(
    hex(t.color, color)
  )}<a:prstDash val="sysDot"/></a:ln></c:spPr>`;
  x += `<c:trendlineType val="${TREND_XML[t.type]}"/>`;
  if (t.type === "polynomial")
    x += `<c:order val="${Math.min(
      6,
      Math.max(2, Math.round(t.order ?? 2))
    )}"/>`;
  if (t.type === "movingAverage")
    x += `<c:period val="${Math.max(2, Math.round(t.period ?? 2))}"/>`;
  if (t.type !== "movingAverage") {
    if (t.forward) x += `<c:forward val="${t.forward}"/>`;
    if (t.backward) x += `<c:backward val="${t.backward}"/>`;
    if (t.intercept != null && Number.isFinite(t.intercept))
      x += `<c:intercept val="${t.intercept}"/>`;
    x += `<c:dispRSqr val="${t.displayRSquared ? 1 : 0}"/>`;
    x += `<c:dispEq val="${t.displayEquation ? 1 : 0}"/>`;
  }
  return `${x}</c:trendline>`;
}

const ERR_XML = {
  fixed: "fixedVal",
  percentage: "percentage",
  stdDev: "stdDev",
  stdErr: "stdErr",
  custom: "cust",
} as const;

function errBarsXml(
  ctx: SheetsCtx,
  s: ChartSeries,
  m: ChartRenderModel["series"][number],
  direction?: "x" | "y"
) {
  const key = direction === "x" ? "xErrorBars" : "errorBars";
  const e = s[key];
  if (!e) return "";
  let x = "<c:errBars>";
  if (direction) x += `<c:errDir val="${direction}"/>`;
  x += `<c:errBarType val="${e.include ?? "both"}"/>`;
  x += `<c:errValType val="${ERR_XML[e.type]}"/>`;
  x += `<c:noEndCap val="${e.endCap === false ? 1 : 0}"/>`;
  if (e.type === "custom") {
    const plus = m[key]?.plusValues ?? [];
    const minus = m[key]?.minusValues ?? [];
    x += `<c:plus>${numSource(ctx, e.plus, plus)}</c:plus>`;
    x += `<c:minus>${numSource(ctx, e.minus, minus)}</c:minus>`;
  } else if (e.type !== "stdErr") {
    x += `<c:val val="${e.value ?? (e.type === "percentage" ? 5 : 1)}"/>`;
  }
  if (e.color)
    x += `<c:spPr><a:ln w="9525">${solidFill(
      hex(e.color, "000000")
    )}</a:ln></c:spPr>`;
  return `${x}</c:errBars>`;
}

const POS_XML: Record<ChartDataLabelPosition, string> = {
  auto: "",
  center: "ctr",
  insideEnd: "inEnd",
  insideBase: "inBase",
  outsideEnd: "outEnd",
  above: "t",
  below: "b",
  left: "l",
  right: "r",
  bestFit: "bestFit",
};

/** dLblPos values Excel accepts per chart group (others make it repair). */
function allowedPositions(kind: GroupKind, stacked: boolean): string[] {
  switch (kind) {
    case "bar":
      return stacked
        ? ["ctr", "inEnd", "inBase"]
        : ["ctr", "inEnd", "inBase", "outEnd"];
    case "line":
    case "scatter":
    case "bubble":
    case "stock":
      return ["ctr", "l", "r", "t", "b"];
    case "pie":
      return ["ctr", "inEnd", "outEnd", "bestFit"];
    default:
      return [];
  }
}

/** The show flags of data labels (c:dLbls / c:dLbl). */
function labelFlags(
  o: NonNullable<Chart["dataLabelOptions"]>,
  kind: GroupKind,
  on: boolean
) {
  const flag = (b: boolean | undefined) => (on && b ? 1 : 0);
  return `<c:showLegendKey val="0"/><c:showVal val="${flag(
    o.showValue !== false
  )}"/><c:showCatName val="${flag(o.showCategory)}"/><c:showSerName val="${flag(
    o.showSeriesName
  )}"/><c:showPercent val="${flag(
    (kind === "pie" || kind === "doughnut") && o.showPercent
  )}"/><c:showBubbleSize val="0"/>`;
}

/**
 * Labels on the last point only (Quick Layout 6): the series' c:dLbls with
 * one c:dLbl for that point, the others off (Excel's form).
 */
function lastPointLabelsXml(
  chart: Chart,
  kind: GroupKind,
  values: (number | null)[]
) {
  const o = chart.dataLabelOptions ?? {};
  if (!chart.dataLabels || !o.lastPointOnly) return "";
  let last = -1;
  values.forEach((v, i) => {
    if (v != null && Number.isFinite(v)) last = i;
  });
  if (last < 0) return "";
  const pos = o.position ? POS_XML[o.position] : "";
  const posXml =
    pos && allowedPositions(kind, false).includes(pos)
      ? `<c:dLblPos val="${pos}"/>`
      : "";
  const format = o.numberFormat
    ? `<c:numFmt formatCode="${esc(o.numberFormat)}" sourceLinked="0"/>`
    : "";
  const separator =
    o.separator != null ? `<c:separator>${esc(o.separator)}</c:separator>` : "";
  return `<c:dLbls><c:dLbl><c:idx val="${last}"/>${format}${posXml}${labelFlags(
    o,
    kind,
    true
  )}${separator}</c:dLbl>${labelFlags(o, kind, false)}</c:dLbls>`;
}

function dLblsXml(chart: Chart, kind: GroupKind, stacked: boolean) {
  const o = chart.dataLabelOptions ?? {};
  // last-point labels live on the series
  const on = !!chart.dataLabels && !o.lastPointOnly;
  let x = "<c:dLbls>";
  if (on && o.numberFormat)
    x += `<c:numFmt formatCode="${esc(o.numberFormat)}" sourceLinked="0"/>`;
  const pos = on && o.position ? POS_XML[o.position] : "";
  if (pos && allowedPositions(kind, stacked).includes(pos))
    x += `<c:dLblPos val="${pos}"/>`;
  x += labelFlags(o, kind, on);
  if (on && o.separator != null)
    x += `<c:separator>${esc(o.separator)}</c:separator>`;
  return `${x}</c:dLbls>`;
}

/** Base unit and units of a date axis, in schema order. */
function dateUnits(date: ChartDateAxisOptions) {
  const unit = (name: string, v: string | number | undefined) =>
    v == null || v === 0 ? "" : `<c:${name} val="${v}"/>`;
  return (
    unit("baseTimeUnit", date.baseUnit) +
    unit("majorUnit", date.majorUnit) +
    unit("majorTimeUnit", date.majorTimeUnit) +
    unit("minorUnit", date.minorUnit) +
    unit("minorTimeUnit", date.minorTimeUnit)
  );
}

/** A whole percentage within the bounds the schema gives it. */
const percent = (v: number, least: number, most: number) =>
  Math.min(most, Math.max(least, Math.round(v)));

const LINE_DASHES: ChartLineDash[] = [
  "solid",
  "dash",
  "dot",
  "dashDot",
  "lgDash",
  "sysDash",
  "sysDot",
];

const MARKERS: ChartMarkerSymbol[] = [
  "circle",
  "square",
  "diamond",
  "triangle",
  "x",
  "star",
  "dot",
  "dash",
  "plus",
];

function markerXml(marker: ChartMarker | undefined, color: string) {
  const { symbol, size, fill, line } = marker ?? {};
  const known = symbol && MARKERS.includes(symbol) ? symbol : "circle";
  const points = Math.min(72, Math.max(2, Math.round(Number(size ?? 5)) || 5));
  const inside =
    fill === null ? "<a:noFill/>" : solidFill(hex(fill ?? undefined, color));
  let ln = "";
  if (line === null) ln = "<a:ln><a:noFill/></a:ln>";
  else if (line || ["x", "star", "plus"].includes(known)) {
    const width = Math.min(
      1584,
      Math.max(0, Number(marker?.lineWidth ?? 0.75))
    );
    ln = `<a:ln w="${Math.round((width || 0.75) * 12700)}">${solidFill(
      hex(line, color)
    )}</a:ln>`;
  }
  return `<c:marker><c:symbol val="${known}"/><c:size val="${points}"/><c:spPr>${inside}${ln}</c:spPr></c:marker>`;
}

type SeriesOptions = {
  kind: GroupKind;
  index: number;
  catNumeric: boolean;
  vary: boolean;
  /** Categories unchecked in the Chart Filters. */
  hidden?: Set<number>;
};

function seriesXml(
  ctx: SheetsCtx,
  chart: Chart,
  model: ChartRenderModel,
  o: SeriesOptions
) {
  const s = chart.series[o.index];
  const m = model.series[o.index];
  const { kind, index: i } = o;
  const color = hex(s.color, chartColor(chart, i));
  let x = `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>`;
  if (s.nameRef && !s.name) {
    x += `<c:tx>${strSource(ctx, s.nameRef, [m.name])}</c:tx>`;
  } else {
    x += `<c:tx><c:v>${esc(m.name)}</c:v></c:tx>`;
  }
  const lineLike =
    (kind === "line" && s.lines !== false) ||
    (kind === "scatter" &&
      (s.lines ?? (chart.type === "combo" || chart.scatterLines))) ||
    (kind === "radar" && chart.radarStyle !== "filled" && s.lines !== false);
  const effects = effectsXml(
    s.effects ?? (s.shadow ? legacyShadowEffects() : undefined)
  );
  if (kind === "stock") {
    x += '<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr>';
  } else if (lineLike) {
    const width = Math.min(1584, Math.max(0, Number(s.lineWidth ?? 2.25)));
    x += `<c:spPr><a:ln w="${Math.round(width * 12700)}" cap="rnd">${solidFill(
      color
    )}${
      s.lineDash && LINE_DASHES.includes(s.lineDash)
        ? `<a:prstDash val="${s.lineDash}"/>`
        : ""
    }<a:round/></a:ln>${effects}</c:spPr>`;
  } else if (
    kind === "scatter" ||
    kind === "line" ||
    (kind === "radar" && chart.radarStyle !== "filled")
  ) {
    x += `<c:spPr><a:ln w="25400"><a:noFill/></a:ln>${effects}</c:spPr>`;
  } else {
    let ln =
      kind === "pie" || kind === "doughnut"
        ? // Excel's default slice separator: the background colour (lt1),
          // read back as "no explicit outline"
          '<a:ln w="12700"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:ln>'
        : "";
    if (s.outline === null) ln = "<a:ln><a:noFill/></a:ln>";
    else if (s.outline)
      ln = `<a:ln w="9525">${solidFill(hex(s.outline, "000000"))}</a:ln>`;
    x += `<c:spPr>${solidFill(color)}${ln}${effects}</c:spPr>`;
  }
  if (kind === "bar" || kind === "bubble") x += '<c:invertIfNegative val="0"/>';
  if (kind === "line" || kind === "scatter" || kind === "radar") {
    const markers =
      kind === "radar"
        ? (chart.radarStyle ?? "marker") === "marker" && s.markers !== false
        : (s.markers ??
          (chart.markers !== false || (kind === "scatter" && !lineLike)));
    x += !markers
      ? '<c:marker><c:symbol val="none"/></c:marker>'
      : markerXml(s.marker, color);
  }
  if (kind === "stock") {
    const close =
      i === chart.series.length - 1 && (chart.stockVariant ?? "hlc") === "hlc";
    x += close
      ? `<c:marker><c:symbol val="dash"/><c:size val="5"/><c:spPr>${solidFill(
          color
        )}</c:spPr></c:marker>`
      : '<c:marker><c:symbol val="none"/></c:marker>';
  }
  // formatted points: varied colours, explicit colours, own outlines
  const values = cellValues(ctx, s.values, m.values);
  const outlines = m.pointOutlines ?? {};
  const pointIdx = new Set<number>();
  if (o.vary && m.pointColors)
    m.pointColors.forEach((_c, p) => {
      if (values[p] != null) pointIdx.add(p);
    });
  s.pointColors?.forEach((c, p) => c && pointIdx.add(p));
  Object.keys(outlines).forEach((k) => pointIdx.add(Number(k)));
  const marked = kind === "line" || kind === "scatter" || kind === "radar";
  const pointMarkers = (marked && m.pointMarkers) || {};
  Object.keys(pointMarkers).forEach((k) => {
    if (Number(k) < m.values.length) pointIdx.add(Number(k));
  });
  Array.from(pointIdx)
    .sort((a, b) => a - b)
    .forEach((p) => {
      const pc =
        (o.vary ? m.pointColors?.[p] : s.pointColors?.[p]) ||
        (o.vary ? chartColor(chart, p) : color);
      let ln = "";
      if (p in outlines) {
        const line = outlines[p];
        ln =
          line === null
            ? "<a:ln><a:noFill/></a:ln>"
            : `<a:ln w="9525">${solidFill(hex(line, "000000"))}</a:ln>`;
      }
      const marker = pointMarkers[p];
      let markerNode = "";
      if (marker === null)
        markerNode = '<c:marker><c:symbol val="none"/></c:marker>';
      else if (marker) markerNode = markerXml(marker, color);
      if (markerNode && !s.pointColors?.[p]) {
        x += `<c:dPt><c:idx val="${p}"/>${markerNode}<c:bubble3D val="0"/></c:dPt>`;
        return;
      }
      x += `<c:dPt><c:idx val="${p}"/>${
        kind === "pie" || kind === "doughnut"
          ? '<c:bubble3D val="0"/>'
          : `<c:invertIfNegative val="0"/>${markerNode}<c:bubble3D val="0"/>`
      }<c:spPr>${solidFill(hex(pc, chartColor(chart, p)))}${ln}</c:spPr></c:dPt>`;
    });
  x += lastPointLabelsXml(chart, kind, m.values);
  const analysis =
    kind === "bar" ||
    kind === "line" ||
    kind === "area" ||
    kind === "scatter" ||
    kind === "bubble";
  if (analysis) {
    s.trendlines?.forEach((t) => {
      x += trendlineXml(t, color);
    });
    if (kind === "scatter" || kind === "bubble")
      x += errBarsXml(ctx, s, m, "x") + errBarsXml(ctx, s, m, "y");
    else x += errBarsXml(ctx, s, m);
  }
  // the axis shows formatted numbers and dates; their cache holds the values
  // (those of a name that is gone are the ones read last)
  const read = s.categories ? readChartRange(ctx, s.categories) : [];
  const cells =
    s.categories && (read.length || !model.categories.length)
      ? read
      : undefined;
  const categories = cells ? cells.map((c) => c.display) : model.categories;
  const hidden = o.hidden;
  if (kind === "scatter" || kind === "bubble") {
    const xs = m.xValues ?? values.map((v, p) => (v == null ? null : p + 1));
    x += `<c:xVal>${
      o.catNumeric || !s.categories || (s.scatter && m.xValues)
        ? numSource(ctx, s.categories, xs, hidden)
        : strSource(ctx, s.categories, categories, hidden)
    }</c:xVal>`;
    x += `<c:yVal>${numSource(ctx, s.values, values, hidden)}</c:yVal>`;
    if (kind === "bubble") {
      x += `<c:bubbleSize>${numSource(
        ctx,
        s.sizes,
        s.sizes || s.cache?.sizes
          ? (m.sizes ?? [])
          : values.map((v) => (v == null ? null : 1)),
        hidden
      )}</c:bubbleSize><c:bubble3D val="0"/>`;
    } else x += `<c:smooth val="${s.smooth ? 1 : 0}"/>`;
  } else {
    if (s.categories || categories.length) {
      x += `<c:cat>${
        o.catNumeric
          ? numSource(
              ctx,
              s.categories,
              cells
                ? cells.map((c) => c.numeric)
                : categories.map((c) => (c === "" ? null : Number(c))),
              hidden
            )
          : strSource(ctx, s.categories, categories, hidden)
      }</c:cat>`;
    }
    x += `<c:val>${numSource(ctx, s.values, values, hidden)}</c:val>`;
    if (kind === "line" || kind === "stock")
      x += `<c:smooth val="${kind === "line" && s.smooth ? 1 : 0}"/>`;
  }
  return `${x}</c:ser>`;
}

const AX = {
  cat: 500000001,
  val: 500000002,
  cat2: 500000003,
  val2: 500000004,
};

/** DrawingML chart part for one chart. */
export function chartToXml(ctx: SheetsCtx, chart: Chart): string {
  const model = resolveChartModel(ctx, chart);
  const { type } = chart;
  const grouping = chart.grouping ?? "clustered";
  const pie = type === "pie" || type === "doughnut";
  const xy = type === "scatter" || type === "bubble";
  const vary = pie || !!chart.varyColors;
  const catRange = chart.series.find(
    (s) => s.categories && !s.scatter
  )?.categories;
  const catNumeric =
    !!catRange && readChartRange(ctx, catRange).every((c) => !c.text);
  const hidden = chart.hiddenCategories?.length
    ? new Set(chart.hiddenCategories)
    : undefined;
  const ser = (kind: GroupKind, index: number) =>
    seriesXml(ctx, chart, model, { kind, index, catNumeric, vary, hidden });
  const lines = (kind: GroupKind) => {
    let out = "";
    if (chart.dropLines && (kind === "line" || kind === "area"))
      out += "<c:dropLines/>";
    if (kind !== "line") return out;
    if (chart.hiLowLines) out += "<c:hiLowLines/>";
    if (chart.upDownBars)
      out +=
        '<c:upDownBars><c:gapWidth val="150"/><c:upBars/><c:downBars/></c:upDownBars>';
    return out;
  };
  const axIds = (secondary: boolean) =>
    secondary
      ? `<c:axId val="${AX.cat2}"/><c:axId val="${AX.val2}"/>`
      : `<c:axId val="${AX.cat}"/><c:axId val="${AX.val}"/>`;
  const groupingOf = (
    kind: "bar" | "line" | "area" | "scatter",
    secondary: boolean
  ) =>
    kind === "scatter"
      ? "clustered"
      : (chart.groupings?.[chartGroupKey(kind, secondary)] ?? grouping);
  /** 0–100%: nothing but 100% stacks stand on the axis. */
  const percentAxis = { primary: false, secondary: false };

  let groups = "";
  let hasSecondary = false;
  if (
    type === "column" ||
    type === "bar" ||
    type === "line" ||
    type === "area" ||
    type === "combo"
  ) {
    // one chart group per (series type, axis), primary groups first
    type Group = {
      kind: "bar" | "line" | "area" | "scatter";
      /** Horizontal bars. */
      across: boolean;
      secondary: boolean;
      members: number[];
    };
    const keys: Group[] = [];
    chart.series.forEach((s, i) => {
      let kind: Group["kind"] = "bar";
      if (type === "line" || type === "area") kind = type;
      if (type === "combo")
        kind = s.type === "line" || s.type === "area" ? s.type : "bar";
      if (type === "combo" && kind === "line" && s.scatter) kind = "scatter";
      const across = type === "bar" || (type === "combo" && s.type === "bar");
      const secondary = !!s.secondary;
      let g = keys.find(
        (k) =>
          k.kind === kind && k.across === across && k.secondary === secondary
      );
      if (!g) {
        g = { kind, across, secondary, members: [] };
        keys.push(g);
      }
      g.members.push(i);
    });
    if (keys.length === 0)
      keys.push({
        kind: "bar",
        across: type === "bar",
        secondary: false,
        members: [],
      });
    keys.sort((a, b) => Number(a.secondary) - Number(b.secondary));
    ([false, true] as const).forEach((secondary) => {
      const own = keys.filter((g) => g.secondary === secondary);
      percentAxis[secondary ? "secondary" : "primary"] =
        own.length > 0 &&
        own.every((g) => groupingOf(g.kind, secondary) === "percentStacked");
    });
    keys.forEach((g) => {
      if (g.secondary) hasSecondary = true;
      const own = groupingOf(g.kind, g.secondary);
      const stacked = own !== "clustered";
      const standard = stacked ? own : "standard";
      const { shown: series, ext } = groupSeries(chart, g.kind, g.members, ser);
      const dLbls = dLblsXml(chart, g.kind, stacked);
      if (g.kind === "bar") {
        const gap = g.secondary ? chart.secondaryGapWidth : chart.gapWidth;
        const overlap =
          (g.secondary ? chart.secondaryOverlap : chart.overlap) ??
          (stacked ? 100 : 0);
        groups +=
          `<c:barChart><c:barDir val="${g.across ? "bar" : "col"}"/>` +
          `<c:grouping val="${own}"/><c:varyColors val="${
            vary ? 1 : 0
          }"/>${series}${dLbls}<c:gapWidth val="${percent(
            gap ?? 150,
            0,
            500
          )}"/>${
            overlap === 0 && !stacked
              ? ""
              : `<c:overlap val="${percent(overlap, -100, 100)}"/>`
          }${axIds(g.secondary)}${ext}</c:barChart>`;
      } else if (g.kind === "scatter") {
        groups += `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${series}${dLbls}${axIds(
          g.secondary
        )}${ext}</c:scatterChart>`;
      } else if (g.kind === "line") {
        groups += `<c:lineChart><c:grouping val="${standard}"/><c:varyColors val="0"/>${series}${dLbls}${lines(
          "line"
        )}<c:marker val="${chart.markers === false ? 0 : 1}"/>${axIds(
          g.secondary
        )}${ext}</c:lineChart>`;
      } else {
        groups += `<c:areaChart><c:grouping val="${standard}"/><c:varyColors val="0"/>${series}${dLbls}${lines("area")}${axIds(
          g.secondary
        )}${ext}</c:areaChart>`;
      }
    });
  } else {
    const indices = chart.series.map((_, i) => i);
    const all = (kind: GroupKind) => groupSeries(chart, kind, indices, ser);
    switch (type) {
      case "pie": {
        const g = all("pie");
        groups = `<c:pieChart><c:varyColors val="1"/>${g.shown}${dLblsXml(
          chart,
          "pie",
          false
        )}<c:firstSliceAng val="0"/>${g.ext}</c:pieChart>`;
        break;
      }
      case "doughnut": {
        const g = all("doughnut");
        groups = `<c:doughnutChart><c:varyColors val="1"/>${g.shown}${dLblsXml(
          chart,
          "doughnut",
          false
        )}<c:firstSliceAng val="0"/><c:holeSize val="50"/>${
          g.ext
        }</c:doughnutChart>`;
        break;
      }
      case "radar": {
        const style =
          { marker: "marker", line: "marker", filled: "filled" }[
            chart.radarStyle ?? "marker"
          ] ?? "marker";
        const g = all("radar");
        groups = `<c:radarChart><c:radarStyle val="${style}"/><c:varyColors val="0"/>${
          g.shown
        }${dLblsXml(chart, "radar", false)}${axIds(false)}${
          g.ext
        }</c:radarChart>`;
        break;
      }
      case "bubble": {
        const g = all("bubble");
        groups = `<c:bubbleChart><c:varyColors val="0"/>${g.shown}${dLblsXml(
          chart,
          "bubble",
          false
        )}<c:bubble3D val="0"/><c:bubbleScale val="${Math.round(
          chart.bubbleScale ?? 100
        )}"/><c:showNegBubbles val="0"/>${axIds(false)}${
          g.ext
        }</c:bubbleChart>`;
        break;
      }
      case "stock": {
        const ohlc = (chart.stockVariant ?? "hlc") === "ohlc";
        const g = all("stock");
        groups =
          `<c:stockChart>${g.shown}${dLblsXml(chart, "stock", false)}` +
          `<c:hiLowLines><c:spPr><a:ln w="9525">${solidFill(
            "000000"
          )}</a:ln></c:spPr></c:hiLowLines>${
            ohlc
              ? `<c:upDownBars><c:gapWidth val="150"/><c:upBars><c:spPr>${solidFill(
                  "FFFFFF"
                )}<a:ln w="9525">${solidFill(
                  "000000"
                )}</a:ln></c:spPr></c:upBars><c:downBars><c:spPr>${solidFill(
                  "000000"
                )}<a:ln w="9525">${solidFill(
                  "000000"
                )}</a:ln></c:spPr></c:downBars></c:upDownBars>`
              : ""
          }${axIds(false)}${g.ext}</c:stockChart>`;
        break;
      }
      default: {
        const g = all("scatter");
        groups = `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${
          g.shown
        }${dLblsXml(chart, "scatter", false)}${axIds(false)}${
          g.ext
        }</c:scatterChart>`;
      }
    }
  }

  const formats = chart.formats ?? {};
  const gridlines = (major: boolean, minor: boolean) =>
    `${
      major
        ? formats.majorGridlines
          ? `<c:majorGridlines>${shapeProps({
              line: formats.majorGridlines.line,
              lineWidth: formats.majorGridlines.lineWidth,
            })}</c:majorGridlines>`
          : "<c:majorGridlines/>"
        : ""
    }${minor ? "<c:minorGridlines/>" : ""}`;
  const valueGrid = gridlines(
    chart.gridlines !== false,
    !!chart.minorGridlines
  );
  const categoryGrid = gridlines(
    !!chart.categoryGridlines,
    !!chart.minorCategoryGridlines
  );
  const linkOf = (key: ChartTitleKey) => {
    const ref = chartTitleLink(chart, key);
    return ref && referenceText(ctx, ref);
  };
  const axisTitle = (
    t: string | undefined,
    key:
      | "categoryAxisTitle"
      | "valueAxisTitle"
      | "secondaryCategoryAxisTitle"
      | "secondaryValueAxisTitle"
  ) => {
    const link = linkOf(key);
    const text = link
      ? (chartTitleText(ctx, chart, key) ?? "")
      : (t?.trim() ?? "");
    return text || link
      ? richTitle(text, 1000, { format: formats[key], link })
      : "";
  };
  const scaling = (
    bounds?: Chart["valueAxis"],
    reversed = bounds?.reversed
  ) => {
    let out = "<c:scaling>";
    if (bounds?.logBase != null) out += `<c:logBase val="${bounds.logBase}"/>`;
    out += `<c:orientation val="${reversed ? "maxMin" : "minMax"}"/>`;
    if (bounds?.max != null) out += `<c:max val="${bounds.max}"/>`;
    if (bounds?.min != null) out += `<c:min val="${bounds.min}"/>`;
    return `${out}</c:scaling>`;
  };
  // tick marks, then the axis line (spPr) and label colour (txPr)
  const common = (
    key:
      | "categoryAxis"
      | "valueAxis"
      | "secondaryCategoryAxis"
      | "secondaryValueAxis",
    labels: ChartTickLabelPosition = "nextTo"
  ) => {
    const primary = key === "secondaryValueAxis" ? "valueAxis" : "categoryAxis";
    const format = formats[key] ?? formats[primary];
    return `<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="${labels}"/>${shapeProps(
      {
        line: format?.line,
        lineWidth: format?.lineWidth,
        effects: format?.effects,
      }
    )}${textProps(format)}`;
  };
  const valueLabels =
    chart.valueAxis?.labelPosition ?? defaultTickLabelPosition(chart, "value");
  const categoryLabels =
    chart.categoryAxisOptions?.labelPosition ??
    defaultTickLabelPosition(chart, "category");
  const units = (bounds?: Chart["valueAxis"]) =>
    (["majorUnit", "minorUnit"] as const)
      .map((unit) => {
        const v = bounds?.[unit];
        return v != null && v > 0 ? `<c:${unit} val="${v}"/>` : "";
      })
      .join("");
  type Crossing = Pick<
    NonNullable<Chart["valueAxis"]>,
    "reversed" | "crosses" | "crossesAt"
  >;
  /** For the axis that crosses `axis`: the place where it does. */
  const crosses = (axis?: Crossing) => {
    if (axis?.crosses) return `<c:crosses val="${axis.crosses}"/>`;
    return axis?.crossesAt != null && Number.isFinite(axis.crossesAt)
      ? `<c:crossesAt val="${axis.crossesAt}"/>`
      : '<c:crosses val="autoZero"/>';
  };
  /** The side of an axis that crosses `other`. */
  const side = (other: Crossing | undefined, low: string, high: string) =>
    (other?.crosses === "max") !== !!other?.reversed ? high : low;
  const category = chart.categoryAxisOptions;
  // horizontal bars have their categories on the left
  const lying = (secondary: boolean) =>
    chartAxisFor(chart, "horizontal", secondary) === "value";
  const catPos = (value: Chart["valueAxis"], secondary: boolean) =>
    lying(secondary) ? side(value, "l", "r") : side(value, "b", "t");
  const valPos = lying(false)
    ? side(category, "b", "t")
    : side(category, "l", "r");
  // Format Axis › Number: "Linked to source" writes the source cells'
  // format with sourceLinked="1", an own format with sourceLinked="0"
  const linked = chartAxisFormats(ctx, chart) ?? {};
  const numFmt = (
    options: { numberFormat?: string; sourceLinked?: boolean } | undefined,
    source: string | undefined,
    fallback = "General"
  ) =>
    options?.sourceLinked === false
      ? `<c:numFmt formatCode="${esc(
          options.numberFormat || "General"
        )}" sourceLinked="0"/>`
      : `<c:numFmt formatCode="${esc(source || fallback)}" sourceLinked="1"/>`;
  const valueNumFmt = (
    options: Chart["valueAxis"],
    source: string | undefined,
    percent: boolean
  ) =>
    percent && options?.sourceLinked !== false
      ? '<c:numFmt formatCode="0%" sourceLinked="1"/>'
      : numFmt(options, source);
  // where the secondary axes stand, unless their options say
  const usual = chartSecondaryCrossings(chart);
  const place = (o: Crossing | undefined, otherwise: "min" | "max") =>
    o?.crosses || o?.crossesAt != null ? o : { ...o, crosses: otherwise };
  const deleted = (axis: "category" | "value") =>
    chart.axes?.[axis] === false ? 1 : 0;
  const second = chart.secondaryCategoryAxis;
  const [near, far] = lying(true) ? ["b", "t"] : ["l", "r"];
  const valPos2 = side(
    place({ ...second, reversed: usual.reversed }, usual.onCategories),
    near,
    far
  );
  /**
   * Labels of a secondary category axis stand across from the primary ones,
   * wherever zero is. Where nobody placed them the axis crosses at 0, not
   * automatically: that is the same place, and tells the two apart.
   */
  const secondLabels = () => {
    const { crosses: own, crossesAt } = chart.secondaryValueAxis ?? {};
    const same = lying(false) === lying(true);
    const below = model.series.some((s) =>
      s.values.some((v) => v != null && v < 0)
    );
    if (!second?.visible || own || crossesAt != null || (same && below))
      return undefined;
    return LABELS_AT[usual.onValues];
  };
  const catAx = (id: number, cross: number, secondary: boolean, title = "") => {
    const value = secondary ? chart.secondaryValueAxis : chart.valueAxis;
    const own: ChartCategoryAxisOptions = {
      ...category,
      ...(secondary
        ? {
            reversed: usual.reversed,
            text: second?.text,
            labelPosition: undefined,
            labelInterval: undefined,
          }
        : {}),
      ...(secondary && second?.visible ? { date: undefined } : {}),
      ...(secondary
        ? Object.fromEntries(
            Object.entries(second ?? {}).filter(([, v]) => v !== undefined)
          )
        : {}),
    };
    const name = own.date ? "dateAx" : "catAx";
    const auto = own.date ? own.date.auto !== false : !own.text;
    return `<c:${name}><c:axId val="${id}"/>${scaling(
      own.date && { min: own.date.min, max: own.date.max },
      own.reversed
    )}<c:delete val="${
      secondary ? Number(!second?.visible) : deleted("category")
    }"/><c:axPos val="${catPos(value, secondary)}"/>${
      secondary
        ? gridlines(!!second?.gridlines, !!second?.minorGridlines)
        : categoryGrid
    }${title}${numFmt(
      secondary ? second : chart.categoryAxisFormat,
      undefined
    )}${common(
      secondary ? "secondaryCategoryAxis" : "categoryAxis",
      secondary ? (own.labelPosition ?? secondLabels()) : categoryLabels
    )}<c:crossAx val="${cross}"/>${crosses(
      secondary && !own.labelPosition && secondLabels()
        ? { crossesAt: 0 }
        : value
    )}<c:auto val="${Number(auto)}"/>${
      own.date
        ? `<c:lblOffset val="100"/>${dateUnits(own.date)}`
        : `<c:lblAlgn val="ctr"/><c:lblOffset val="100"/>${
            own.labelInterval && own.labelInterval >= 1
              ? `<c:tickLblSkip val="${Math.round(own.labelInterval)}"/>`
              : ""
          }<c:noMultiLvlLbl val="0"/>`
    }</c:${name}>`;
  };
  /** The X axis of secondary scatter series: one of values. */
  const points = chartSecondaryXHasValues(chart);
  const secondX = (title: string) =>
    `<c:valAx><c:axId val="${AX.cat2}"/>${scaling(
      chart.secondaryCategoryAxisScale,
      second?.reversed
    )}<c:delete val="${Number(!second?.visible)}"/><c:axPos val="${side(
      place(chart.secondaryValueAxis, usual.onValues),
      "b",
      "t"
    )}"/>${gridlines(
      !!second?.gridlines,
      !!second?.minorGridlines
    )}${title}${numFmt(second, linked.secondaryCategory)}${common(
      "secondaryCategoryAxis",
      second?.labelPosition
    )}<c:crossAx val="${AX.val2}"/>${crosses(
      place(chart.secondaryValueAxis, usual.onValues)
    )}<c:crossBetween val="midCat"/>${units(
      chart.secondaryCategoryAxisScale
    )}</c:valAx>`;
  const between =
    category?.crossBetween ?? (type === "area" ? "midCat" : "between");

  let axes = "";
  if (xy) {
    axes =
      `<c:valAx><c:axId val="${AX.cat}"/>${scaling(
        chart.categoryAxisScale,
        category?.reversed
      )}<c:delete val="${deleted("category")}"/><c:axPos val="${side(
        chart.valueAxis,
        "b",
        "t"
      )}"/>${categoryGrid}${axisTitle(
        chart.categoryAxisTitle,
        "categoryAxisTitle"
      )}${numFmt(chart.categoryAxisFormat, linked.category)}${common(
        "categoryAxis",
        categoryLabels
      )}<c:crossAx val="${
        AX.val
      }"/>${crosses(chart.valueAxis)}<c:crossBetween val="midCat"/>${units(
        chart.categoryAxisScale
      )}</c:valAx>` +
      `<c:valAx><c:axId val="${AX.val}"/>${scaling(
        chart.valueAxis
      )}<c:delete val="${deleted("value")}"/><c:axPos val="${side(
        category,
        "l",
        "r"
      )}"/>${valueGrid}${axisTitle(
        chart.valueAxisTitle,
        "valueAxisTitle"
      )}${valueNumFmt(chart.valueAxis, linked.value, percentAxis.primary)}${common(
        "valueAxis",
        valueLabels
      )}<c:crossAx val="${
        AX.cat
      }"/>${crosses(category)}<c:crossBetween val="midCat"/>${units(
        chart.valueAxis
      )}</c:valAx>`;
  } else if (!pie) {
    axes =
      catAx(
        AX.cat,
        AX.val,
        false,
        axisTitle(chart.categoryAxisTitle, "categoryAxisTitle")
      ) +
      `<c:valAx><c:axId val="${AX.val}"/>${scaling(
        chart.valueAxis
      )}<c:delete val="${deleted(
        "value"
      )}"/><c:axPos val="${valPos}"/>${valueGrid}${axisTitle(
        chart.valueAxisTitle,
        "valueAxisTitle"
      )}${valueNumFmt(chart.valueAxis, linked.value, percentAxis.primary)}${common(
        "valueAxis",
        valueLabels
      )}<c:crossAx val="${AX.cat}"/>${crosses(
        category
      )}<c:crossBetween val="${between}"/>${units(chart.valueAxis)}</c:valAx>`;
    if (hasSecondary) {
      const title2 = axisTitle(second?.title, "secondaryCategoryAxisTitle");
      axes +=
        (points ? secondX(title2) : catAx(AX.cat2, AX.val2, true, title2)) +
        `<c:valAx><c:axId val="${AX.val2}"/>${scaling(
          chart.secondaryValueAxis
        )}<c:delete val="${Number(
          chart.axes?.secondaryValue === false
        )}"/><c:axPos val="${valPos2}"/>${gridlines(
          !!chart.secondaryGridlines,
          !!chart.secondaryMinorGridlines
        )}${axisTitle(
          chart.secondaryValueAxisTitle,
          "secondaryValueAxisTitle"
        )}${valueNumFmt(chart.secondaryValueAxis, linked.secondary, percentAxis.secondary)}${common(
          "secondaryValueAxis",
          chart.secondaryValueAxis?.labelPosition
        )}<c:crossAx val="${AX.cat2}"/>${crosses(
          place(second, usual.onCategories)
        )}<c:crossBetween val="${
          points ? "midCat" : (second?.crossBetween ?? between)
        }"/>${units(chart.secondaryValueAxis)}</c:valAx>`;
    }
  }
  const dataTable =
    chart.dataTable && !pie && !xy
      ? `<c:dTable><c:showHorzBorder val="1"/><c:showVertBorder val="1"/><c:showOutline val="1"/><c:showKeys val="${
          chart.dataTable.legendKeys === false ? 0 : 1
        }"/></c:dTable>`
      : "";

  const legendPos = { right: "r", left: "l", top: "t", bottom: "b" } as const;
  const legend =
    chart.legend === "none"
      ? ""
      : `<c:legend><c:legendPos val="${
          legendPos[chart.legend ?? "right"]
        }"/>${legendEntriesXml(chart)}<c:overlay val="0"/>${shapeProps(formats.legend ?? {})}${textProps(
          formats.legend
        )}</c:legend>`;
  const titleLink = linkOf("title");
  const title = titleLink
    ? chartTitleText(ctx, chart, "title")
    : chart.title?.trim();
  const blanks = { gap: "gap", zero: "zero", span: "span" }[
    chart.displayBlanksAs ?? "gap"
  ];
  const displayOptions = chart.displayNaAsBlank
    ? `<c:extLst><c:ext uri="${EXT_C16R3}" xmlns:c16r3="${NS_C16R3}"><c16r3:dataDisplayOptions16><c16r3:dispNaAsBlank val="1"/></c16r3:dataDisplayOptions16></c:ext></c:extLst>`
    : "";

  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<c:chartSpace xmlns:c="${NS_C}" xmlns:a="${NS_A}" xmlns:r="${NS_R}">` +
    `<c:roundedCorners val="0"/><c:chart>${
      title || titleLink
        ? richTitle(title ?? "", 1400, {
            link: titleLink,
            overlay: !!chart.titleOverlay,
            format: formats.title,
            spPr: shapeProps(formats.title ?? {}),
          })
        : ""
    }<c:autoTitleDeleted val="${
      title || titleLink ? 0 : 1
    }"/><c:plotArea><c:layout/>${groups}${axes}${dataTable}${shapeProps(
      formats.plotArea ?? {}
    )}</c:plotArea>${legend}<c:plotVisOnly val="${
      chart.plotVisibleOnly === false ? 0 : 1
    }"/><c:dispBlanksAs val="${blanks}"/>${displayOptions}</c:chart>` +
    `${shapeProps(chartAreaFormat(chart))}${userShapesRef(chart)}</c:chartSpace>`
  );
}

/** The chart area's format with the colours it has by default. */
export function chartAreaFormat({ formats }: Chart): ChartElementFormat {
  const area = formats?.chartArea ?? {};
  return {
    ...area,
    fill: area.fill === undefined ? "#FFFFFF" : area.fill,
    line: area.line === undefined ? "#D9D9D9" : area.line,
  };
}
