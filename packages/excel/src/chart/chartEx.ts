/**
 * Office 2016 chart types (waterfall, histogram, Pareto, box and whisker,
 * funnel) are stored as "chartex" parts (xl/charts/chartExN.xml, namespace
 * http://schemas.microsoft.com/office/drawing/2014/chartex) and anchored
 * in the drawing through mc:AlternateContent. This module writes and reads
 * those parts.
 */
import {
  isOffice2016Chart,
  readChartRange,
  Chart,
  ChartAxisNumberFormat,
  ChartBoxOptions,
  chartColor,
  ChartElementFormat,
  chartTitleLink,
  chartTitleText,
  ChartTitleKey,
  ChartHistogramBinning,
  ChartLegendPosition,
  ChartRange,
  ChartSeries,
  ChartType,
  resolveChartModel,
} from "@lofcz/tinysheet-core";
import { colorIn, DEFAULT_THEME_COLORS, ThemeColors } from "../shapes/color";
import {
  chartAreaFormat,
  hex,
  NS_A,
  NS_R,
  referenceText,
  SheetsCtx,
  solidFill,
  cellValues,
} from "./chartXml";
import {
  shapeFormat,
  shapeProps,
  textFormat,
  textProps,
} from "./elementFormats";
import {
  type ImportChartOptions,
  type ImportedChart,
  readChartAreaFormat,
} from "./importXlsx";
import { BlankBudget, blankBudget, pointIndex, pointList } from "./pointList";
import {
  child,
  children,
  escapeXmlText as esc,
  find,
  findAll,
  parseXml,
  XmlNode,
} from "./xml";

export const NS_CX = "http://schemas.microsoft.com/office/drawing/2014/chartex";
/** mc:Choice `Requires` namespaces. */
export const NS_CX1 =
  "http://schemas.microsoft.com/office/drawing/2015/9/8/chartex";
export const NS_CX2 =
  "http://schemas.microsoft.com/office/drawing/2015/10/21/chartex";
export const REL_CHARTEX =
  "http://schemas.microsoft.com/office/2014/relationships/chartEx";
export const CT_CHARTEX = "application/vnd.ms-office.chartex+xml";

export const isChartExType = isOffice2016Chart;

/** The mc:Choice requirement of a chartex type. */
export function chartExRequires(type: ChartType) {
  return type === "funnel"
    ? { prefix: "cx2", ns: NS_CX2 }
    : { prefix: "cx1", ns: NS_CX1 };
}

function txData(ctx: SheetsCtx, ref: ChartRange | null | undefined, v: string) {
  return `<cx:tx><cx:txData>${
    ref ? `<cx:f>${esc(referenceText(ctx, ref))}</cx:f>` : ""
  }<cx:v>${esc(v)}</cx:v></cx:txData></cx:tx>`;
}

function binningXml(b: ChartHistogramBinning | undefined) {
  const attr = (name: string, v: number | undefined) =>
    v != null && Number.isFinite(v) ? ` ${name}="${v}"` : "";
  let inner = "";
  if (b?.mode === "width" && b.width && b.width > 0)
    inner = `<cx:binSize>${b.width}</cx:binSize>`;
  else if (b?.mode === "count" && b.count && b.count > 0)
    inner = `<cx:binCount>${Math.round(b.count)}</cx:binCount>`;
  return `<cx:binning intervalClosed="r"${attr(
    "underflow",
    b?.underflow
  )}${attr("overflow", b?.overflow)}>${inner}</cx:binning>`;
}

const POS: Record<string, string> = {
  center: "ctr",
  insideEnd: "inEnd",
  insideBase: "inBase",
  outsideEnd: "outEnd",
};
/** Label positions of box-and-whisker charts. */
const BOX_POS: Record<string, string> = {
  center: "ctr",
  above: "t",
  below: "b",
  left: "l",
  right: "r",
};
const positionsOf = (type: ChartType) =>
  type === "boxWhisker" ? BOX_POS : POS;

/** A `<cx:data>`: the categories and values of one series. */
function dataXml(
  id: number,
  ctx: SheetsCtx,
  s: ChartSeries | undefined,
  cats: string[],
  values: (number | null)[]
) {
  const count = Math.max(values.length, cats.length);
  let data = `<cx:data id="${id}">`;
  if (s?.categories || cats.length) {
    let pts = "";
    for (let i = 0; i < count; i += 1)
      if (cats[i]) pts += `<cx:pt idx="${i}">${esc(cats[i])}</cx:pt>`;
    data += `<cx:strDim type="cat">${
      s?.categories
        ? `<cx:f>${esc(referenceText(ctx, s.categories))}</cx:f>`
        : ""
    }<cx:lvl ptCount="${count}">${pts}</cx:lvl></cx:strDim>`;
  }
  let vpts = "";
  values.forEach((v, i) => {
    if (v != null && Number.isFinite(v))
      vpts += `<cx:pt idx="${i}">${v}</cx:pt>`;
  });
  return `${data}<cx:numDim type="val">${
    s?.values ? `<cx:f>${esc(referenceText(ctx, s.values))}</cx:f>` : ""
  }<cx:lvl ptCount="${values.length}" formatCode="General">${vpts}</cx:lvl></cx:numDim></cx:data>`;
}

function uid(i: number) {
  const h = (n: number) => n.toString(16).toUpperCase().padStart(8, "0");
  return `{${h(0x6d3a0000 + i)}-0000-4000-8000-${h(i)}0000}`;
}

/** chartex part for a waterfall, histogram, Pareto or funnel chart. */
export function chartExToXml(ctx: SheetsCtx, chart: Chart): string {
  const model = resolveChartModel(ctx, chart);
  const { type } = chart;
  const s: ChartSeries | undefined = chart.series[0];
  const m = model.series[0];
  const values = cellValues(ctx, s?.values, m?.values ?? []);
  const cats = model.categories;

  let data = dataXml(
    0,
    ctx,
    s,
    s?.categories || type !== "histogram" ? cats : [],
    values
  );

  const nameXml = (item: ChartSeries | undefined, name = "Series1") =>
    txData(ctx, item?.nameRef && !item.name ? item.nameRef : null, name);
  const tx = nameXml(s, m?.name);
  const color = hex(s?.color, chartColor(chart, 0));
  const o = chart.dataLabelOptions ?? {};
  const labels = chart.dataLabels
    ? `<cx:dataLabels${
        o.position && positionsOf(type)[o.position]
          ? ` pos="${positionsOf(type)[o.position]}"`
          : ""
      }>${
        o.numberFormat
          ? `<cx:numFmt formatCode="${esc(o.numberFormat)}" sourceLinked="0"/>`
          : ""
      }<cx:visibility seriesName="${o.showSeriesName ? 1 : 0}" categoryName="${
        o.showCategory ? 1 : 0
      }" value="${o.showValue !== false ? 1 : 0}"/>${
        o.separator ? `<cx:separator>${esc(o.separator)}</cx:separator>` : ""
      }</cx:dataLabels>`
    : "";

  let series = "";
  let axes = "";
  const formats = chart.formats ?? {};
  const second = !!formats.secondaryValueAxis;
  /** The text of a title, and the cells it is linked to. */
  const titleData = (key: ChartTitleKey) => {
    const ref = chartTitleLink(chart, key);
    const text = chartTitleText(ctx, chart, key)?.trim();
    if (!text && !ref) return "";
    return `<cx:tx><cx:txData>${
      ref ? `<cx:f>${esc(referenceText(ctx, ref))}</cx:f>` : ""
    }<cx:v>${esc(text ?? "")}</cx:v></cx:txData></cx:tx>`;
  };
  const axisTitle = (key: ChartTitleKey, format?: ChartElementFormat) => {
    const tx = titleData(key);
    return tx ? `<cx:title>${tx}${textProps(format, "cx")}</cx:title>` : "";
  };
  const lines = (name: "major" | "minor", on: boolean | undefined) =>
    on
      ? `<cx:${name}Gridlines>${shapeProps(
          {
            line: formats.majorGridlines?.line,
            lineWidth: formats.majorGridlines?.lineWidth,
          },
          "cx"
        )}</cx:${name}Gridlines>`
      : "";
  /** What follows the gridlines: labels, their format, line and text. */
  const looks = (
    options: Chart["valueAxis"] | Chart["categoryAxisOptions"],
    number: ChartAxisNumberFormat | undefined,
    format: ChartElementFormat | undefined
  ) =>
    `${options?.labelPosition === "none" ? "" : "<cx:tickLabels/>"}${
      number?.sourceLinked === false
        ? `<cx:numFmt formatCode="${esc(
            number.numberFormat || "General"
          )}" sourceLinked="0"/>`
        : ""
    }${shapeProps(
      { line: format?.line, lineWidth: format?.lineWidth },
      "cx"
    )}${textProps(format, "cx")}`;
  const hiddenAttr = (hidden: boolean) => (hidden ? ' hidden="1"' : "");
  const catAxis = (gap: number) =>
    `<cx:axis id="0"${hiddenAttr(
      chart.axes?.category === false
    )}><cx:catScaling gapWidth="${
      chart.gapWidth != null
        ? Math.min(500, Math.max(0, chart.gapWidth)) / 100
        : gap
    }"/>${axisTitle("categoryAxisTitle", formats.categoryAxisTitle)}${lines(
      "major",
      chart.categoryGridlines
    )}${lines("minor", chart.minorCategoryGridlines)}${looks(
      chart.categoryAxisOptions,
      chart.categoryAxisFormat,
      formats.categoryAxis
    )}</cx:axis>`;
  const scaling = (o: Chart["valueAxis"], usual: Chart["valueAxis"] = {}) =>
    `<cx:valScaling${(["max", "min", "majorUnit", "minorUnit"] as const)
      .map((key) => {
        const v = o?.[key] ?? usual[key];
        return v != null && Number.isFinite(v) && (key.length === 3 || v > 0)
          ? ` ${key}="${v}"`
          : "";
      })
      .join("")}/>`;
  const valAxis = (hidden = chart.axes?.value === false) =>
    `<cx:axis id="1"${hiddenAttr(hidden)}>${scaling(chart.valueAxis)}${axisTitle(
      "valueAxisTitle",
      formats.valueAxisTitle
    )}${lines("major", chart.gridlines !== false)}${lines(
      "minor",
      chart.minorGridlines
    )}${looks(chart.valueAxis, chart.valueAxis, formats.valueAxis)}</cx:axis>`;

  if (type === "waterfall") {
    const totals = new Set(chart.waterfallTotals ?? []);
    const [inc, dec, tot] = [0, 1, 2].map((k) =>
      hex(chartColor(chart, k), "4472C4")
    );
    let pts = "";
    values.forEach((v, i) => {
      if (v == null) return;
      let c = v < 0 ? dec : inc;
      if (totals.has(i)) c = tot;
      if (s?.pointColors?.[i]) c = hex(s.pointColors[i], c);
      pts += `<cx:dataPt idx="${i}"><cx:spPr>${solidFill(
        c
      )}</cx:spPr></cx:dataPt>`;
    });
    const subtotals = totals.size
      ? `<cx:subtotals>${Array.from(totals)
          .sort((a, b) => a - b)
          .map((i) => `<cx:idx val="${i}"/>`)
          .join("")}</cx:subtotals>`
      : "";
    series = `<cx:series layoutId="waterfall" uniqueId="${uid(
      1
    )}">${tx}${pts}${labels}<cx:dataId val="0"/><cx:layoutPr><cx:visibility connectorLines="${
      chart.waterfallConnectors === false ? 0 : 1
    }"/>${subtotals}</cx:layoutPr></cx:series>`;
    axes = catAxis(0.5) + valAxis();
  } else if (type === "funnel") {
    series = `<cx:series layoutId="funnel" uniqueId="${uid(
      1
    )}">${tx}<cx:spPr>${solidFill(color)}</cx:spPr>${
      chart.dataLabels !== false
        ? labels ||
          '<cx:dataLabels pos="ctr"><cx:visibility seriesName="0" categoryName="0" value="1"/></cx:dataLabels>'
        : ""
    }<cx:dataId val="0"/></cx:series>`;
    axes = catAxis(0.06) + valAxis(true);
  } else if (type === "boxWhisker") {
    data = "";
    chart.series.forEach((item, i) => {
      const cells = item.categories
        ? readChartRange(ctx, item.categories).map((c) => c.display)
        : [];
      data += dataXml(
        i,
        ctx,
        item,
        cells.length ? cells : cats,
        cellValues(ctx, item.values, model.series[i]?.values ?? [])
      );
      const show = item.box ?? {};
      const flag = (on: boolean) => Number(on);
      const line = item.outline;
      series += `<cx:series layoutId="boxWhisker"${hiddenAttr(!!item.filtered)} uniqueId="${uid(
        i + 1
      )}">${nameXml(item, model.series[i]?.name)}${shapeProps(
        {
          fill: `#${hex(item.color, chartColor(chart, i))}`,
          ...(line !== undefined ? { line } : {}),
        },
        "cx"
      )}${labels}<cx:dataId val="${i}"/><cx:layoutPr><cx:visibility meanLine="${flag(
        show.meanLine === true
      )}" meanMarker="${flag(show.meanMarker !== false)}" nonoutliers="${flag(
        show.innerPoints === true
      )}" outliers="${flag(
        show.outliers !== false
      )}"/><cx:statistics quartileMethod="${
        show.quartileMethod === "inclusive" ? "inclusive" : "exclusive"
      }"/></cx:layoutPr></cx:series>`;
    });
    axes = catAxis(1) + valAxis();
  } else {
    // histogram and Pareto
    const textCats =
      type === "pareto" &&
      cats.some((c) => c !== "" && !Number.isFinite(Number(c)));
    const layout = textCats ? "<cx:aggregation/>" : binningXml(chart.binning);
    series = `<cx:series layoutId="clusteredColumn" uniqueId="${uid(
      1
    )}" formatIdx="0">${tx}<cx:spPr>${solidFill(
      color
    )}</cx:spPr>${labels}<cx:dataId val="0"/><cx:layoutPr>${layout}</cx:layoutPr>${
      type === "pareto" ? "<cx:axisId>1</cx:axisId>" : ""
    }</cx:series>`;
    if (type === "pareto") {
      series += `<cx:series layoutId="paretoLine" ownerIdx="0" uniqueId="${uid(
        2
      )}" formatIdx="1"><cx:spPr><a:ln w="28575">${solidFill(
        hex(chartColor(chart, 1), "ED7D31")
      )}</a:ln></cx:spPr><cx:axisId>2</cx:axisId></cx:series>`;
    }
    axes = catAxis(0) + valAxis();
    if (type === "pareto")
      axes += `<cx:axis id="2"${hiddenAttr(
        chart.axes?.secondaryValue === false
      )}>${scaling(chart.secondaryValueAxis, { max: 1, min: 0 })}${axisTitle(
        "secondaryValueAxisTitle",
        formats.secondaryValueAxisTitle
      )}<cx:units unit="percentage"/>${lines(
        "major",
        chart.secondaryGridlines
      )}${lines("minor", chart.secondaryMinorGridlines)}${looks(
        chart.secondaryValueAxis,
        chart.secondaryValueAxis,
        second ? formats.secondaryValueAxis : formats.valueAxis
      )}</cx:axis>`;
  }

  const legendPos = { right: "r", left: "l", top: "t", bottom: "b" } as const;
  const legend =
    chart.legend && chart.legend !== "none"
      ? `<cx:legend pos="${legendPos[chart.legend]}" align="ctr" overlay="0">${shapeProps(formats.legend, "cx")}${textProps(
          formats.legend,
          "cx"
        )}</cx:legend>`
      : "";
  const titleTx = titleData("title");
  const title = titleTx
    ? `<cx:title pos="t" align="ctr" overlay="${Number(!!chart.titleOverlay)}">${titleTx}${shapeProps(formats.title, "cx")}${textProps(
        formats.title,
        "cx"
      )}</cx:title>`
    : "";
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<cx:chartSpace xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:cx="${NS_CX}">` +
    `<cx:chartData>${data}</cx:chartData>` +
    `<cx:chart>${title}<cx:plotArea><cx:plotAreaRegion>${series}</cx:plotAreaRegion>${axes}${shapeProps(
      formats.plotArea,
      "cx"
    )}</cx:plotArea>${legend}</cx:chart>` +
    `${
      formats.chartArea ? shapeProps(chartAreaFormat(chart), "cx") : ""
    }</cx:chartSpace>`
  );
}

// ---------------------------------------------------------------------------
// Import
// ---------------------------------------------------------------------------

function textOf(node: XmlNode | undefined) {
  if (!node) return "";
  const v = child(node, "tx", "txData", "v");
  if (v) return v.text.trim();
  return findAll(node, "t")
    .map((t) => t.text)
    .join("")
    .trim();
}

function levelPoints(dim: XmlNode | undefined, blanks: BlankBudget): string[] {
  const lvl = child(dim, "lvl");
  if (!lvl) return [];
  const n = parseInt(lvl.attrs.ptCount ?? "", 10);
  const points: { index: number; value: string }[] = [];
  children(lvl, "pt").forEach((pt, i) => {
    const index = pt.attrs.idx == null ? i : pointIndex(pt.attrs.idx);
    if (index != null) points.push({ index, value: pt.text });
  });
  return pointList(points, Number.isFinite(n) ? n : 0, blanks);
}

function num(v: string | undefined) {
  if (v == null || v === "" || v === "auto") return undefined;
  const n = Number(v);
  return Number.isFinite(n) ? n : undefined;
}

/** Box and whisker: what a series shows, its outline, whether it is hidden. */
function readBox(series: ChartSeries, node: XmlNode, theme: ThemeColors) {
  const layoutPr = child(node, "layoutPr");
  const visibility = child(layoutPr, "visibility")?.attrs ?? {};
  const box: ChartBoxOptions = {};
  if (on(visibility.meanLine)) box.meanLine = true;
  if (visibility.meanMarker != null && !on(visibility.meanMarker))
    box.meanMarker = false;
  if (on(visibility.nonoutliers)) box.innerPoints = true;
  if (visibility.outliers != null && !on(visibility.outliers))
    box.outliers = false;
  if (child(layoutPr, "statistics")?.attrs.quartileMethod === "inclusive")
    box.quartileMethod = "inclusive";
  if (Object.keys(box).length) series.box = box;
  const line = shapeFormat(child(node, "spPr"), theme)?.line;
  if (line !== undefined) series.outline = line;
  if (on(node.attrs.hidden)) series.filtered = true;
}

/** A series with its data, which is in another place of the part. */
function readExSeries(
  node: XmlNode,
  space: XmlNode | undefined,
  type: ChartType,
  opts: ImportChartOptions,
  theme: ThemeColors,
  blanks: BlankBudget
): ChartSeries {
  const dataId = child(node, "dataId")?.attrs.val ?? "0";
  const dataNode = children(child(space, "chartData"), "data").find(
    (d) => (d.attrs.id ?? "0") === dataId
  );
  const catDim =
    children(dataNode, "strDim").find((d) => d.attrs.type === "cat") ??
    children(dataNode, "numDim").find((d) => d.attrs.type === "cat");
  const valDim = children(dataNode, "numDim").find(
    (d) => (d.attrs.type ?? "val") === "val"
  );

  const series: ChartSeries = { values: null };
  const valRef = child(valDim, "f")?.text.trim();
  series.values = valRef ? opts.resolveRange(valRef) : null;
  const cachedValues = levelPoints(valDim, blanks).map((v) => num(v) ?? null);
  const cache: NonNullable<ChartSeries["cache"]> = {};
  if (cachedValues.length) cache.values = cachedValues;
  if (catDim) {
    const catRef = child(catDim, "f")?.text.trim();
    const range = catRef ? opts.resolveRange(catRef) : null;
    if (range) series.categories = range;
    const cats = levelPoints(catDim, blanks);
    if (cats.length) cache.categories = cats;
  }
  const txNode = child(node, "tx", "txData");
  const nameRef = child(txNode, "f")?.text.trim();
  const nameCached = child(txNode, "v")?.text;
  if (nameRef) {
    const range = opts.resolveRange(nameRef);
    if (range) series.nameRef = range;
    else if (nameCached) series.name = nameCached;
  } else if (nameCached != null) series.name = nameCached;
  if (nameCached) cache.name = nameCached;
  if (Object.keys(cache).length) series.cache = cache;
  const color = colorIn(child(node, "spPr", "solidFill"), theme)?.color;
  if (color && type !== "waterfall") series.color = color;
  if (type === "boxWhisker") readBox(series, node, theme);
  return series;
}

/** Parse a chartex part; null for layouts TinySheet cannot draw. */
export function importChartExXml(
  xml: string,
  opts: ImportChartOptions
): ImportedChart | null {
  const theme = opts.theme ?? DEFAULT_THEME_COLORS;
  const root = parseXml(xml);
  const space = find(root, "chartSpace");
  const chartNode = child(space, "chart");
  const region = find(chartNode, "plotAreaRegion");
  const seriesNodes = children(region, "series");
  const first = seriesNodes.find((s) => s.attrs.layoutId !== "paretoLine");
  if (!first) return null;
  const layout = first.attrs.layoutId;
  const pareto = seriesNodes.some((s) => s.attrs.layoutId === "paretoLine");
  let type: ChartType;
  if (layout === "waterfall") type = "waterfall";
  else if (layout === "funnel") type = "funnel";
  else if (layout === "boxWhisker") type = "boxWhisker";
  else if (layout === "clusteredColumn") type = pareto ? "pareto" : "histogram";
  else return null;

  const blanks = blankBudget();
  const read = (node: XmlNode) =>
    readExSeries(node, space, type, opts, theme, blanks);
  // the other types have one series
  const series =
    type === "boxWhisker"
      ? seriesNodes.filter((s) => s.attrs.layoutId === layout).map(read)
      : [read(first)];

  const out: ImportedChart = { type, series };
  const links: NonNullable<Chart["titleLinks"]> = {};
  const readTitle = (key: ChartTitleKey, node: XmlNode | undefined) => {
    const text = textOf(node);
    const f = child(node, "tx", "txData", "f")?.text.trim();
    const ref = f ? opts.resolveRange(f) : null;
    if (!ref) return text;
    links[key] = { ref, text: text || " " };
    return text || " ";
  };
  const title = readTitle("title", child(chartNode, "title"));
  if (title) out.title = title;
  if (/^(1|true)$/.test(child(chartNode, "title")?.attrs.overlay ?? ""))
    out.titleOverlay = true;
  const labels = child(first, "dataLabels");
  if (labels) {
    const vis = child(labels, "visibility");
    out.dataLabels = true;
    const o: NonNullable<Chart["dataLabelOptions"]> = {};
    if (vis?.attrs.value === "0") o.showValue = false;
    if (vis?.attrs.categoryName === "1") o.showCategory = true;
    if (vis?.attrs.seriesName === "1") o.showSeriesName = true;
    const pos = Object.entries(positionsOf(type)).find(
      ([, v]) => v === labels.attrs.pos
    );
    if (pos) o.position = pos[0] as NonNullable<typeof o.position>;
    const fmt = child(labels, "numFmt")?.attrs.formatCode;
    if (fmt) o.numberFormat = fmt;
    const separator = child(labels, "separator")?.text;
    if (separator) o.separator = separator;
    if (Object.keys(o).length) out.dataLabelOptions = o;
  } else if (type === "funnel") out.dataLabels = false;

  const layoutPr = child(first, "layoutPr");
  if (type === "waterfall") {
    const totals = children(child(layoutPr, "subtotals"), "idx")
      .map((n) => parseInt(n.attrs.val ?? "", 10))
      .filter((n) => Number.isFinite(n));
    if (totals.length) out.waterfallTotals = totals;
    if (child(layoutPr, "visibility")?.attrs.connectorLines === "0")
      out.waterfallConnectors = false;
  }
  const binning = child(layoutPr, "binning");
  if (binning) {
    const b: ChartHistogramBinning = {};
    const size = num(
      child(binning, "binSize")?.text || child(binning, "binSize")?.attrs.val
    );
    const cnt = num(
      child(binning, "binCount")?.text || child(binning, "binCount")?.attrs.val
    );
    if (size != null) {
      b.mode = "width";
      b.width = size;
    } else if (cnt != null) {
      b.mode = "count";
      b.count = cnt;
    }
    const over = num(binning.attrs.overflow);
    const under = num(binning.attrs.underflow);
    if (over != null) b.overflow = over;
    if (under != null) b.underflow = under;
    if (Object.keys(b).length) out.binning = b;
  }

  const axes = children(find(chartNode, "plotArea"), "axis");
  const catAxis = axes.find((a) => child(a, "catScaling"));
  const valueAxes = axes.filter((a) => child(a, "valScaling"));
  // the axis of the line is in percent
  const line = seriesNodes.find((s) => s.attrs.layoutId === "paretoLine");
  const lineAxis = child(line, "axisId")?.text.trim();
  const secondAxis = pareto
    ? (valueAxes.find((a) => a.attrs.id === lineAxis) ??
      valueAxes.find((a) => a.attrs.id === "2"))
    : undefined;
  const valAxis = valueAxes.find((a) => a !== secondAxis);
  // a fraction of a bar here; each type has its own default
  const gap = num(child(catAxis, "catScaling")?.attrs.gapWidth);
  const gapWidth = gap != null && gap >= 0 ? Math.round(gap * 100) : undefined;
  const usual =
    { waterfall: 50, funnel: 6, boxWhisker: 100 }[type as string] ?? 0;
  if (gapWidth != null && gapWidth !== usual)
    out.gapWidth = Math.min(500, gapWidth);
  const catTitle = readTitle("categoryAxisTitle", child(catAxis, "title"));
  const valTitle = readTitle("valueAxisTitle", child(valAxis, "title"));
  if (catTitle) out.categoryAxisTitle = catTitle;
  if (valTitle) out.valueAxisTitle = valTitle;
  out.gridlines = !!child(valAxis, "majorGridlines");
  const secTitle = readTitle(
    "secondaryValueAxisTitle",
    child(secondAxis, "title")
  );
  if (secTitle) out.secondaryValueAxisTitle = secTitle;
  if (Object.keys(links).length) out.titleLinks = links;

  readAxes(out, { catAxis, valAxis, secondAxis }, theme);
  const legend = child(chartNode, "legend");
  const legendMap: Record<string, ChartLegendPosition> = {
    l: "left",
    t: "top",
    b: "bottom",
    r: "right",
  };
  out.legend = legend
    ? (legendMap[legend.attrs.pos ?? "r"] ?? "right")
    : "none";
  const formats: NonNullable<Chart["formats"]> = { ...out.formats };
  const set = (
    key: keyof typeof formats,
    node: XmlNode | undefined,
    texts = true
  ) => {
    const f = {
      ...shapeFormat(child(node, "spPr"), theme),
      ...(texts ? elementText(node, theme) : {}),
    };
    if (Object.keys(f).length) formats[key] = f;
  };
  set("title", child(chartNode, "title"));
  set("legend", legend);
  set("plotArea", find(chartNode, "plotArea"), false);
  const area = readChartAreaFormat(root, theme);
  if (area) formats.chartArea = area;
  if (Object.keys(formats).length) out.formats = formats;
  return out;
}

/** The text of a title is formatted where it stands or for all of it. */
function elementText(node: XmlNode | undefined, theme: ThemeColors) {
  return {
    ...textFormat(child(node, "txPr"), theme),
    ...textFormat(child(node, "tx"), theme),
  };
}

const on = (value: string | undefined) => value === "1" || value === "true";

/** Bounds, units, number format, labels, gridlines and looks of the axes. */
function readAxes(
  out: ImportedChart,
  axes: Record<"catAxis" | "valAxis" | "secondAxis", XmlNode | undefined>,
  theme: ThemeColors
) {
  const { catAxis, valAxis, secondAxis } = axes;
  const number = (axis: XmlNode | undefined): ChartAxisNumberFormat => {
    const fmt = child(axis, "numFmt")?.attrs;
    return fmt?.formatCode && !on(fmt.sourceLinked)
      ? { numberFormat: fmt.formatCode, sourceLinked: false }
      : {};
  };
  const labels = (axis: XmlNode | undefined) =>
    axis && !child(axis, "tickLabels")
      ? { labelPosition: "none" as const }
      : {};
  const scale = (axis: XmlNode | undefined, usual: Chart["valueAxis"] = {}) => {
    const attrs = child(axis, "valScaling")?.attrs ?? {};
    const bounds: NonNullable<Chart["valueAxis"]> = {};
    (["min", "max", "majorUnit", "minorUnit"] as const).forEach((key) => {
      const v = num(attrs[key]);
      if (v != null && v !== usual[key] && (key.length === 3 || v > 0))
        bounds[key] = v;
    });
    return { ...bounds, ...number(axis), ...labels(axis) };
  };
  const visible: NonNullable<Chart["axes"]> = {};
  if (on(catAxis?.attrs.hidden)) visible.category = false;
  // that of a funnel never shows
  if (on(valAxis?.attrs.hidden) && out.type !== "funnel") visible.value = false;
  if (on(secondAxis?.attrs.hidden)) visible.secondaryValue = false;
  if (Object.keys(visible).length) out.axes = visible;

  if (child(catAxis, "majorGridlines")) out.categoryGridlines = true;
  if (child(catAxis, "minorGridlines")) out.minorCategoryGridlines = true;
  if (child(valAxis, "minorGridlines")) out.minorGridlines = true;
  if (child(secondAxis, "majorGridlines")) out.secondaryGridlines = true;
  if (child(secondAxis, "minorGridlines")) out.secondaryMinorGridlines = true;

  const value = scale(valAxis);
  if (Object.keys(value).length) out.valueAxis = value;
  const secondary = scale(secondAxis, { min: 0, max: 1 });
  if (Object.keys(secondary).length) out.secondaryValueAxis = secondary;
  const format = number(catAxis);
  if (Object.keys(format).length) out.categoryAxisFormat = format;
  const category = labels(catAxis);
  if (Object.keys(category).length) out.categoryAxisOptions = category;

  const formats: NonNullable<Chart["formats"]> = {};
  const set = (
    key: keyof typeof formats,
    { fill, ...f }: ChartElementFormat
  ) => {
    if (Object.keys(f).length) formats[key] = f;
  };
  (
    [
      ["categoryAxis", catAxis],
      ["valueAxis", valAxis],
      ["secondaryValueAxis", secondAxis],
    ] as const
  ).forEach(([key, axis]) => {
    set(key, {
      ...shapeFormat(child(axis, "spPr"), theme),
      ...textFormat(child(axis, "txPr"), theme),
    });
    set(`${key}Title`, elementText(child(axis, "title"), theme));
  });
  if (secondAxis && formats.valueAxis && !formats.secondaryValueAxis)
    formats.secondaryValueAxis = {};
  set("majorGridlines", {
    ...shapeFormat(child(valAxis, "majorGridlines", "spPr"), theme),
  });
  if (Object.keys(formats).length) out.formats = formats;
}
