import type { ChartEffects } from "./effects";
/**
 * Types shared by the pure SVG chart renderers. Nothing in this folder touches
 * the workbook context, so both the sheet chart layer (core/react) and the
 * xlsx importer/exporter (excel) can render charts with it.
 */

/** Chart families supported by the renderer (Excel naming). */
export type ChartType =
  | "column"
  | "bar"
  | "line"
  | "area"
  | "pie"
  | "doughnut"
  | "scatter"
  /** Per-series column / line / area, optionally on a secondary axis. */
  | "combo"
  | "radar"
  | "bubble"
  | "waterfall"
  | "histogram"
  | "pareto"
  | "boxWhisker"
  | "funnel"
  | "stock";

/** How one series of a combo chart is drawn. */
export type ChartSeriesType = "column" | "line" | "area" | "bar";

export type ChartTrendlineType =
  | "linear"
  | "exponential"
  | "logarithmic"
  | "polynomial"
  | "power"
  | "movingAverage";

export type ChartTrendline = {
  type: ChartTrendlineType;
  /** Polynomial order (2–6). */
  order?: number;
  /** Moving-average period (>= 2). */
  period?: number;
  /** Forecast forward / backward, in x units (categories for category charts). */
  forward?: number;
  backward?: number;
  /** Force the intercept (linear, polynomial, exponential). */
  intercept?: number;
  displayEquation?: boolean;
  displayRSquared?: boolean;
  /** Custom legend name. */
  name?: string;
  color?: string;
  /** Its legend entry was deleted (c:legendEntry). */
  legendHidden?: boolean;
};

export type ChartErrorBarType =
  | "fixed"
  | "percentage"
  | "stdDev"
  | "stdErr"
  | "custom";

export type ChartErrorBars = {
  type: ChartErrorBarType;
  /** Fixed amount, percentage, or number of standard deviations. */
  value?: number;
  include?: "both" | "plus" | "minus";
  /** Draw end caps (default true). */
  endCap?: boolean;
  color?: string;
};

export type ChartDataLabelPosition =
  | "auto"
  | "center"
  | "insideEnd"
  | "insideBase"
  | "outsideEnd"
  | "above"
  | "below"
  | "left"
  | "right"
  | "bestFit";

export type ChartDataLabelOptions = {
  /** Default true (unless another part is chosen). */
  showValue?: boolean;
  showCategory?: boolean;
  showSeriesName?: boolean;
  /** Pie and doughnut: percentage of the total. */
  showPercent?: boolean;
  position?: ChartDataLabelPosition;
  /** Excel number format for values (`0.0`, `#,##0`, `0%`...). */
  numberFormat?: string;
  /** Between the parts (default ", "). */
  separator?: string;
  /**
   * Labels on the last point of each series only (Quick Layout 6: "Data
   * Labels on Last Category"); in xlsx a c:dLbl for that point.
   */
  lastPointOnly?: boolean;
};

export type ChartHistogramBinning = {
  /** auto (Scott's rule), a bin width, or a number of bins. */
  mode?: "auto" | "width" | "count";
  width?: number;
  count?: number;
  /** Values above go into one `> overflow` bin. */
  overflow?: number;
  /** Values at or below go into one `≤ underflow` bin. */
  underflow?: number;
};

/** Box and whisker: what a series shows (Format Data Series). */
export type ChartBoxOptions = {
  /** How quartiles are found: without the median (default) or with it. */
  quartileMethod?: "exclusive" | "inclusive";
  /** A line from mean to mean of the categories (default false). */
  meanLine?: boolean;
  /** A cross at the mean (default true). */
  meanMarker?: boolean;
  /** The points between the whiskers (default false). */
  innerPoints?: boolean;
  /** The points beyond the whiskers (default true). */
  outliers?: boolean;
};

export type ChartRadarStyle = "marker" | "line" | "filled";

/** High-low-close or open-high-low-close. */
export type ChartStockVariant = "hlc" | "ohlc";

/**
 * Visual preset applied on top of the theme (a chart style from the style
 * gallery).
 */
export type ChartStyleSpec = {
  /** Plot area fill (behind the gridlines). */
  plotFill?: string;
  /** Outline drawn around bars, slices, areas and bubbles. */
  seriesOutline?: string;
  seriesOutlineWidth?: number;
  /** Opacity of area / bar fills. */
  fillOpacity?: number;
  /** Dashed gridlines. */
  gridDash?: boolean;
  titleBold?: boolean;
  /** Line series width. */
  lineWidth?: number;
  markerSize?: number;
  /** Gap between bars as a fraction of a bar (Excel's gap width / 100). */
  gapWidth?: number;
  /** Rounded bar ends. */
  barRadius?: number;
};

/** Series grouping for column, bar, line and area charts. */
export type ChartGrouping = "clustered" | "stacked" | "percentStacked";

/** The series of one type on one axis. */
export type ChartGroupKey =
  | "column"
  | "line"
  | "area"
  | "secondaryColumn"
  | "secondaryLine"
  | "secondaryArea";

export type ChartLegendPosition = "right" | "left" | "top" | "bottom" | "none";

/** Format Axis › Labels › Label Position (c:tickLblPos). */
export type ChartTickLabelPosition = "nextTo" | "low" | "high" | "none";

/** Explicit value-axis bounds / major unit (c:scaling / c:majorUnit). */
export type ChartValueAxisOptions = {
  min?: number;
  max?: number;
  majorUnit?: number;
  /**
   * Distance of the minor gridlines (c:minorUnit); absent: half the major
   * unit. Not used by logarithmic axes.
   */
  minorUnit?: number;
  /** Values in reverse order (c:orientation maxMin). */
  reversed?: boolean;
  /**
   * Where the category (X) axis crosses this one: at its lowest or highest
   * value, or at `crossesAt`; absent: at zero, or the end next to it.
   * Bars and areas start there. (In xlsx: c:crosses, c:crossesAt of the
   * category axis.)
   */
  crosses?: "min" | "max";
  crossesAt?: number;
  /**
   * Tick labels beside the axis line, at the low or high end of the axis
   * across, or none; absent: beside the line where the place the axis
   * crosses is set, else at the low end.
   */
  labelPosition?: ChartTickLabelPosition;
  /** Logarithmic scale with this base, 2–1000 (c:logBase). */
  logBase?: number;
  /**
   * Format Axis › Number › Format Code, used when `sourceLinked` is false
   * (c:numFmt formatCode).
   */
  numberFormat?: string;
  /**
   * Linked to source (default true): the tick labels take the number
   * format of the source cells (c:numFmt sourceLinked="1").
   */
  sourceLinked?: boolean;
};

/** Bounds and scale of the X axis of scatter and bubble charts. */
export type ChartAxisScale = Pick<
  ChartValueAxisOptions,
  "min" | "max" | "majorUnit" | "minorUnit" | "logBase"
>;

/** Order and crossing of the category (X) axis. */
export type ChartCategoryAxisOptions = {
  /** Categories in reverse order (c:orientation maxMin). */
  reversed?: boolean;
  /**
   * Where the value axis crosses this one: at the first or last category, or
   * at `crossesAt` (a category's number from 1; the serial number of a date
   * axis' date; the X value of scatter and bubble charts); absent: at the first. (In xlsx: c:crosses, c:crossesAt
   * of the value axis.)
   */
  crosses?: "min" | "max";
  crossesAt?: number;
  /**
   * Axis position: the value axis crosses between the categories or on them
   * (c:crossBetween); absent: on them in area charts, else between.
   */
  crossBetween?: "between" | "midCat";
  /** Where the labels stand, see `ChartValueAxisOptions`. */
  labelPosition?: ChartTickLabelPosition;
  /** Interval between labels, in categories (c:tickLblSkip); absent: auto. */
  labelInterval?: number;
  /** Format Axis › Axis Type › Text axis: dates stay categories. */
  text?: boolean;
  /**
   * Format Axis › Axis Type › Date axis (c:dateAx): the categories, when
   * they are dates, stand at their distance in time.
   */
  date?: ChartDateAxisOptions;
};

export type ChartTimeUnit = "days" | "months" | "years";

export type ChartDateAxisOptions = {
  /** Smallest unit shown; absent: that of the dates' smallest distance. */
  baseUnit?: ChartTimeUnit;
  majorUnit?: number;
  majorTimeUnit?: ChartTimeUnit;
  minorUnit?: number;
  minorTimeUnit?: ChartTimeUnit;
  /** First and last date, serial numbers. */
  min?: number;
  max?: number;
  /** False: a date axis by choice, not by the type of the data (c:auto). */
  auto?: boolean;
};

/**
 * The category axis of the series on the secondary axis. Order and axis
 * position are those of the primary one when absent; the secondary value
 * axis crosses it opposite the primary one unless set.
 */
export type ChartSecondaryCategoryAxis = ChartCategoryAxisOptions &
  ChartAxisNumberFormat & {
    /**
     * The axis is shown. One that is not (Excel's default) is kept for the
     * file; the series follow the primary axis.
     */
    visible?: boolean;
    title?: string;
    /** Major and minor gridlines of the axis, when it is shown. */
    gridlines?: boolean;
    minorGridlines?: boolean;
  };

/** Number format of the category (X) axis: Format Axis › Number. */
export type ChartAxisNumberFormat = Pick<
  ChartValueAxisOptions,
  "numberFormat" | "sourceLinked"
>;

/** Fill, outline and text colour of a chart element (the Format tab). */
export type ChartElementFormat = {
  /** Fill colour; null: No Fill. */
  fill?: string | null;
  /** Outline colour; null: No Outline. */
  line?: string | null;
  /** Outline width in px. */
  lineWidth?: number;
  /** Text fill (WordArt Styles › Text Fill). */
  text?: string;
  /** Text outline (WordArt Styles › Text Outline); null: none. */
  textOutline?: string | null;
  /** Shape Effects › Shadow (an outer shadow); see `effects`. */
  shadow?: boolean;
  /** Shape Effects (shadow, glow, soft edges, bevel, 3-D rotation). */
  effects?: ChartEffects;
  /** WordArt Styles › Text Effects of the element's text. */
  textEffects?: ChartEffects;
  /** WordArt style preset applied (Format › WordArt Styles gallery). */
  wordArt?: number;
};

/** Chart elements that carry a format (series format on the series). */
export type ChartFormatKey =
  | "chartArea"
  | "plotArea"
  | "title"
  | "legend"
  | "categoryAxis"
  | "valueAxis"
  | "categoryAxisTitle"
  | "valueAxisTitle"
  | "majorGridlines"
  // absent: as the primary axis and its title
  | "secondaryCategoryAxis"
  | "secondaryValueAxis"
  | "secondaryCategoryAxisTitle"
  | "secondaryValueAxisTitle";

export type ChartFormats = Partial<Record<ChartFormatKey, ChartElementFormat>>;

/** Preset dashes of a line (a:prstDash). */
export type ChartLineDash =
  | "solid"
  | "dash"
  | "dot"
  | "dashDot"
  | "lgDash"
  | "sysDash"
  | "sysDot";

/** Format Data Series › Line and Marker, of line and scatter charts. */
export type ChartSeriesLine = {
  /** False: no line. Absent: as the chart has it. */
  lines?: boolean;
  /** Whether the points have markers. Absent: as the chart has it. */
  markers?: boolean;
  marker?: ChartMarker;
  /** Points whose marker is another one, or none (null), by their index. */
  pointMarkers?: Record<number, ChartMarker | null>;
  /** Width in points (default 2.25). */
  lineWidth?: number;
  lineDash?: ChartLineDash;
};

/** Built-in markers (ST_MarkerStyle); no marker is `markers: false`. */
export type ChartMarkerSymbol =
  | "circle"
  | "square"
  | "diamond"
  | "triangle"
  | "x"
  | "star"
  | "dot"
  | "dash"
  | "plus";

/** Format Data Series › Marker: what the markers of a series look like. */
export type ChartMarker = {
  /** Default: a circle. */
  symbol?: ChartMarkerSymbol;
  /** Size in points, 2–72 (default 5). */
  size?: number;
  /** Fill and line; null: none. Absent: the colour of the series. */
  fill?: string | null;
  line?: string | null;
  /** Width of the line in points (default 0.75). */
  lineWidth?: number;
};

/** One plottable series after its references have been resolved. */
export type ChartRenderErrorBars = ChartErrorBars & {
  /** Custom amounts, resolved from their ranges. */
  plusValues?: (number | null)[];
  minusValues?: (number | null)[];
};

export type ChartRenderSeries = {
  name: string;
  color: string;
  /** Index of the series in the chart (element ids, filtered series). */
  index?: number;
  /** Not plotted (Chart Filters): dropped before drawing. */
  hidden?: boolean;
  /** Outline of bars / slices / areas; null: none. */
  outline?: string | null;
  /** Shape Effects › Shadow. */
  shadow?: boolean;
  /** Shape Effects of the series. */
  effects?: ChartEffects;
  /**
   * Missing points the line passes over instead of breaking (#N/A, and
   * empty cells with "Connect data points with line").
   */
  connect?: boolean[];
  /** Y values; `null` is a blank cell (a gap in line charts). */
  values: (number | null)[];
  /** Display text of each value (cell text), used for data labels. */
  labels?: string[];
  /**
   * X values of scatter charts, and of the scatter series of a combination,
   * which stand over its categories: 1 is the first one.
   */
  xValues?: (number | null)[];
  /** Per-point colours (pie slices, varied column colours). */
  pointColors?: string[];
  /** Per-point outlines by index; null: none. */
  pointOutlines?: Record<number, string | null>;
  /** Combo charts: how this series is drawn (default: the chart type). */
  type?: ChartSeriesType;
  /** Plot on the secondary value axis. */
  secondary?: boolean;
  /** Line and scatter charts: a smoothed line (c:smooth). */
  smooth?: boolean;
  lines?: ChartSeriesLine["lines"];
  markers?: ChartSeriesLine["markers"];
  marker?: ChartMarker;
  pointMarkers?: ChartSeriesLine["pointMarkers"];
  lineWidth?: ChartSeriesLine["lineWidth"];
  lineDash?: ChartSeriesLine["lineDash"];
  /** Not listed in the legend. */
  legendHidden?: boolean;
  /** Bubble sizes. */
  sizes?: (number | null)[];
  box?: ChartBoxOptions;
  trendlines?: ChartTrendline[];
  errorBars?: ChartRenderErrorBars;
  /** Horizontal error bars of scatter and bubble series. */
  xErrorBars?: ChartRenderErrorBars;
};

/** Localised legend texts of the renderer. */
export type ChartRenderLabels = {
  increase: string;
  decrease: string;
  total: string;
  cumulative: string;
};

/** Everything the renderer needs to draw one chart. */
export type ChartRenderModel = {
  type: ChartType;
  grouping?: ChartGrouping;
  /** Grouping of the chart groups that differ from `grouping`. */
  groupings?: Partial<Record<ChartGroupKey, ChartGrouping>>;
  /** Points that are not listed in a legend of points. */
  hiddenLegendPoints?: number[];
  title?: string;
  categoryAxisTitle?: string;
  valueAxisTitle?: string;
  legend?: ChartLegendPosition;
  dataLabels?: boolean;
  /** Major gridlines on the value axis (default true). */
  gridlines?: boolean;
  /** Point markers on line and scatter charts (default true). */
  markers?: boolean;
  /** Scatter charts: connect points with lines. */
  scatterLines?: boolean;
  /** Each point of a single-series chart gets its own colour. */
  varyColors?: boolean;
  valueAxis?: ChartValueAxisOptions;
  /** X axis bounds and scale (scatter, bubble). */
  categoryAxisScale?: ChartAxisScale;
  categoryAxisOptions?: ChartCategoryAxisOptions;
  secondaryCategoryAxis?: ChartSecondaryCategoryAxis;
  /** Bounds and scale of the X axis of secondary scatter series. */
  secondaryCategoryAxisScale?: ChartAxisScale;
  /** The labels of a secondary category axis that is shown. */
  secondaryCategories?: string[];
  secondaryCategoryDates?: ChartRenderModel["categoryDates"];
  /** The dates of a date axis, serial numbers, and their number format. */
  categoryDates?: { values: (number | null)[]; format: string };
  /** Secondary value axis bounds (combo charts). */
  secondaryValueAxis?: ChartValueAxisOptions;
  /**
   * The number format codes the axes' tick labels use (the source cells'
   * when linked to source); absent: General.
   */
  axisFormats?: {
    value?: string;
    secondary?: string;
    category?: string;
    secondaryCategory?: string;
  };
  secondaryValueAxisTitle?: string;
  dataLabelOptions?: ChartDataLabelOptions;
  /** Histogram and Pareto bins. */
  binning?: ChartHistogramBinning;
  radarStyle?: ChartRadarStyle;
  stockVariant?: ChartStockVariant;
  /** Waterfall: indices of the points shown as totals. */
  waterfallTotals?: number[];
  /** Waterfall: connector lines between bars (default true). */
  waterfallConnectors?: boolean;
  /** Waterfall colours: increase, decrease, total. */
  waterfallColors?: [string, string, string];
  /** Size of the largest bubble in % of the default (default 100). */
  bubbleScale?: number;
  /**
   * Space between the categories' bars in % of a bar (0–500, c:gapWidth);
   * absent: the chart style's, else 150.
   */
  gapWidth?: number;
  /**
   * How far the bars of a category lie over each other in % of a bar
   * (-100–100, c:overlap); absent: 0, stacked bars 100.
   */
  overlap?: number;
  /** The same for the bars on the secondary axis. */
  secondaryGapWidth?: number;
  secondaryOverlap?: number;
  style?: ChartStyleSpec;
  labels?: Partial<ChartRenderLabels>;
  categories: string[];
  series: ChartRenderSeries[];
  /** Points not plotted (hidden rows / columns, filtered categories). */
  hiddenPoints?: boolean[];
  /** The title floats over the plot instead of taking room above it. */
  titleOverlay?: boolean;
  hideCategoryAxis?: boolean;
  hideValueAxis?: boolean;
  hideSecondaryValueAxis?: boolean;
  /** Gridlines of the secondary value axis. */
  secondaryGridlines?: boolean;
  secondaryMinorGridlines?: boolean;
  /** Major gridlines of the category axis. */
  categoryGridlines?: boolean;
  minorGridlines?: boolean;
  minorCategoryGridlines?: boolean;
  /** A data table under the plot (category charts). */
  dataTable?: { legendKeys?: boolean } | null;
  dropLines?: boolean;
  hiLowLines?: boolean;
  upDownBars?: boolean;
  formats?: ChartFormats;
};

/** Colours for chart chrome; series colours come from the model. */
export type ChartTheme = {
  background: string;
  border: string;
  text: string;
  mutedText: string;
  gridline: string;
  axisLine: string;
  /** Doughnut hole, pie slice separators. */
  sliceSeparator: string;
  fontFamily: string;
};

// ---------------------------------------------------------------------------
// Legacy single-series bar renderer types (kept for the image fallback path of
// the xlsx importer).
// ---------------------------------------------------------------------------

export type ChartSeriesPoint = {
  label: string;
  value: number;
  color: string;
};

export type ChartRenderOptions = {
  title?: string;
  categoryAxisTitle?: string;
  valueAxisTitle?: string;
  valueAxis?: ChartValueAxisOptions;
};

/** Office accent palette used for Excel chart defaults / varyColors. */
export const DEFAULT_CHART_COLORS = [
  "#4472C4",
  "#ED7D31",
  "#A5A5A5",
  "#FFC000",
  "#5B9BD5",
  "#70AD47",
];

/**
 * Excel cycles the six accents and then darker / lighter variants of them;
 * this extended list keeps many-series charts distinguishable.
 */
export const EXTENDED_CHART_COLORS = [
  ...DEFAULT_CHART_COLORS,
  "#264478",
  "#9E480E",
  "#636363",
  "#997300",
  "#255E91",
  "#43682B",
  "#698ED0",
  "#F1975A",
  "#B7B7B7",
  "#FFCD33",
  "#7CAFDD",
  "#8CC168",
];

export function chartPaletteColor(index: number) {
  return EXTENDED_CHART_COLORS[
    ((index % EXTENDED_CHART_COLORS.length) + EXTENDED_CHART_COLORS.length) %
      EXTENDED_CHART_COLORS.length
  ];
}
