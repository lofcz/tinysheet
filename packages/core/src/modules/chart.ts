/**
 * Chart objects: `sheet.charts[]` holds live charts whose series reference
 * cell ranges. Everything here mutates the (immer draft) context, so the
 * React layer gets undo/redo and collaboration ops for free: chart state lives
 * under `luckysheetfile`, which is what the history records.
 *
 * Rendering is delegated to the pure SVG renderer in `./chartRender`.
 */
import type { Context } from "../context";
import type { ChartShape } from "./chartShapes";
import { checkProtection } from "./protection";
import { dissolveLoneGroups } from "./shapes";
import type { Cell, CellMatrix, Sheet } from "../types";
import { getSheetIndex, indexToColumnChar } from "../utils";
import { chartLocales } from "../locale/chart";
import { FormulaCache } from "./formula";
import { toErrorString } from "./formulaFunctions";
import {
  evaluateNameTarget,
  findDefinedName,
  looksLikeCellReference,
  sheetIdByName,
} from "./names";
import { locateRangeForChange, ReferenceChange } from "./refAdjust";
import {
  adjustChartPlacements,
  ChartAnchor,
  ChartBox,
  ChartPlacement,
  getChartBox,
  setChartBox,
} from "./chartAnchor";
import {
  getChartStyle,
  getChartTheme,
  paletteColor,
  renderChartSvg,
  ChartBoxOptions,
  ChartDataLabelOptions,
  ChartErrorBars,
  ChartFormats,
  ChartGroupKey,
  ChartGrouping,
  ChartHistogramBinning,
  ChartLegendPosition,
  ChartRadarStyle,
  ChartRenderModel,
  ChartRenderSeries,
  ChartSeriesLine,
  ChartSeriesType,
  ChartStockVariant,
  ChartTheme,
  ChartTrendline,
  ChartType,
  ChartValueAxisOptions,
  ChartAxisNumberFormat,
  ChartAxisScale,
  ChartCategoryAxisOptions,
  ChartSecondaryCategoryAxis,
  ChartTickLabelPosition,
  ChartEffects,
  formatWithCode,
} from "./chartRender";

export * from "./chartAnchor";

/** A rectangular cell range on one sheet (0-based, inclusive). */
export type ChartRangeArea = {
  sheetId: string;
  row: [number, number];
  column: [number, number];
};

/**
 * A chart reference: one rectangle, or a union of several (Excel's
 * non-contiguous references, `(Sheet1!$B$2:$B$3,Sheet1!$B$5)`), whose
 * first area is the range itself and the others follow in `areas`.
 */
export type ChartRange = ChartRangeArea & {
  /** Further areas of a union reference, in order. */
  areas?: ChartRangeArea[];
  /**
   * A defined name in place of the cells (`namedChartRange`), which are found
   * when they are read: the name may refer to other cells later, or to values
   * a formula gives. `sheetId` is the sheet it is looked up on, "" for the
   * workbook; `row` and `column` are empty.
   */
  name?: string;
};

/** The reference to a defined name (see ChartRange.name). */
export function namedChartRange(name: string, sheetId = ""): ChartRange {
  return { sheetId, row: [0, -1], column: [0, -1], name };
}

type NameSource = Pick<Context, "luckysheetfile"> &
  Partial<Pick<Context, "formulaCache" | "currentSheetId">>;

/** Formula caches of workbooks that come without one (exports). */
const nameCaches = new WeakMap<object, FormulaCache>();

function nameContext(ctx: NameSource): Context {
  let { formulaCache } = ctx;
  if (!formulaCache) {
    const files = ctx.luckysheetfile;
    formulaCache = nameCaches.get(files) ?? new FormulaCache();
    nameCaches.set(files, formulaCache);
  }
  return { currentSheetId: "", ...ctx, formulaCache } as Context;
}

const chartNameTarget = (ctx: NameSource, range: ChartRange) =>
  evaluateNameTarget(nameContext(ctx), range.name!, range.sheetId || null);

/**
 * The cells a reference stands for: itself, or those of its name. Null when
 * the name has none: it is gone, or gives values.
 */
export function resolveChartRange(
  ctx: NameSource,
  range: ChartRange | null | undefined
): ChartRange | null {
  if (range?.name == null) return range ?? null;
  const target = chartNameTarget(ctx, range);
  // eslint-disable-next-line no-use-before-define
  return target && "ranges" in target
    ? chartRangeFromAreas(target.ranges)
    : null;
}

/** Every area of a (possibly union) reference, in order; a name has none. */
export function chartRangeAreas(
  range: ChartRange | null | undefined
): ChartRangeArea[] {
  if (!range || range.name != null) return [];
  const first: ChartRangeArea = {
    sheetId: range.sheetId,
    row: range.row,
    column: range.column,
  };
  return range.areas?.length ? [first, ...range.areas] : [first];
}

/** A reference made of `areas` (null when there is none). */
export function chartRangeFromAreas(
  areas: ChartRangeArea[]
): ChartRange | null {
  if (areas.length === 0) return null;
  const [first, ...rest] = areas;
  const out: ChartRange = {
    sheetId: first.sheetId,
    row: [first.row[0], first.row[1]],
    column: [first.column[0], first.column[1]],
  };
  if (rest.length) {
    out.areas = rest.map((a) => ({
      sheetId: a.sheetId,
      row: [a.row[0], a.row[1]] as [number, number],
      column: [a.column[0], a.column[1]] as [number, number],
    }));
  }
  return out;
}

/** Number of cells of a reference (all its areas). */
export function chartRangeSize(range: ChartRange | null | undefined) {
  return chartRangeAreas(range).reduce(
    (n, a) => n + (a.row[1] - a.row[0] + 1) * (a.column[1] - a.column[0] + 1),
    0
  );
}

export type ChartSeriesErrorBars = ChartErrorBars & {
  /** Custom error amounts. */
  plus?: ChartRange | null;
  minus?: ChartRange | null;
};

export type ChartSeries = ChartSeriesLine & {
  /** Literal series name; wins over `nameRef`. */
  name?: string;
  /** Cell holding the series name. */
  nameRef?: ChartRange | null;
  /** Y values. `null` means the reference was deleted (#REF!). */
  values: ChartRange | null;
  /** Category labels (X values for scatter charts). */
  categories?: ChartRange | null;
  /** Explicit series colour; defaults to the Office palette by index. */
  color?: string;
  /** Outline of bars / slices / areas (Format › Shape Outline); null: none. */
  outline?: string | null;
  /** Format › Shape Effects › Shadow (old form; see `effects`). */
  shadow?: boolean;
  /** Format › Shape Effects: shadow, glow, soft edges, bevel, 3-D. */
  effects?: ChartEffects;
  /**
   * Hidden by the Chart Filters (or an unchecked Legend Entry in Select
   * Data): kept with its references, not plotted.
   */
  filtered?: boolean;
  /** Explicit per-point colours (pie slices, varied columns). */
  pointColors?: string[];
  /**
   * Per-point outlines (a formatted data point's Shape Outline), by point
   * index; null: no outline (`<a:ln><a:noFill/>`).
   */
  pointOutlines?: Record<number, string | null>;
  /** Combo charts: column, bar (horizontal), line or area; default column. */
  type?: ChartSeriesType;
  /** Plot on the secondary value axis (combo, column, line, area). */
  secondary?: boolean;
  /**
   * Combo charts: a scatter series (of type line). Its X values, which are
   * its `categories`, are places over the categories of the chart, 1 the first.
   */
  scatter?: boolean;
  /** Line and scatter charts: Format Data Series › Smoothed line. */
  smooth?: boolean;
  /** Its legend entry was deleted (c:legendEntry). */
  legendHidden?: boolean;
  /** Bubble charts: bubble sizes. */
  sizes?: ChartRange | null;
  /** Box-and-whisker charts: quartiles, means and points. */
  box?: ChartBoxOptions;
  trendlines?: ChartTrendline[];
  errorBars?: ChartSeriesErrorBars;
  /** Horizontal error bars of scatter and bubble series. */
  xErrorBars?: ChartSeriesErrorBars;
  /**
   * Values cached from an imported file, used when a reference cannot be
   * resolved (external workbooks, unsupported reference syntax).
   */
  cache?: {
    name?: string;
    values?: (number | null)[];
    categories?: string[];
    sizes?: (number | null)[];
  };
};

export type ChartTitleKey =
  | "title"
  | "categoryAxisTitle"
  | "valueAxisTitle"
  | "secondaryCategoryAxisTitle"
  | "secondaryValueAxisTitle";

export type Chart = {
  id: string;
  type: ChartType;
  grouping?: ChartGrouping;
  /**
   * Chart groups (the series of one type on one axis) that are grouped
   * otherwise than `grouping` says: lines that are not stacked over stacked
   * columns.
   */
  groupings?: Partial<Record<ChartGroupKey, ChartGrouping>>;
  /** Secondary value axis (series with `secondary`). */
  secondaryValueAxis?: ChartValueAxisOptions;
  secondaryValueAxisTitle?: string;
  /** What data labels show, where, and their number format. */
  dataLabelOptions?: ChartDataLabelOptions;
  /** Histogram / Pareto bins. */
  binning?: ChartHistogramBinning;
  radarStyle?: ChartRadarStyle;
  stockVariant?: ChartStockVariant;
  /** Waterfall: points shown as totals ("Set as total"). */
  waterfallTotals?: number[];
  /** Waterfall connector lines (default true). */
  waterfallConnectors?: boolean;
  /** Bubble size scale in % (default 100). */
  bubbleScale?: number;
  /**
   * Format Data Series › Gap Width, 0–500 % of a bar (absent: the chart
   * style's, else 150), and Series Overlap, -100–100 % (absent: 0, stacked
   * bars 100). Excel keeps them per axis.
   */
  gapWidth?: number;
  overlap?: number;
  secondaryGapWidth?: number;
  secondaryOverlap?: number;
  /** Chart style from the style gallery (1–8, default 1). */
  style?: number;
  /** Colour palette id (`colorful1`, `monochrome2`, ...). */
  palette?: string;
  /** Move and size with cells (default), move only, or neither. */
  placement?: ChartPlacement;
  /** Cell anchor of the chart's corners (see chartAnchor.ts). */
  anchor?: ChartAnchor;
  /** Range the chart was created from (used by "Switch row/column"). */
  source?: ChartRange | null;
  /** Series were read from rows of `source` instead of columns. */
  seriesInRows?: boolean;
  series: ChartSeries[];
  title?: string;
  categoryAxisTitle?: string;
  valueAxisTitle?: string;
  legend?: ChartLegendPosition;
  /** Points whose entries were deleted from a legend of points (pies). */
  hiddenLegendPoints?: number[];
  dataLabels?: boolean;
  gridlines?: boolean;
  markers?: boolean;
  scatterLines?: boolean;
  varyColors?: boolean;
  valueAxis?: ChartValueAxisOptions;
  /** Scatter and bubble charts: bounds and scale of the X axis. */
  categoryAxisScale?: ChartAxisScale;
  /** Order, crossing and position of the category (horizontal / X) axis. */
  categoryAxisOptions?: ChartCategoryAxisOptions;
  secondaryCategoryAxis?: ChartSecondaryCategoryAxis;
  /** The scale of that axis when its series are scatter series. */
  secondaryCategoryAxisScale?: ChartAxisScale;
  /**
   * Format Axis › Number of the category (horizontal / X) axis; linked to
   * the category cells' formats by default.
   */
  categoryAxisFormat?: ChartAxisNumberFormat;
  /**
   * Titles that show a cell (=Sheet1!$A$1). `text` is the title that came
   * with the link: a title that is changed since is not linked.
   */
  titleLinks?: Partial<
    Record<ChartTitleKey, { ref: ChartRange; text: string }>
  >;
  /** Chart Title › Centered Overlay: the title does not shrink the plot. */
  titleOverlay?: boolean;
  /** Add Chart Element › Axes: `false` hides an axis (c:delete). */
  axes?: { category?: boolean; value?: boolean; secondaryValue?: boolean };
  /** Major and minor gridlines of the secondary value axis. */
  secondaryGridlines?: boolean;
  secondaryMinorGridlines?: boolean;
  /** Major gridlines of the category axis (vertical in a column chart). */
  categoryGridlines?: boolean;
  /** Minor gridlines of the value / category axis. */
  minorGridlines?: boolean;
  minorCategoryGridlines?: boolean;
  /** Data table under the plot area (c:dTable). */
  dataTable?: { legendKeys?: boolean } | null;
  /** Line and area charts: drop lines; line charts: high-low lines. */
  dropLines?: boolean;
  hiLowLines?: boolean;
  /** Line charts with two or more series: up / down bars. */
  upDownBars?: boolean;
  /**
   * Hidden and Empty Cell Settings: empty cells as gaps (default), zero or
   * connected with a line (c:dispBlanksAs).
   */
  displayBlanksAs?: "gap" | "zero" | "span";
  /** Plot only visible cells (default true; c:plotVisOnly). */
  plotVisibleOnly?: boolean;
  /** Show #N/A as an empty cell (default false; c16r3:dispNaAsBlank). */
  displayNaAsBlank?: boolean;
  /** Chart Filters: indices of the categories that are not plotted. */
  hiddenCategories?: number[];
  /** Format tab: fill / outline / text of the chart's elements. */
  formats?: ChartFormats;
  /** Format › Insert Shapes: shapes drawn in the chart (chartShapes.ts). */
  shapes?: ChartShape[];
  /** Arrange › Group: the group (charts and shapes) it belongs to. */
  group?: string;
  /** The group it was ungrouped from (Arrange › Group › Regroup). */
  ungroupedFrom?: string;
  /** Position and size in sheet pixels at 100% zoom. */
  left: number;
  top: number;
  width: number;
  height: number;
};

/** Excel's default chart size (5 in x 3 in). */
export const DEFAULT_CHART_WIDTH = 480;
export const DEFAULT_CHART_HEIGHT = 288;
export const MIN_CHART_WIDTH = 80;
export const MIN_CHART_HEIGHT = 60;

export const CHART_TYPES: ChartType[] = [
  "column",
  "bar",
  "line",
  "area",
  "pie",
  "doughnut",
  "scatter",
  "combo",
  "radar",
  "bubble",
  "waterfall",
  "histogram",
  "pareto",
  "boxWhisker",
  "funnel",
  "stock",
];

/**
 * The types that came with Office 2016 (files have them as chartEx parts):
 * their axes have neither an order nor a crossing, their legends no entries to
 * delete.
 */
export function isOffice2016Chart(type: ChartType) {
  return ["waterfall", "histogram", "pareto", "boxWhisker", "funnel"].includes(
    type
  );
}

/** Types whose series can be clustered / stacked. */
export function chartHasGrouping(type: ChartType) {
  return (
    type === "column" ||
    type === "bar" ||
    type === "line" ||
    type === "area" ||
    type === "combo"
  );
}

/** Types drawn with a category or value axis (not pie-like). */
export function chartHasAxes(type: ChartType) {
  return type !== "pie" && type !== "doughnut" && type !== "funnel";
}

/** Types whose series may carry trendlines and error bars. */
export function chartSupportsTrendlines(type: ChartType) {
  return (
    type === "column" ||
    type === "bar" ||
    type === "line" ||
    type === "area" ||
    type === "combo" ||
    type === "scatter" ||
    type === "bubble"
  );
}

/** Types where series can be moved to a secondary axis. */
export function chartSupportsSecondaryAxis(type: ChartType) {
  return (
    type === "combo" ||
    type === "column" ||
    type === "bar" ||
    type === "line" ||
    type === "area"
  );
}

/** Types that read X values from the first column (scatter, bubble). */
function isXYType(type: ChartType | undefined) {
  return type === "scatter" || type === "bubble";
}

/**
 * Where an axis' tick labels stand while `labelPosition` is absent: beside
 * the axis line when the place it crosses is set; else those of a category
 * axis (and of XY axes) keep to the low end, clear of negative values.
 */
export function defaultTickLabelPosition(
  chart: Pick<Chart, "type" | "valueAxis" | "categoryAxisOptions">,
  axis: "category" | "value"
): ChartTickLabelPosition {
  const across =
    axis === "category" ? chart.valueAxis : chart.categoryAxisOptions;
  if (across?.crosses || across?.crossesAt != null) return "nextTo";
  if (chart.type === "radar") return "nextTo";
  return axis === "value" && !isXYType(chart.type) ? "nextTo" : "low";
}

let chartIdSeed = 0;
export function generateChartId() {
  chartIdSeed += 1;
  return `chart_${Date.now().toString(36)}_${chartIdSeed}_${Math.random()
    .toString(36)
    .slice(2, 7)}`;
}

// ---------------------------------------------------------------------------
// Range text <-> ChartRange
// ---------------------------------------------------------------------------

function quoteSheetName(name: string) {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) &&
    !/^[A-Za-z]{1,3}\d+$/.test(name)
    ? name
    : `'${name.replace(/'/g, "''")}'`;
}

function colIndex(letters: string) {
  let out = 0;
  const up = letters.toUpperCase();
  for (let i = 0; i < up.length; i += 1) {
    out = out * 26 + (up.charCodeAt(i) - 64);
  }
  return out - 1;
}

/** Excel's sheet size: a reference past it is none. */
const MAX_ROWS = 1048576;
const MAX_COLUMNS = 16384;

function inSheet(row: number, column: number) {
  return row >= 0 && row < MAX_ROWS && column < MAX_COLUMNS;
}

function sheetDims(sheet: Sheet | undefined) {
  const rows = sheet?.data?.length ?? sheet?.row ?? 1000;
  const cols = sheet?.data?.[0]?.length ?? sheet?.column ?? 100;
  return { rows, cols };
}

/**
 * Split `a,b,(c,d)` at top-level commas (not inside quotes, parentheses,
 * braces or strings).
 */
export function splitChartArgs(text: string): string[] {
  const out: string[] = [];
  let depth = 0;
  let quote: string | null = null;
  let start = 0;
  for (let i = 0; i < text.length; i += 1) {
    const ch = text[i];
    if (quote) {
      if (ch === quote) {
        if (text[i + 1] === quote) i += 1;
        else quote = null;
      }
    } else if (ch === "'" || ch === '"') quote = ch;
    else if (ch === "(" || ch === "{") depth += 1;
    else if (ch === ")" || ch === "}") depth -= 1;
    else if (ch === "," && depth === 0) {
      out.push(text.slice(start, i));
      start = i + 1;
    }
  }
  out.push(text.slice(start));
  return out.map((p) => p.trim());
}

/** `(x)` without its enclosing parentheses (only when they pair up). */
export function stripChartParens(text: string) {
  // where each parenthesis outside quotes is closed
  const closedAt = new Map<number, number>();
  const open: number[] = [];
  let quote: string | null = null;
  for (let i = 0; i < text.length; i += 1) {
    const ch = text[i];
    if (quote) {
      if (ch === quote) quote = null;
    } else if (ch === "'" || ch === '"') quote = ch;
    else if (ch === "(") open.push(i);
    else if (ch === ")" && open.length) closedAt.set(open.pop()!, i);
  }
  const blank = (i: number) => /\s/.test(text[i]);
  let from = 0;
  let to = text.length;
  for (;;) {
    while (from < to && blank(from)) from += 1;
    while (to > from && blank(to - 1)) to -= 1;
    if (from >= to || closedAt.get(from) !== to - 1) break;
    from += 1;
    to -= 1;
  }
  return text.slice(from, to);
}

const CHART_NAME = /^[A-Za-z_\\\u00C0-\uFFFF][\w.\\?\u00C0-\uFFFF]*$/;

/** The reference to a defined name, null when the text is none. */
function parseChartName(
  ctx: NameSource,
  text: string,
  anyName: boolean
): ChartRange | null {
  const bang = text.lastIndexOf("!");
  const name = text.slice(bang + 1);
  if (!CHART_NAME.test(name) || looksLikeCellReference(name)) return null;
  const qualifier = text
    .slice(0, Math.max(bang, 0))
    .replace(/^'(.*)'$/, "$1")
    .replace(/''/g, "'");
  if (qualifier === "[0]") return namedChartRange(name);
  const context = nameContext(ctx);
  const sheetId = bang < 0 ? null : sheetIdByName(context, qualifier);
  if (bang >= 0 && sheetId == null) return null;
  const entry = findDefinedName(context, name, sheetId);
  if (!entry && !anyName) return null;
  return namedChartRange(name, (entry ? entry.scope : sheetId) ?? "");
}

/**
 * Parse `Sheet1!$A$1:$B$4`, `'My sheet'!A1`, `A1:B4`, `A:B` or `1:3` into a
 * range, and unions of them (`(Sheet1!$B$2:$B$3,Sheet1!$B$5)`, Excel's
 * non-contiguous references), or a defined name: `Sales`, `Sheet1!Sales`, or
 * as files have the names of the workbook, `[0]!Sales`. Returns null for
 * anything else (external references, names there are not).
 */
export function parseChartRange(
  ctx: Pick<Context, "luckysheetfile">,
  text: string,
  defaultSheetId: string,
  /** `anyName`: also names the workbook does not have (yet, in a file) */
  options: { anyName?: boolean } = {}
): ChartRange | null {
  if (text == null) return null;
  let t = String(text).trim();
  if (t.startsWith("=")) t = t.slice(1).trim();
  t = stripChartParens(t);
  if (!t) return null;
  const named = parseChartName(ctx, t, !!options.anyName);
  if (named) return named;
  const parts = splitChartArgs(t);
  if (parts.length > 1) {
    const areas: ChartRangeArea[] = [];
    for (let i = 0; i < parts.length; i += 1) {
      const area = parseChartRangeArea(
        ctx,
        stripChartParens(parts[i]),
        defaultSheetId
      );
      if (!area) return null;
      areas.push(area);
    }
    return chartRangeFromAreas(areas);
  }
  return parseChartRangeArea(ctx, t, defaultSheetId);
}

function parseChartRangeArea(
  ctx: Pick<Context, "luckysheetfile">,
  text: string,
  defaultSheetId: string
): ChartRange | null {
  let t = text;
  if (!t) return null;
  let sheetId = defaultSheetId;
  const bang = t.lastIndexOf("!");
  if (bang >= 0) {
    let name = t.slice(0, bang).trim();
    if (name.startsWith("'") && name.endsWith("'")) {
      name = name.slice(1, -1).replace(/''/g, "'");
    }
    // Excel tells sheet names apart regardless of case
    const lower = name.toLowerCase();
    const sheet = ctx.luckysheetfile.find(
      (s) => s.name?.toLowerCase() === lower
    );
    if (!sheet?.id) return null;
    sheetId = sheet.id;
    t = t.slice(bang + 1).trim();
  }
  const sheet = ctx.luckysheetfile.find((s) => s.id === sheetId);
  const { rows, cols } = sheetDims(sheet);
  const cell = /^\$?([A-Za-z]{1,3})\$?(\d+)$/;
  const colOnly = /^\$?([A-Za-z]{1,3})$/;
  const rowOnly = /^\$?(\d+)$/;
  const parts = t.split(":");
  if (parts.length > 2) return null;
  const [a, b = parts[0]] = parts;
  let m1 = a.match(cell);
  let m2 = b.match(cell);
  if (m1 && m2) {
    const r1 = parseInt(m1[2], 10) - 1;
    const r2 = parseInt(m2[2], 10) - 1;
    const c1 = colIndex(m1[1]);
    const c2 = colIndex(m2[1]);
    if (!inSheet(r1, c1) || !inSheet(r2, c2)) return null;
    return {
      sheetId,
      row: [Math.min(r1, r2), Math.max(r1, r2)],
      column: [Math.min(c1, c2), Math.max(c1, c2)],
    };
  }
  if (parts.length === 2) {
    m1 = a.match(colOnly);
    m2 = b.match(colOnly);
    if (m1 && m2) {
      const c1 = colIndex(m1[1]);
      const c2 = colIndex(m2[1]);
      if (!inSheet(0, c1) || !inSheet(0, c2)) return null;
      return {
        sheetId,
        row: [0, Math.max(0, rows - 1)],
        column: [Math.min(c1, c2), Math.max(c1, c2)],
      };
    }
    m1 = a.match(rowOnly);
    m2 = b.match(rowOnly);
    if (m1 && m2) {
      const r1 = parseInt(m1[1], 10) - 1;
      const r2 = parseInt(m2[1], 10) - 1;
      if (!inSheet(r1, 0) || !inSheet(r2, 0)) return null;
      return {
        sheetId,
        row: [Math.min(r1, r2), Math.max(r1, r2)],
        column: [0, Math.max(0, cols - 1)],
      };
    }
  }
  return null;
}

/**
 * `Sheet1!$A$1:$B$4` (absolute, sheet-qualified, as Excel writes it); a
 * union as `(Sheet1!$B$2:$B$3,Sheet1!$B$5)`.
 */
export function chartRangeToText(
  ctx: Pick<Context, "luckysheetfile">,
  range: ChartRange | null | undefined,
  options: { absolute?: boolean; sheet?: boolean } = {}
): string {
  if (!range) return "#REF!";
  if (range.name != null) {
    const home = ctx.luckysheetfile.find((s) => s.id === range.sheetId);
    if (range.sheetId && !home) return "#REF!";
    return home ? `${quoteSheetName(home.name)}!${range.name}` : range.name;
  }
  if (range.areas?.length) {
    return `(${chartRangeAreas(range)
      .map((a) => chartRangeToText(ctx, a, options))
      .join(",")})`;
  }
  const abs = options.absolute !== false ? "$" : "";
  const sheet = ctx.luckysheetfile.find((s) => s.id === range.sheetId);
  const a = `${abs}${indexToColumnChar(range.column[0])}${abs}${
    range.row[0] + 1
  }`;
  const b = `${abs}${indexToColumnChar(range.column[1])}${abs}${
    range.row[1] + 1
  }`;
  const ref = a === b ? a : `${a}:${b}`;
  if (options.sheet === false || !sheet) return ref;
  return `${quoteSheetName(sheet.name)}!${ref}`;
}

// ---------------------------------------------------------------------------
// Cell reading
// ---------------------------------------------------------------------------

export type ChartCell = {
  display: string;
  numeric: number | null;
  /** Non-empty and not a number (text, boolean, error). */
  text: boolean;
  /** Date-formatted number (treated as a label for header detection). */
  date: boolean;
  /** Number format code of a numeric cell (absent: General). */
  format?: string;
};

const EMPTY_CELL: ChartCell = {
  display: "",
  numeric: null,
  text: false,
  date: false,
};

const MAX_NAME_VALUES = 100000;

/** A value of a formula as the cell of a series. */
function valueCell(value: unknown): ChartCell {
  if (value == null || value === "") return EMPTY_CELL;
  if (typeof value === "number" && Number.isFinite(value))
    return { display: String(value), numeric: value, text: false, date: false };
  const display =
    toErrorString(value) ??
    (typeof value === "boolean" ? String(value).toUpperCase() : String(value));
  return { display, numeric: null, text: true, date: false };
}

function isDateFormat(cell: Cell) {
  if (cell.ct?.t === "d") return true;
  const fa = cell.ct?.fa;
  if (typeof fa !== "string" || fa === "General" || fa === "@") return false;
  const cleaned = fa.replace(/"[^"]*"|\[[^\]]*\]|\\./g, "");
  return /[dy]/i.test(cleaned) || /h+:m/i.test(cleaned);
}

export function readChartCell(cell: Cell | null | undefined): ChartCell {
  if (cell == null) return EMPTY_CELL;
  let { v } = cell;
  if (v == null && cell.ct?.t === "inlineStr" && Array.isArray(cell.ct.s)) {
    v = cell.ct.s.map((s: any) => s?.v ?? "").join("");
  }
  if (v == null || v === "") return EMPTY_CELL;
  const display = cell.m != null && cell.m !== "" ? String(cell.m) : String(v);
  const fa = cell.ct?.fa;
  const format =
    fa && typeof fa === "string" && fa !== "General" ? { format: fa } : {};
  if (typeof v === "number") {
    return {
      display,
      numeric: Number.isFinite(v) ? v : null,
      text: false,
      date: isDateFormat(cell),
      ...format,
    };
  }
  if (typeof v === "boolean") {
    return { display, numeric: null, text: true, date: false };
  }
  if (cell.ct?.t === "n" || cell.ct?.t === "d") {
    const parsed = Number(v);
    if (String(v).trim() !== "" && Number.isFinite(parsed)) {
      return {
        display,
        numeric: parsed,
        text: false,
        date: isDateFormat(cell),
        ...format,
      };
    }
  }
  return { display, numeric: null, text: true, date: false };
}

function sheetById(ctx: Pick<Context, "luckysheetfile">, id: string) {
  return ctx.luckysheetfile.find((s) => s.id === id);
}

/** Cells of a range in row-major order (a union: area after area). */
export function readChartRange(
  ctx: Pick<Context, "luckysheetfile">,
  range: ChartRange | null | undefined
): ChartCell[] {
  if (!range) return [];
  if (range.name != null) {
    const target = chartNameTarget(ctx, range);
    if (!target) return [];
    return "ranges" in target
      ? target.ranges.flatMap((area) => readChartRange(ctx, area))
      : target.values.flat().slice(0, MAX_NAME_VALUES).map(valueCell);
  }
  if (range.areas?.length) {
    return chartRangeAreas(range).flatMap((a) => readChartRange(ctx, a));
  }
  const data = sheetById(ctx, range.sheetId)?.data;
  const out: ChartCell[] = [];
  const r2 = Math.min(range.row[1], (data?.length ?? 0) - 1);
  // a series is a row or a column: a block larger than one is cut
  for (let r = range.row[0]; r <= r2 && out.length < MAX_ROWS; r += 1) {
    const row = data?.[r];
    for (let c = range.column[0]; c <= range.column[1]; c += 1) {
      out.push(readChartCell(row?.[c]));
    }
  }
  // Rows past the end of the data still count as (blank) points.
  const expected =
    (range.row[1] - range.row[0] + 1) * (range.column[1] - range.column[0] + 1);
  while (out.length < expected && out.length < 100000) out.push(EMPTY_CELL);
  return out;
}

// ---------------------------------------------------------------------------
// Series detection (Excel's "insert chart from selection" rules)
// ---------------------------------------------------------------------------

/**
 * Expand a single cell to its current region (the contiguous block of
 * non-empty cells around it), like Excel does when inserting a chart from one
 * selected cell.
 */
export function getChartSourceRegion(
  data: CellMatrix | undefined,
  row: number,
  column: number
): { row: [number, number]; column: [number, number] } {
  const filled = (r: number, c: number) =>
    readChartCell(data?.[r]?.[c]) !== EMPTY_CELL;
  const b = { r1: row, r2: row, c1: column, c2: column };
  const rows = data?.length ?? 0;
  const cols = data?.[0]?.length ?? 0;
  const rowHas = (r: number) => {
    const last = Math.min(cols - 1, b.c2 + 1);
    for (let c = Math.max(0, b.c1 - 1); c <= last; c += 1)
      if (filled(r, c)) return true;
    return false;
  };
  const colHas = (c: number) => {
    const last = Math.min(rows - 1, b.r2 + 1);
    for (let r = Math.max(0, b.r1 - 1); r <= last; r += 1)
      if (filled(r, c)) return true;
    return false;
  };
  let grown = true;
  let guard = 0;
  while (grown && guard < 10000) {
    grown = false;
    guard += 1;
    if (b.r1 > 0 && rowHas(b.r1 - 1)) {
      b.r1 -= 1;
      grown = true;
    }
    if (b.r2 < rows - 1 && rowHas(b.r2 + 1)) {
      b.r2 += 1;
      grown = true;
    }
    if (b.c1 > 0 && colHas(b.c1 - 1)) {
      b.c1 -= 1;
      grown = true;
    }
    if (b.c2 < cols - 1 && colHas(b.c2 + 1)) {
      b.c2 += 1;
      grown = true;
    }
  }
  return { row: [b.r1, b.r2], column: [b.c1, b.c2] };
}

export type DetectedSeries = {
  series: ChartSeries[];
  seriesInRows: boolean;
  headerRow: boolean;
  headerColumn: boolean;
};

/**
 * Split a block into series the way Excel does:
 * - a first row of labels (text/blank over numbers) holds series names;
 * - a first column of labels (text or dates) holds categories;
 * - an empty top-left cell marks both a header row and a header column;
 * - series run along the longer side (columns when rows >= columns) unless
 *   `seriesInRows` forces an orientation;
 * - scatter charts use the first numeric column (or row) as X values.
 */
export function detectChartSeries(
  ctx: Pick<Context, "luckysheetfile">,
  source: ChartRange,
  options: { type?: ChartType; seriesInRows?: boolean } = {}
): DetectedSeries {
  const data = sheetById(ctx, source.sheetId)?.data;
  const [r1, r2] = source.row;
  const [c1, c2] = source.column;
  const at = (r: number, c: number) => readChartCell(data?.[r]?.[c]);
  const nrows = r2 - r1 + 1;
  const ncols = c2 - c1 + 1;
  const isLabel = (cell: ChartCell) => cell.text || cell.date;
  const topLeftEmpty = at(r1, c1) === EMPTY_CELL;

  let headerColumn = false;
  if (ncols > 1 && nrows === 1) {
    headerColumn = at(r1, c1).text;
  } else if (ncols > 1) {
    let any = false;
    let ok = true;
    for (let r = r1 + 1; r <= r2 && ok; r += 1) {
      const cell = at(r, c1);
      if (cell === EMPTY_CELL) continue;
      if (!isLabel(cell)) ok = false;
      else any = true;
    }
    headerColumn = ok && any;
  }
  let headerRow = false;
  if (nrows > 1) {
    let any = false;
    let ok = true;
    for (let c = c1 + (headerColumn ? 1 : 0); c <= c2 && ok; c += 1) {
      const cell = at(r1, c);
      if (cell === EMPTY_CELL) continue;
      if (!cell.text) ok = false;
      else any = true;
    }
    headerRow = ok && any;
  }
  if (topLeftEmpty && nrows > 1 && ncols > 1) {
    headerRow = true;
    headerColumn = true;
  }

  const dr1 = r1 + (headerRow ? 1 : 0);
  const dc1 = c1 + (headerColumn ? 1 : 0);
  const dataRows = Math.max(0, r2 - dr1 + 1);
  const dataCols = Math.max(0, c2 - dc1 + 1);
  const seriesInRows =
    options.seriesInRows ??
    (options.type !== "bubble" && dataRows < dataCols && dataRows > 0);

  const { sheetId } = source;
  const series: ChartSeries[] = [];
  const scatter = isXYType(options.type);
  // bubble charts take (Y, size) column pairs after the X column
  const step = options.type === "bubble" ? 2 : 1;

  if (!seriesInRows) {
    let categories: ChartRange | null = headerColumn
      ? { sheetId, row: [dr1, r2], column: [c1, c1] }
      : null;
    let first = dc1;
    if (scatter && !headerColumn && dataCols > 1) {
      categories = { sheetId, row: [dr1, r2], column: [dc1, dc1] };
      first = dc1 + 1;
    }
    for (let c = first; c <= c2; c += step) {
      const sizes: ChartRange | null =
        step === 2 && c + 1 <= c2
          ? { sheetId, row: [dr1, r2], column: [c + 1, c + 1] }
          : null;
      series.push({
        values: { sheetId, row: [dr1, r2], column: [c, c] },
        ...(headerRow
          ? { nameRef: { sheetId, row: [r1, r1], column: [c, c] } }
          : { name: `Series${series.length + 1}` }),
        ...(categories ? { categories } : {}),
        ...(sizes ? { sizes } : {}),
      });
    }
  } else {
    let categories: ChartRange | null = headerRow
      ? { sheetId, row: [r1, r1], column: [dc1, c2] }
      : null;
    let first = dr1;
    if (scatter && !headerRow && dataRows > 1) {
      categories = { sheetId, row: [dr1, dr1], column: [dc1, c2] };
      first = dr1 + 1;
    }
    for (let r = first; r <= r2; r += step) {
      const sizes: ChartRange | null =
        step === 2 && r + 1 <= r2
          ? { sheetId, row: [r + 1, r + 1], column: [dc1, c2] }
          : null;
      series.push({
        values: { sheetId, row: [r, r], column: [dc1, c2] },
        ...(headerColumn
          ? { nameRef: { sheetId, row: [r, r], column: [c1, c1] } }
          : { name: `Series${series.length + 1}` }),
        ...(categories ? { categories } : {}),
        ...(sizes ? { sizes } : {}),
      });
    }
  }
  return { series, seriesInRows, headerRow, headerColumn };
}

// ---------------------------------------------------------------------------
// Chart lookup and mutation (all operate on the immer draft)
// ---------------------------------------------------------------------------

export function getSheetCharts(ctx: Context, sheetId?: string): Chart[] {
  const i = getSheetIndex(ctx, sheetId ?? ctx.currentSheetId);
  if (i == null) return [];
  return ctx.luckysheetfile[i].charts ?? [];
}

export function findChart(
  ctx: Pick<Context, "luckysheetfile">,
  id: string | undefined
): { sheet: Sheet; index: number; chart: Chart } | null {
  if (!id) return null;
  for (let s = 0; s < ctx.luckysheetfile.length; s += 1) {
    const sheet = ctx.luckysheetfile[s];
    const { charts } = sheet;
    if (!charts) continue;
    for (let i = 0; i < charts.length; i += 1) {
      if (charts[i].id === id) return { sheet, index: i, chart: charts[i] };
    }
  }
  return null;
}

function rowTop(ctx: Context, r: number) {
  const zoom = ctx.zoomRatio || 1;
  if (r <= 0) return 0;
  const v = ctx.visibledatarow?.[r - 1];
  if (v != null) return v / zoom;
  return r * ((ctx.defaultrowlen || 19) + 1);
}

function colLeft(ctx: Context, c: number) {
  const zoom = ctx.zoomRatio || 1;
  if (c <= 0) return 0;
  const v = ctx.visibledatacolumn?.[c - 1];
  if (v != null) return v / zoom;
  return c * ((ctx.defaultcollen || 73) + 1);
}

/** Top-left corner of a cell in sheet pixels at 100% zoom. */
export function getChartCellPosition(
  ctx: Context,
  row: number,
  column: number
) {
  return { left: colLeft(ctx, column), top: rowTop(ctx, row) };
}

/**
 * Type-specific defaults: combo series types, radar style, stock variant,
 * waterfall labels... `fresh` also sets the defaults Excel uses for a new
 * chart of that type (legend, data labels).
 */
export function applyChartTypeDefaults(
  chart: Chart,
  fresh = false,
  comboSecondary = false
) {
  const { type } = chart;
  if (chartHasGrouping(type)) chart.grouping = chart.grouping ?? "clustered";
  else delete chart.grouping;
  if (type === "combo") {
    chart.series.forEach((s, i) => {
      if (s.type == null) s.type = i === 0 ? "column" : "line";
    });
    if (comboSecondary && chart.series.length > 1) {
      chart.series[chart.series.length - 1].secondary = true;
    }
    if (chart.markers == null) chart.markers = true;
  }
  if (type === "radar" && !chart.radarStyle) chart.radarStyle = "marker";
  if (type === "stock" && !chart.stockVariant)
    chart.stockVariant = chart.series.length >= 4 ? "ohlc" : "hlc";
  if (!fresh) return;
  if (type === "waterfall") {
    chart.dataLabels = true;
    chart.legend = "top";
  }
  if (type === "histogram") chart.legend = "none";
  if (type === "pareto") chart.legend = "top";
  if (type === "boxWhisker")
    chart.legend = chart.series.length > 1 ? "top" : "none";
  if (type === "funnel") {
    chart.dataLabels = true;
    chart.legend = "none";
  }
  if (type === "stock") chart.legend = "bottom";
}

export type InsertChartOptions = {
  type?: ChartType;
  grouping?: ChartGrouping;
  /** Source range; defaults to the current selection (or its region). */
  range?: ChartRange;
  seriesInRows?: boolean;
  left?: number;
  top?: number;
  width?: number;
  height?: number;
  title?: string;
  markers?: boolean;
  select?: boolean;
  /** Combo charts: put the last series on the secondary axis. */
  comboSecondary?: boolean;
};

/** The range to chart for the current selection. */
export function getChartSourceFromSelection(ctx: Context): ChartRange | null {
  const last =
    ctx.luckysheet_select_save?.[ctx.luckysheet_select_save.length - 1];
  if (!last) return null;
  const sheetId = ctx.currentSheetId;
  const i = getSheetIndex(ctx, sheetId);
  if (i == null) return null;
  const { data } = ctx.luckysheetfile[i];
  let row: [number, number] = [last.row[0], last.row[1]];
  let column: [number, number] = [last.column[0], last.column[1]];
  if (row[0] === row[1] && column[0] === column[1]) {
    const region = getChartSourceRegion(data, row[0], column[0]);
    row = region.row;
    column = region.column;
  }
  // Trim whole-row / whole-column selections to the used part of the data.
  const maxRow = (data?.length ?? 1) - 1;
  const maxCol = (data?.[0]?.length ?? 1) - 1;
  row = [Math.min(row[0], maxRow), Math.min(row[1], maxRow)];
  column = [Math.min(column[0], maxCol), Math.min(column[1], maxCol)];
  if (data && (row[1] - row[0] > 200 || column[1] - column[0] > 50)) {
    let lr = row[0];
    let lc = column[0];
    for (let r = row[0]; r <= row[1]; r += 1) {
      for (let c = column[0]; c <= column[1]; c += 1) {
        if (readChartCell(data[r]?.[c]) !== EMPTY_CELL) {
          if (r > lr) lr = r;
          if (c > lc) lc = c;
        }
      }
    }
    row = [row[0], lr];
    column = [column[0], lc];
  }
  return { sheetId, row, column };
}

/** Insert a chart built from the selection; returns it (or null). */
export function insertChart(
  ctx: Context,
  options: InsertChartOptions = {}
): Chart | null {
  if (!checkProtection(ctx, "editObjects")) return null;
  if (ctx.allowEdit === false) return null;
  const sheetIndex = getSheetIndex(ctx, ctx.currentSheetId);
  if (sheetIndex == null) return null;
  const source = options.range ?? getChartSourceFromSelection(ctx);
  const type = options.type ?? "column";
  const detected = source
    ? detectChartSeries(ctx, source, {
        type,
        seriesInRows: options.seriesInRows,
      })
    : { series: [], seriesInRows: false };
  const width = options.width ?? DEFAULT_CHART_WIDTH;
  const height = options.height ?? DEFAULT_CHART_HEIGHT;
  let { left, top } = options;
  if (left == null || top == null) {
    if (source && source.sheetId === ctx.currentSheetId) {
      left = colLeft(ctx, source.column[1] + 1) + 16;
      top = rowTop(ctx, source.row[0]);
    } else {
      const zoom = ctx.zoomRatio || 1;
      left = (ctx.scrollLeft || 0) / zoom + 40;
      top = (ctx.scrollTop || 0) / zoom + 40;
    }
  }
  const chart: Chart = {
    id: generateChartId(),
    type,
    ...(chartHasGrouping(type)
      ? { grouping: options.grouping ?? "clustered" }
      : {}),
    source: source ?? null,
    seriesInRows: detected.seriesInRows,
    series: detected.series,
    legend: "right",
    gridlines: chartHasAxes(type),
    ...(type === "line" || isXYType(type) || type === "combo"
      ? { markers: options.markers ?? true }
      : {}),
    ...(options.title ? { title: options.title } : {}),
    left: Math.max(0, left),
    top: Math.max(0, top),
    width,
    height,
  };
  applyChartTypeDefaults(chart, true, options.comboSecondary);
  const sheet = ctx.luckysheetfile[sheetIndex];
  setChartBox(ctx, sheet.id!, chart, {
    left: chart.left,
    top: chart.top,
    width,
    height,
  });
  sheet.charts = [...(sheet.charts ?? []), chart];
  if (options.select !== false) ctx.activeChart = chart.id;
  return chart;
}

/** Shallow-merge `patch` into a chart (re-anchoring it when moved). */
export function updateChart(
  ctx: Context,
  id: string,
  patch: Partial<Omit<Chart, "id">>
) {
  if (!checkProtection(ctx, "editObjects")) return;
  const found = findChart(ctx, id);
  if (!found) return;
  const { chart, sheet } = found;
  const moved =
    patch.left != null ||
    patch.top != null ||
    patch.width != null ||
    patch.height != null;
  const box = moved ? getChartBox(ctx, sheet.id!, chart) : null;
  Object.assign(chart, patch);
  if (box && !patch.anchor) {
    setChartBox(ctx, sheet.id!, chart, {
      left: patch.left ?? box.left,
      top: patch.top ?? box.top,
      width: patch.width ?? box.width,
      height: patch.height ?? box.height,
    });
  }
}

/** A chart's current box (following its anchor cells). */
export function getChartDisplayBox(ctx: Context, id: string): ChartBox | null {
  const found = findChart(ctx, id);
  if (!found) return null;
  return getChartBox(ctx, found.sheet.id!, found.chart);
}

/** Change how a chart follows its cells, keeping its current box. */
export function setChartPlacement(
  ctx: Context,
  id: string,
  placement: ChartPlacement
) {
  if (!checkProtection(ctx, "editObjects")) return;
  const found = findChart(ctx, id);
  if (!found) return;
  const box = getChartBox(ctx, found.sheet.id!, found.chart);
  found.chart.placement = placement;
  setChartBox(ctx, found.sheet.id!, found.chart, box);
}

export function deleteChart(ctx: Context, id?: string) {
  if (!checkProtection(ctx, "editObjects")) return;
  const target = id ?? ctx.activeChart;
  const found = findChart(ctx, target);
  if (!found) return;
  found.sheet.charts = found.sheet.charts!.filter((c) => c.id !== target);
  dissolveLoneGroups(found.sheet);
  if (ctx.activeChart === target) {
    ctx.activeChart = undefined;
    ctx.chartElement = undefined;
    ctx.chartEditorOpen = false;
  }
}

/**
 * Move Chart › Object in: move a chart to another sheet (its references
 * stay on their sheets), at `box` or at the same place.
 */
export function moveChartToSheet(
  ctx: Context,
  id: string,
  sheetId: string,
  box?: ChartBox
): Chart | null {
  if (!checkProtection(ctx, "editObjects")) return null;
  const found = findChart(ctx, id);
  const target = ctx.luckysheetfile.find((s) => s.id === sheetId);
  if (!found || !target) return null;
  if (!checkProtection(ctx, "editObjects", null, sheetId)) return null;
  const at = box ?? getChartBox(ctx, found.sheet.id!, found.chart);
  if (found.sheet.id === sheetId) {
    if (box) setChartBox(ctx, sheetId, found.chart, box);
    return found.chart;
  }
  found.sheet.charts = found.sheet.charts!.filter((c) => c.id !== id);
  const chart = found.chart;
  delete chart.group;
  delete chart.ungroupedFrom;
  dissolveLoneGroups(found.sheet);
  delete chart.anchor;
  target.charts = [...(target.charts ?? []), chart];
  setChartBox(ctx, sheetId, chart, at);
  return chart;
}

/** Bring Forward / Send Backward (to the front / back): chart z-order. */
export function reorderChart(
  ctx: Context,
  id: string,
  to: "forward" | "backward" | "front" | "back"
) {
  if (!checkProtection(ctx, "editObjects")) return;
  const found = findChart(ctx, id);
  if (!found?.sheet.charts) return;
  const list = [...found.sheet.charts];
  const i = found.index;
  const [c] = list.splice(i, 1);
  let at = i;
  if (to === "forward") at = Math.min(list.length, i + 1);
  else if (to === "backward") at = Math.max(0, i - 1);
  else if (to === "front") at = list.length;
  else at = 0;
  list.splice(at, 0, c);
  found.sheet.charts = list;
}

/** Add a copy of `chart` (e.g. from the clipboard) to the current sheet. */
export function pasteChart(
  ctx: Context,
  chart: Chart,
  position?: { left: number; top: number }
): Chart | null {
  if (!checkProtection(ctx, "editObjects")) return null;
  const sheetIndex = getSheetIndex(ctx, ctx.currentSheetId);
  if (sheetIndex == null) return null;
  const copy: Chart = JSON.parse(JSON.stringify(chart));
  copy.id = generateChartId();
  // a copy is not in the group of its original
  delete copy.group;
  delete copy.ungroupedFrom;
  if (position) {
    copy.left = position.left;
    copy.top = position.top;
  }
  const sheet = ctx.luckysheetfile[sheetIndex];
  if (sheet.id != null) {
    setChartBox(ctx, sheet.id, copy, {
      left: copy.left,
      top: copy.top,
      width: copy.width,
      height: copy.height,
    });
  }
  sheet.charts = [...(sheet.charts ?? []), copy];
  ctx.activeChart = copy.id;
  return copy;
}

/**
 * Formatting and options a series keeps when its references are replaced
 * (Excel keeps them by position).
 */
export function keepSeriesFormat(series: ChartSeries, old: ChartSeries) {
  const keep = <K extends keyof ChartSeries>(key: K) => {
    if (old[key] !== undefined) series[key] = old[key];
  };
  keep("color");
  keep("outline");
  keep("shadow");
  keep("effects");
  keep("pointColors");
  keep("pointOutlines");
  keep("type");
  keep("secondary");
  keep("scatter");
  keep("smooth");
  keep("lines");
  keep("markers");
  keep("marker");
  keep("pointMarkers");
  keep("lineWidth");
  keep("lineDash");
  keep("trendlines");
  keep("errorBars");
  keep("xErrorBars");
  keep("legendHidden");
  keep("box");
}

/** Re-read the series from the chart's source range. */
export function setChartSource(
  ctx: Context,
  id: string,
  source: ChartRange,
  seriesInRows?: boolean
) {
  if (!checkProtection(ctx, "editObjects")) return;
  const found = findChart(ctx, id);
  if (!found) return;
  const { chart } = found;
  const detected = detectChartSeries(ctx, source, {
    type: chart.type,
    seriesInRows,
  });
  // Keep explicit colours and per-series options by position.
  detected.series.forEach((s, i) => {
    const old = chart.series[i];
    if (!old) return;
    keepSeriesFormat(s, old);
  });
  chart.source = source;
  chart.seriesInRows = detected.seriesInRows;
  chart.series = detected.series;
  applyChartTypeDefaults(chart);
}

function unionRange(a: ChartRange | null, b: ChartRange | null | undefined) {
  if (!b || b.name != null) return a;
  if (!a)
    return {
      sheetId: b.sheetId,
      row: [...b.row],
      column: [...b.column],
    } as ChartRange;
  if (a.sheetId !== b.sheetId) return a;
  return {
    sheetId: a.sheetId,
    row: [Math.min(a.row[0], b.row[0]), Math.max(a.row[1], b.row[1])],
    column: [
      Math.min(a.column[0], b.column[0]),
      Math.max(a.column[1], b.column[1]),
    ],
  } as ChartRange;
}

/** Bounding range of all series references (for imported charts). */
export function inferChartSource(chart: Chart): ChartRange | null {
  let out: ChartRange | null = null;
  chart.series.forEach((s) => {
    out = unionRange(out, s.values);
    out = unionRange(out, s.nameRef);
    out = unionRange(out, s.categories);
    out = unionRange(out, s.sizes);
  });
  return out;
}

export function switchChartRowColumn(ctx: Context, id: string) {
  const found = findChart(ctx, id);
  if (!found) return;
  const { chart } = found;
  const source = chart.source ?? inferChartSource(chart);
  if (!source) return;
  setChartSource(ctx, id, source, !chart.seriesInRows);
}

/** Change the chart type, adjusting type-specific defaults. */
export function setChartType(
  ctx: Context,
  id: string,
  type: ChartType,
  grouping?: ChartGrouping
) {
  if (!checkProtection(ctx, "editObjects")) return;
  const found = findChart(ctx, id);
  if (!found) return;
  const { chart } = found;
  const prev = chart.type;
  chart.type = type;
  if (chartHasGrouping(type)) {
    chart.grouping = grouping ?? chart.grouping ?? "clustered";
    // a type chosen for the chart is that of all its groups
    if (grouping || type !== "combo") delete chart.groupings;
  } else {
    delete chart.grouping;
    delete chart.groupings;
  }
  if (
    (type === "line" || isXYType(type) || type === "combo") &&
    chart.markers == null
  ) {
    chart.markers = true;
  }
  if (!chartHasAxes(type)) chart.gridlines = false;
  else if (
    chart.gridlines === false &&
    (isXYType(prev) || !chartHasAxes(prev) || chart.gridlines == null)
  )
    chart.gridlines = true;
  if (type !== "combo") {
    chart.series.forEach((s) => {
      delete s.scatter;
      delete s.type;
      if (!isXYType(type)) delete s.xErrorBars;
    });
  }
  if (!chartSupportsSecondaryAxis(type)) {
    chart.series.forEach((s) => {
      delete s.secondary;
    });
  }
  // an X value is not the number of a category
  if (isXYType(prev) !== isXYType(type) && chart.categoryAxisOptions) {
    const { crossesAt, ...rest } = chart.categoryAxisOptions;
    if (Object.keys(rest).length) chart.categoryAxisOptions = rest;
    else delete chart.categoryAxisOptions;
  }
  // Scatter and bubble read X values from the first column (and bubble
  // sizes from every second one); re-detect when crossing.
  const { source } = chart;
  const layout = (t: ChartType) => {
    if (t === "bubble") return 2;
    return isXYType(t) ? 1 : 0;
  };
  if (source && layout(prev) !== layout(type)) {
    setChartSource(ctx, id, source, chart.seriesInRows);
  }
  applyChartTypeDefaults(chart, prev !== type);
}

// ---------------------------------------------------------------------------
// Resolution and rendering
// ---------------------------------------------------------------------------

function resolveSeriesName(
  ctx: Pick<Context, "luckysheetfile">,
  s: ChartSeries,
  index: number
) {
  if (s.name != null && s.name !== "") return s.name;
  if (s.nameRef) {
    const cells = readChartRange(ctx, s.nameRef);
    const text = cells
      .map((c) => c.display)
      .filter(Boolean)
      .join(" ");
    if (text) return text;
  }
  if (s.cache?.name) return s.cache.name;
  return `Series${index + 1}`;
}

function readNumbers(
  ctx: Pick<Context, "luckysheetfile">,
  range: ChartRange | null | undefined
) {
  return readChartRange(ctx, range).map((c) => c.numeric);
}

/** Cells of a reference in reading order (area after area). */
export function chartRangeCells(
  range: ChartRange | null | undefined
): { sheetId: string; r: number; c: number }[] {
  const out: { sheetId: string; r: number; c: number }[] = [];
  chartRangeAreas(range).forEach((a) => {
    for (let r = a.row[0]; r <= a.row[1] && out.length < 100000; r += 1) {
      for (let c = a.column[0]; c <= a.column[1]; c += 1) {
        out.push({ sheetId: a.sheetId, r, c });
      }
    }
  });
  return out;
}

/** Whether each cell of `range` is in a hidden row or column. */
function hiddenCellsOf(
  ctx: Pick<Context, "luckysheetfile">,
  range: ChartRange | null | undefined
): boolean[] {
  const cells = resolveChartRange(ctx, range);
  return chartRangeCells(cells).map(({ sheetId, r, c }) => {
    const config = sheetById(ctx, sheetId)?.config;
    return (
      config?.rowhidden?.[r] != null || config?.colhidden?.[c] != null || false
    );
  });
}

/** Colour of palette entry `index` for a chart. */
export function chartColor(chart: Pick<Chart, "palette">, index: number) {
  return paletteColor(chart.palette, index);
}

/** The dates of a category axis; texts among them make a text axis. */
function datesOfCells(cells: ChartCell[]) {
  const texts = cells.some((c) => c.numeric == null && c.display !== "");
  const dates = cells.map((c) => c.numeric);
  return !texts && dates.some((d) => d != null) ? dates : undefined;
}

function datesOfTexts(texts: string[]) {
  const dates = texts.map((t) => (t === "" ? null : Number(t)));
  return dates.some((d) => d != null) && !dates.some(Number.isNaN)
    ? dates
    : undefined;
}

function categoryCells(
  ctx: Pick<Context, "luckysheetfile">,
  chart: Chart,
  secondary: boolean
) {
  const range = chart.series.find(
    (s) => s.categories && (!secondary || s.secondary)
  )?.categories;
  return readChartRange(ctx, range).filter((c) => c.display !== "");
}

/** Whether a category axis has dates to be placed at (Excel's Axis Type). */
export function chartCategoriesAreDates(
  ctx: Pick<Context, "luckysheetfile">,
  chart: Chart,
  secondary = false
) {
  const cells = categoryCells(ctx, chart, secondary);
  return cells.length > 0 && cells.every((c) => c.date);
}

/** The number format of a category axis' cells, if they are numbers. */
export function chartCategoryFormat(
  ctx: Pick<Context, "luckysheetfile">,
  chart: Chart,
  secondary = false
) {
  return categoryCells(ctx, chart, secondary).find((c) => c.numeric != null)
    ?.format;
}

/** The numbers of a category axis' cells: the dates of a date axis. */
export function chartCategoryDates(
  ctx: Pick<Context, "luckysheetfile">,
  chart: Chart,
  secondary = false
) {
  return categoryCells(ctx, chart, secondary).flatMap((c) => c.numeric ?? []);
}

/** Resolve a chart's references into the renderer's model. */
const staticTitle = (chart: Chart, key: ChartTitleKey) =>
  key === "secondaryCategoryAxisTitle"
    ? chart.secondaryCategoryAxis?.title
    : chart[key];

/** The cells a title shows, when it is linked. */
export function chartTitleLink(chart: Chart, key: ChartTitleKey) {
  const link = chart.titleLinks?.[key];
  return link && link.text === staticTitle(chart, key) ? link.ref : undefined;
}

/** A title as it is shown: its own text, or that of its cells. */
export function chartTitleText(
  ctx: Pick<Context, "luckysheetfile">,
  chart: Chart,
  key: ChartTitleKey
): string | undefined {
  const ref = chartTitleLink(chart, key);
  const text = staticTitle(chart, key);
  if (!ref) return text;
  if (
    ref.name != null ? !chartNameTarget(ctx, ref) : !sheetById(ctx, ref.sheetId)
  )
    return text;
  return readChartRange(ctx, ref)
    .map((c) => c.display)
    .join(" ");
}

/** Writes a title, or links it to cells (`ref`). */
export function setChartTitle(
  ctx: Pick<Context, "luckysheetfile">,
  chart: Chart,
  key: ChartTitleKey,
  text: string,
  ref?: ChartRange
) {
  const { [key]: _old, ...others } = chart.titleLinks ?? {};
  const shown = ref
    ? readChartRange(ctx, ref)
        .map((c) => c.display)
        .join(" ") || " "
    : text;
  if (key === "secondaryCategoryAxisTitle") {
    const { title, ...axis } = chart.secondaryCategoryAxis ?? {};
    chart.secondaryCategoryAxis = shown ? { ...axis, title: shown } : axis;
  } else chart[key] = shown;
  const links = ref ? { ...others, [key]: { ref, text: shown } } : others;
  if (Object.keys(links).length) chart.titleLinks = links;
  else delete chart.titleLinks;
}

/**
 * The chart without references to names that give nothing any more: such
 * series show what was read last (their cache), as in Excel.
 */
function withoutLostNames(ctx: NameSource, chart: Chart): Chart {
  const lost = (range: ChartRange | null | undefined) =>
    range?.name != null && !chartNameTarget(ctx, range);
  if (!chart.series.some((s) => SERIES_REFS.some((key) => lost(s[key]))))
    return chart;
  return {
    ...chart,
    series: chart.series.map((s) => {
      const next = { ...s };
      SERIES_REFS.forEach((key) => {
        if (lost(next[key])) next[key] = null;
      });
      return next;
    }),
  };
}

export function resolveChartModel(
  ctx: Pick<Context, "luckysheetfile"> & {
    theme?: string;
    lang?: string | null;
  },
  source: Chart
): ChartRenderModel {
  const chart = withoutLostNames(ctx, source);
  let categories: string[] = [];
  // the X values of a scatter series are not the categories
  const listed = (s: ChartSeries) => !(s.scatter && chart.type === "combo");
  const categorySource = chart.series.find(
    (s) => s.categories && listed(s)
  )?.categories;
  const catFormat = chart.categoryAxisFormat;
  const catCode =
    catFormat?.sourceLinked === false ? catFormat.numberFormat : undefined;
  let categoryCellFormat: string | undefined;
  if (categorySource) {
    const cells = readChartRange(ctx, categorySource);
    categoryCellFormat = cells.find((c) => c.numeric != null)?.format;
    // Format Axis › Number, not linked to source: the category numbers
    // (dates) in the axis' own format
    categories = cells.map((c) =>
      catCode && c.numeric != null
        ? formatWithCode(catCode, c.numeric)
        : c.display
    );
  } else {
    const cached = chart.series.find((s) => s.cache?.categories && listed(s))
      ?.cache?.categories;
    if (cached) categories = cached.slice();
  }
  let categoryDates: ChartRenderModel["categoryDates"];
  if (chart.categoryAxisOptions?.date) {
    const values = categorySource
      ? datesOfCells(readChartRange(ctx, categorySource))
      : datesOfTexts(categories);
    if (values)
      categoryDates = {
        values,
        format: catCode ?? categoryCellFormat ?? "m/d/yyyy",
      };
  }
  let secondaryCategories: string[] | undefined;
  let secondaryCategoryDates: ChartRenderModel["categoryDates"];
  if (chart.secondaryCategoryAxis?.visible) {
    const own = chart.series.find(
      (s) => s.secondary && listed(s) && (s.categories || s.cache?.categories)
    );
    const cells = own?.categories && readChartRange(ctx, own.categories);
    const code = effectiveAxisFormat(chart.secondaryCategoryAxis, undefined);
    secondaryCategories =
      cells?.map((c) =>
        code && c.numeric != null ? formatWithCode(code, c.numeric) : c.display
      ) ?? own?.cache?.categories?.slice();
    if (chart.secondaryCategoryAxis.date && secondaryCategories) {
      const values = cells
        ? datesOfCells(cells)
        : datesOfTexts(secondaryCategories);
      const format = cells?.find((c) => c.numeric != null)?.format;
      if (values)
        secondaryCategoryDates = {
          values,
          format: code ?? format ?? "m/d/yyyy",
        };
    }
  }
  const pie = chart.type === "pie" || chart.type === "doughnut";
  const vary = pie || !!chart.varyColors;
  const pick = (i: number) => chartColor(chart, i);
  const blanks = chart.displayBlanksAs ?? "gap";
  const visibleOnly = chart.plotVisibleOnly !== false;
  // hidden rows / columns: a series whose cells are all hidden is not
  // plotted, a point hidden in every plotted series is not either
  const hiddenCells: (boolean[] | null)[] = chart.series.map((s) =>
    visibleOnly && s.values ? hiddenCellsOf(ctx, s.values) : null
  );
  const series: ChartRenderSeries[] = chart.series.map((s, i) => {
    let values: (number | null)[] = [];
    let labels: string[] | undefined;
    let connect: boolean[] | undefined;
    if (s.values) {
      const cells = readChartRange(ctx, s.values);
      values = cells.map((c) => c.numeric);
      labels = cells.map((c) => (c.numeric != null ? c.display : ""));
      // empty cells as zero / connected; #N/A is passed over (or treated
      // as an empty cell with "Show #N/A as an empty cell")
      cells.forEach((c, p) => {
        const na = c.display === "#N/A";
        const empty = c === EMPTY_CELL || (na && !!chart.displayNaAsBlank);
        if (empty && blanks === "zero") values[p] = 0;
        else if ((empty && blanks === "span") || (na && !empty)) {
          if (!connect) connect = [];
          connect[p] = true;
        }
      });
    } else if (s.cache?.values) {
      values = s.cache.values.slice();
    }
    let xValues: (number | null)[] | undefined;
    if (isXYType(chart.type) || !listed(s)) {
      if (s.categories) {
        const xs = readChartRange(ctx, s.categories);
        xValues = xs.some((c) => c.numeric != null)
          ? xs.map((c) => c.numeric)
          : undefined;
      } else if (s.cache?.categories) {
        const parsed = s.cache.categories.map((c) => {
          const v = Number(c);
          return c !== "" && Number.isFinite(v) ? v : null;
        });
        xValues = parsed.some((v) => v != null) ? parsed : undefined;
      }
      if (!listed(s)) {
        // without numbers the points are counted, as in a scatter chart
        xValues ??= values.map((_, p) => p + 1);
        values = values.map((v, p) => (xValues![p] == null ? null : v));
      }
    }
    const color = s.color || pick(i);
    let pointColors: string[] | undefined;
    if (vary && (pie || chart.series.length === 1)) {
      pointColors = values.map((_, p) => s.pointColors?.[p] || pick(p));
    } else if (s.pointColors?.length) {
      pointColors = values.map((_, p) => s.pointColors?.[p] || color);
    }
    let sizes: (number | null)[] | undefined;
    if (chart.type === "bubble") {
      if (s.sizes) sizes = readNumbers(ctx, s.sizes);
      else if (s.cache?.sizes) sizes = s.cache.sizes.slice();
      else sizes = values.map(() => 1);
    }
    const amounts = (bars: ChartSeriesErrorBars | undefined) => {
      if (!bars) return undefined;
      const { plus, minus, ...rest } = bars;
      return {
        ...rest,
        ...(plus ? { plusValues: readNumbers(ctx, plus) } : {}),
        ...(minus ? { minusValues: readNumbers(ctx, minus) } : {}),
      };
    };
    const errorBars = amounts(s.errorBars);
    const xErrorBars =
      isXYType(chart.type) || !listed(s) ? amounts(s.xErrorBars) : undefined;
    const cellsHidden = hiddenCells[i];
    const allHidden =
      !!cellsHidden && cellsHidden.length > 0 && cellsHidden.every(Boolean);
    return {
      name: resolveSeriesName(ctx, s, i),
      color,
      index: i,
      ...(s.filtered || allHidden ? { hidden: true } : {}),
      ...(s.outline !== undefined ? { outline: s.outline } : {}),
      ...(s.shadow ? { shadow: true } : {}),
      ...(s.effects ? { effects: s.effects } : {}),
      ...(connect ? { connect } : {}),
      values,
      ...(labels ? { labels } : {}),
      ...(xValues ? { xValues } : {}),
      ...(pointColors ? { pointColors } : {}),
      ...(s.pointOutlines && Object.keys(s.pointOutlines).length
        ? { pointOutlines: { ...s.pointOutlines } }
        : {}),
      ...(s.type && chart.type === "combo" ? { type: s.type } : {}),
      ...(s.secondary && chartSupportsSecondaryAxis(chart.type)
        ? { secondary: true }
        : {}),
      ...(s.smooth ? { smooth: true } : {}),
      ...(s.lines !== undefined ? { lines: s.lines } : {}),
      ...(s.markers !== undefined ? { markers: s.markers } : {}),
      ...(s.marker ? { marker: s.marker } : {}),
      ...(s.pointMarkers ? { pointMarkers: s.pointMarkers } : {}),
      ...(s.lineWidth !== undefined ? { lineWidth: s.lineWidth } : {}),
      ...(s.lineDash ? { lineDash: s.lineDash } : {}),
      ...(s.legendHidden ? { legendHidden: true } : {}),
      ...(sizes ? { sizes } : {}),
      ...(s.box && chart.type === "boxWhisker" ? { box: s.box } : {}),
      ...(s.trendlines?.length && chartSupportsTrendlines(chart.type)
        ? { trendlines: s.trendlines }
        : {}),
      ...(errorBars && chartSupportsTrendlines(chart.type)
        ? { errorBars }
        : {}),
      ...(xErrorBars ? { xErrorBars } : {}),
    };
  });
  // points in hidden rows / columns (in every plotted series), and the
  // categories unchecked in the Chart Filters
  let hiddenPoints: boolean[] | undefined;
  const plotted = series.filter((s) => !s.hidden);
  const masks = plotted
    .map((s) => hiddenCells[s.index ?? 0])
    .filter((m): m is boolean[] => !!m && m.length > 0);
  if (masks.length && masks.length === plotted.length) {
    const len = Math.max(...masks.map((m) => m.length));
    for (let p = 0; p < len; p += 1) {
      if (masks.every((m) => m[p])) {
        if (!hiddenPoints) hiddenPoints = [];
        hiddenPoints[p] = true;
      }
    }
  }
  chart.hiddenCategories?.forEach((p) => {
    if (!hiddenPoints) hiddenPoints = [];
    hiddenPoints[p] = true;
  });
  const axisFormats = chartAxisFormats(ctx, chart, categoryCellFormat);
  const themeName = ctx.theme === "dark" ? "dark" : "light";
  const style = chart.style ? getChartStyle(chart.style).spec(themeName) : {};
  const lang = ctx.lang || "en";
  const loc =
    chartLocales[lang] ?? chartLocales[lang.split("-")[0]] ?? chartLocales.en;
  return {
    type: chart.type,
    grouping: chartHasGrouping(chart.type) ? chart.grouping : undefined,
    ...(chart.groupings && chartHasGrouping(chart.type)
      ? { groupings: chart.groupings }
      : {}),
    ...(chart.hiddenLegendPoints?.length
      ? { hiddenLegendPoints: chart.hiddenLegendPoints }
      : {}),
    title: chartTitleText(ctx, chart, "title"),
    categoryAxisTitle: chartTitleText(ctx, chart, "categoryAxisTitle"),
    valueAxisTitle: chartTitleText(ctx, chart, "valueAxisTitle"),
    legend: chart.legend,
    dataLabels: chart.dataLabels,
    gridlines: chart.gridlines,
    markers: chart.markers,
    scatterLines: chart.scatterLines,
    varyColors: vary,
    valueAxis: chart.valueAxis,
    ...(chart.categoryAxisScale && isXYType(chart.type)
      ? { categoryAxisScale: chart.categoryAxisScale }
      : {}),
    ...(chart.categoryAxisOptions
      ? { categoryAxisOptions: chart.categoryAxisOptions }
      : {}),
    ...(chart.secondaryCategoryAxis
      ? {
          secondaryCategoryAxis: {
            ...chart.secondaryCategoryAxis,
            title: chartTitleText(ctx, chart, "secondaryCategoryAxisTitle"),
          },
        }
      : {}),
    ...(chart.secondaryCategoryAxisScale
      ? { secondaryCategoryAxisScale: chart.secondaryCategoryAxisScale }
      : {}),
    ...(secondaryCategories ? { secondaryCategories } : {}),
    ...(categoryDates ? { categoryDates } : {}),
    ...(secondaryCategoryDates ? { secondaryCategoryDates } : {}),
    secondaryValueAxis: chart.secondaryValueAxis,
    secondaryValueAxisTitle: chartTitleText(
      ctx,
      chart,
      "secondaryValueAxisTitle"
    ),
    dataLabelOptions: chart.dataLabelOptions,
    binning: chart.binning,
    radarStyle: chart.radarStyle,
    stockVariant: chart.stockVariant,
    waterfallTotals: chart.waterfallTotals,
    waterfallConnectors: chart.waterfallConnectors,
    waterfallColors: [pick(0), pick(1), pick(2)],
    bubbleScale: chart.bubbleScale,
    ...(chart.gapWidth != null ? { gapWidth: chart.gapWidth } : {}),
    ...(chart.overlap != null ? { overlap: chart.overlap } : {}),
    ...(chart.secondaryGapWidth != null
      ? { secondaryGapWidth: chart.secondaryGapWidth }
      : {}),
    ...(chart.secondaryOverlap != null
      ? { secondaryOverlap: chart.secondaryOverlap }
      : {}),
    style,
    labels: {
      increase: loc.increase ?? chartLocales.en.increase,
      decrease: loc.decrease ?? chartLocales.en.decrease,
      total: loc.total ?? chartLocales.en.total,
      cumulative: loc.cumulative ?? chartLocales.en.cumulative,
    },
    categories,
    series,
    ...(hiddenPoints ? { hiddenPoints } : {}),
    ...(chart.titleOverlay ? { titleOverlay: true } : {}),
    ...(chart.axes?.category === false ? { hideCategoryAxis: true } : {}),
    ...(chart.axes?.value === false ? { hideValueAxis: true } : {}),
    ...(chart.axes?.secondaryValue === false
      ? { hideSecondaryValueAxis: true }
      : {}),
    ...(chart.secondaryGridlines ? { secondaryGridlines: true } : {}),
    ...(chart.secondaryMinorGridlines ? { secondaryMinorGridlines: true } : {}),
    ...(chart.categoryGridlines ? { categoryGridlines: true } : {}),
    ...(chart.minorGridlines ? { minorGridlines: true } : {}),
    ...(chart.minorCategoryGridlines ? { minorCategoryGridlines: true } : {}),
    ...(chart.dataTable ? { dataTable: chart.dataTable } : {}),
    ...(chart.dropLines ? { dropLines: true } : {}),
    ...(chart.hiLowLines ? { hiLowLines: true } : {}),
    ...(chart.upDownBars ? { upDownBars: true } : {}),
    ...(chart.formats ? { formats: chart.formats } : {}),
    ...(axisFormats ? { axisFormats } : {}),
  };
}

/** The number format a value axis shows: its own, or the source cells'. */
function effectiveAxisFormat(
  options: ChartAxisNumberFormat | undefined,
  source: string | undefined
) {
  if (options?.sourceLinked === false) return options.numberFormat;
  return source;
}

/**
 * The number formats of a chart's axes (Format Axis › Number): each is
 * "Linked to source" by default, i.e. the format of the first value (X
 * value) cell of the first series plotted on it (Excel).
 */
export function chartAxisFormats(
  ctx: Pick<Context, "luckysheetfile">,
  chart: Chart,
  categoryCellFormat?: string
): ChartRenderModel["axisFormats"] {
  // counts and bins, not the source values: only formats of their own
  if (chart.type === "histogram" || chart.type === "pareto") {
    const own = Object.fromEntries(
      Object.entries({
        value: effectiveAxisFormat(chart.valueAxis, undefined),
        category: effectiveAxisFormat(chart.categoryAxisFormat, undefined),
      }).filter(([, code]) => code)
    );
    return Object.keys(own).length ? own : undefined;
  }
  const firstFormat = (secondary: boolean) => {
    const s = chart.series.find(
      (x) =>
        !x.filtered &&
        x.values &&
        !!x.secondary === secondary &&
        (secondary ? chartSupportsSecondaryAxis(chart.type) : true)
    );
    return readChartRange(ctx, s?.values).find((c) => c.numeric != null)
      ?.format;
  };
  const out: NonNullable<ChartRenderModel["axisFormats"]> = {};
  const value = effectiveAxisFormat(chart.valueAxis, firstFormat(false));
  if (value) out.value = value;
  if (
    chartSupportsSecondaryAxis(chart.type) &&
    chart.series.some((s) => s.secondary)
  ) {
    const secondary = effectiveAxisFormat(
      chart.secondaryValueAxis,
      firstFormat(true)
    );
    if (secondary) out.secondary = secondary;
    const xs = chart.series.find((s) => s.secondary && s.scatter)?.categories;
    if (xs && chart.secondaryCategoryAxis?.visible) {
      const format = effectiveAxisFormat(
        chart.secondaryCategoryAxis,
        readChartRange(ctx, xs).find((c) => c.numeric != null)?.format
      );
      if (format) out.secondaryCategory = format;
    }
  }
  if (isXYType(chart.type)) {
    let source = categoryCellFormat;
    if (source === undefined) {
      const xs = chart.series.find((s) => s.categories)?.categories;
      source = readChartRange(ctx, xs).find((c) => c.numeric != null)?.format;
    }
    const category = effectiveAxisFormat(chart.categoryAxisFormat, source);
    if (category) out.category = category;
  }
  return Object.keys(out).length ? out : undefined;
}

/** Chart chrome colours for a chart's style on a theme. */
export function chartThemeFor(
  chart: Pick<Chart, "style">,
  themeName: string | null | undefined
): ChartTheme {
  const name = themeName === "dark" ? "dark" : "light";
  const preset = chart.style ? getChartStyle(chart.style) : null;
  return getChartTheme(name, preset?.theme?.(name));
}

/** Render a chart to an SVG string at its own size. */
export function renderChartToSvg(
  ctx: NameSource & {
    theme?: string;
    lang?: string | null;
  },
  chart: Chart,
  theme?: ChartTheme | string,
  size?: { width: number; height: number }
) {
  const themeName = typeof theme === "string" ? theme : ctx.theme;
  const resolvedTheme =
    typeof theme === "object" ? theme : chartThemeFor(chart, themeName);
  return renderChartSvg(
    resolveChartModel({ ...ctx, theme: themeName }, chart),
    size?.width ?? chart.width,
    size?.height ?? chart.height,
    resolvedTheme
  );
}

/** The references of a series. */
const SERIES_REFS = ["values", "nameRef", "categories", "sizes"] as const;

/** Every range a chart reads, but for those of names. */
export function getChartRanges(chart: Chart): ChartRange[] {
  const out: ChartRange[] = [];
  const add = (r: ChartRange | null | undefined) => {
    chartRangeAreas(r).forEach((a) => out.push(a));
  };
  chart.series.forEach((s) => {
    add(s.values);
    add(s.nameRef);
    add(s.categories);
    add(s.sizes);
    [s.errorBars, s.xErrorBars].forEach((bars) => {
      add(bars?.plus);
      add(bars?.minus);
    });
  });
  return out;
}

/** Sheets a chart depends on (for cheap change detection). */
export function getChartReferencedSheetIds(
  chart: Chart,
  files: Pick<Sheet, "id">[] = []
): string[] {
  const ids = new Set<string>();
  // a name may be a formula with cells of any sheet
  mapChartRanges(chart, (range) => {
    if (range.name != null) files.forEach(({ id }) => id && ids.add(id));
    return range;
  });
  getChartRanges(chart).forEach((r) => ids.add(r.sheetId));
  return Array.from(ids);
}

// ---------------------------------------------------------------------------
// Reference adjustment on row/column insert and delete
// ---------------------------------------------------------------------------

type Axis = "row" | "column";

/**
 * Map every area of a reference; areas mapped to null are dropped (a union
 * keeps its other areas, like Excel), null when none is left.
 */
export function mapChartRange(
  range: ChartRange,
  fn: (area: ChartRangeArea) => ChartRangeArea | null
): ChartRange | null {
  if (range.name != null) return range;
  if (!range.areas?.length) {
    const next = fn(range);
    if (!next) return null;
    if (next === range) return range;
    return {
      sheetId: next.sheetId,
      row: next.row,
      column: next.column,
    };
  }
  const areas = chartRangeAreas(range);
  const mapped = areas.map(fn);
  if (mapped.every((a, i) => a === areas[i])) return range;
  return chartRangeFromAreas(mapped.filter((a): a is ChartRangeArea => !!a));
}

/** Replaces every reference of a chart by `fn` of it, in place. */
export function mapChartRanges(
  chart: Chart,
  fn: (range: ChartRange) => ChartRange | null
) {
  const replace = <K extends string>(
    owner: { [key in K]?: ChartRange | null } | undefined,
    key: K
  ) => {
    const range = owner?.[key];
    if (!range) return;
    const next = fn(range);
    // (untouched references are not written: the chart may be frozen)
    if (next !== range) owner![key] = next;
  };
  replace(chart, "source");
  Object.entries(chart.titleLinks ?? {}).forEach(([key, link]) => {
    const ref = fn(link.ref);
    if (!ref) delete chart.titleLinks![key as ChartTitleKey];
    else if (ref !== link.ref) link.ref = ref;
  });
  chart.series.forEach((s) => {
    SERIES_REFS.forEach((key) => replace(s, key));
    [s.errorBars, s.xErrorBars].forEach((bars) => {
      replace(bars, "plus");
      replace(bars, "minus");
    });
  });
}

function forEachChartRange(
  ctx: Pick<Context, "luckysheetfile">,
  area: (range: ChartRangeArea) => ChartRangeArea | null
) {
  ctx.luckysheetfile.forEach((sheet) => {
    sheet.charts?.forEach((chart) =>
      mapChartRanges(chart, (range) => mapChartRange(range, area))
    );
  });
}

/** Shift one span for `count` lines inserted before index `at`. */
export function shiftSpanForInsert(
  span: [number, number],
  at: number,
  count: number
): [number, number] {
  return [
    span[0] >= at ? span[0] + count : span[0],
    span[1] >= at ? span[1] + count : span[1],
  ];
}

/** Shrink/shift one span for lines `start..end` deleted; null if all gone. */
export function shiftSpanForDelete(
  span: [number, number],
  start: number,
  end: number
): [number, number] | null {
  const count = end - start + 1;
  const [a, b] = span;
  if (b < start) return span;
  if (a > end) return [a - count, b - count];
  const na = a < start ? a : start;
  const nb = b > end ? b - count : start - 1;
  return nb < na ? null : [na, nb];
}

/**
 * Keep charts in sync with a structural change (registered with refAdjust,
 * see modelSync.ts): series, category, name and source ranges follow their
 * cells (a range moved to another sheet by cut/paste follows it there; a
 * deleted one becomes null, i.e. #REF!), and the charts themselves follow
 * their anchor cells (chartAnchor.ts): they move with inserted / deleted
 * rows and columns (and "move and size" charts grow or shrink), and charts
 * whose cells are shifted or cut/pasted go with them. Called before the
 * cells move.
 */
export function adjustChartsForChange(ctx: Context, change: ReferenceChange) {
  const hasCharts = ctx.luckysheetfile.some((s) => s.charts?.length);
  if (!hasCharts || change.type === "renameSheet") return;
  adjustChartPlacements(ctx, change);
  forEachChartRange(ctx, (range) => {
    const next = locateRangeForChange(range, change, range.sheetId, true);
    if (!next) return null;
    if (
      next.sheetId === range.sheetId &&
      next.range.row[0] === range.row[0] &&
      next.range.row[1] === range.row[1] &&
      next.range.column[0] === range.column[0] &&
      next.range.column[1] === range.column[1]
    ) {
      return range;
    }
    return { sheetId: next.sheetId, ...next.range };
  });
}

/**
 * Rewrite chart references after `count` rows/columns were inserted at `at`
 * (the index of the first new line) on sheet `sheetId`, and move charts on
 * that sheet that sit below/right of the insertion point.
 */
export function adjustChartsForInsert(
  ctx: Context,
  sheetId: string,
  type: Axis,
  at: number,
  count: number
) {
  if (count <= 0) return;
  adjustChartsForChange(ctx, {
    type: "insert",
    sheetId,
    axis: type,
    index: at,
    count,
  });
}

/** Rewrite chart references after rows/columns `start..end` were deleted. */
export function adjustChartsForDelete(
  ctx: Context,
  sheetId: string,
  type: Axis,
  start: number,
  end: number
) {
  if (end < start) return;
  adjustChartsForChange(ctx, {
    type: "delete",
    sheetId,
    axis: type,
    start,
    end,
  });
}

/**
 * Charts of a duplicated sheet: new ids, and ranges on the original sheet
 * point at the copy (Excel's copied charts plot the copied data).
 */
export function remapDuplicatedCharts(
  charts: Chart[] | undefined,
  fromSheetId: string,
  toSheetId: string
): Chart[] | undefined {
  if (!charts?.length) return charts;
  const remap = <T extends ChartRange | null | undefined>(range: T): T =>
    // a name of the copied sheet is one of the copy, too
    range?.name != null && range.sheetId === fromSheetId
      ? { ...range, sheetId: toSheetId }
      : range
        ? (mapChartRange(range, (a) =>
            a.sheetId === fromSheetId ? { ...a, sheetId: toSheetId } : a
          ) as T)
        : range;
  const remapErrors = (bars: ChartSeriesErrorBars) => ({
    ...bars,
    plus: remap(bars.plus),
    minus: remap(bars.minus),
  });
  return charts.map((chart) => ({
    ...chart,
    id: generateChartId(),
    source: remap(chart.source),
    ...(chart.titleLinks
      ? {
          titleLinks: Object.fromEntries(
            Object.entries(chart.titleLinks).map(([key, link]) => [
              key,
              { ...link, ref: remap(link.ref) },
            ])
          ),
        }
      : {}),
    series: chart.series.map((s) => ({
      ...s,
      values: remap(s.values),
      nameRef: remap(s.nameRef),
      categories: remap(s.categories),
      ...(s.sizes ? { sizes: remap(s.sizes) } : {}),
      ...(s.errorBars ? { errorBars: remapErrors(s.errorBars) } : {}),
      ...(s.xErrorBars ? { xErrorBars: remapErrors(s.xErrorBars) } : {}),
    })),
  }));
}
