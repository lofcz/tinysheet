/**
 * Axes frames shared by the category charts (column, bar, line, area,
 * combo, waterfall, histogram, Pareto, stock) and the XY charts (scatter,
 * bubble): plot-area layout, gridlines, tick labels, axis titles and the
 * value → pixel mappings.
 */
import {
  axisFraction,
  AxisScale,
  buildAxisTicks,
  computeAxisScale,
  formatAxisTick,
  minorTicks,
} from "./axis";
import { effectsAttr, legacyShadowEffects } from "./effects";
import {
  AXIS_TITLE_SIZE,
  escapeXml,
  formatWithCode,
  LABEL_SIZE,
  line,
  rect,
  Rect,
  svgText,
  truncateText,
  widestText,
} from "./svg";
import type { DateScale } from "./dateAxis";
import type {
  ChartCategoryAxisOptions,
  ChartFormats,
  ChartRenderModel,
  ChartSecondaryCategoryAxis,
  ChartStyleSpec,
  ChartTheme,
  ChartTickLabelPosition,
  ChartValueAxisOptions,
} from "./types";

export type ValueAxis = {
  scale: AxisScale;
  format: (v: number) => string;
  /**
   * Where the other axis crosses this one, when it is set; else at zero,
   * and at category 1 or the lowest X value.
   */
  crossing?: number;
  /** Where the tick labels stand (c:tickLblPos). */
  labels?: ChartTickLabelPosition;
};

/** The place on an axis where the other one crosses it. */
function crossingOf(options: ChartValueAxisOptions | undefined) {
  if (options?.crosses === "min") return { crossing: -Infinity };
  if (options?.crosses === "max") return { crossing: Infinity };
  const at = options?.crossesAt;
  return at != null && Number.isFinite(at) ? { crossing: at } : {};
}

/** An axis that is crossed as these options say. */
export const crossedAt = (
  { crossing, ...axis }: ValueAxis,
  options: ChartValueAxisOptions | undefined
): ValueAxis => ({ ...axis, ...crossingOf(options) });

function crossingValue({ scale, crossing }: ValueAxis) {
  return Math.min(scale.max, Math.max(scale.min, crossing ?? 0));
}

/** Where the tick labels of an axis stand in the plot. */
type LabelPlace = {
  /** The line they stand at, 0–1 from the plot's left or bottom edge. */
  at: number;
  /** To the right of it or above it. */
  far: boolean;
};

/**
 * The place of an axis' labels along the axis it crosses. Beside the line
 * they are towards the low end, but outside of an axis at the high end.
 */
function labelPlace(
  across: ValueAxis,
  position: ChartTickLabelPosition | undefined
): LabelPlace {
  const { scale, crossing } = across;
  const reversed = !!scale.reversed;
  const where = position ?? (crossing != null ? "nextTo" : "low");
  if (where !== "nextTo") {
    const far = (where === "high") !== reversed;
    return { at: Number(far), far };
  }
  return {
    at: axisFraction(scale, crossingValue(across)),
    far: (crossing != null && crossing >= scale.max) !== reversed,
  };
}

/** Whether labels stand outside the plot, at the same edge as others. */
const sameEdge = (a: LabelPlace, b: LabelPlace) =>
  a.far === b.far && a.at === Number(a.far) && b.at === Number(b.far);

const opposite = ({ far }: LabelPlace): LabelPlace => ({
  at: Number(!far),
  far: !far,
});

/**
 * Room needed beside the plot by labels of this size, of which those at a
 * line within the plot have some already (`total`: plot and room).
 */
function labelRoom(size: number, { at, far }: LabelPlace, total: number) {
  const from = far ? 1 - at : at;
  if (from <= 0) return size;
  if (from >= 1) return 6;
  return Math.max(6, (size - from * total) / (1 - from));
}

/** Whether an axis crosses within the plot rather than on its edge. */
function crossesInside({ scale, crossing }: ValueAxis) {
  return crossing != null && crossing > scale.min && crossing < scale.max;
}

/** Whether a format code formats numbers beyond General. */
function realFormat(code: string | undefined): code is string {
  return !!code && !/^general$/i.test(code.trim());
}

/**
 * Value axis from data extents; `percent` gives Excel's 0–100% axis;
 * `code` is the tick labels' number format (the source cells' by default).
 */
export function makeValueAxis(
  min: number,
  max: number,
  options?: ChartValueAxisOptions,
  percent = false,
  code?: string
): ValueAxis {
  const axis = uprightAxis(min, max, options, percent, code);
  const { minorUnit } = options ?? {};
  return {
    ...axis,
    ...crossingOf(options),
    ...(options?.labelPosition ? { labels: options.labelPosition } : {}),
    scale: {
      ...axis.scale,
      ...(options?.reversed ? { reversed: true } : {}),
      ...(minorUnit != null && minorUnit > 0 ? { minorUnit } : {}),
    },
  };
}

function uprightAxis(
  min: number,
  max: number,
  options: ChartValueAxisOptions | undefined,
  percent: boolean,
  code: string | undefined
): ValueAxis {
  if (percent) {
    const explicit =
      options?.sourceLinked === false && realFormat(options.numberFormat)
        ? options.numberFormat
        : undefined;
    const own = (v: number | undefined, auto: number) =>
      v != null && Number.isFinite(v) ? v : auto;
    const lo = own(options?.min, min < -1e-9 ? -1 : 0);
    let hi = own(options?.max, max > 1e-9 || lo >= 0 ? 1 : 0);
    if (hi <= lo) hi = lo + 1;
    const unit = own(options?.majorUnit, 0.1);
    const step = unit > (hi - lo) / 1000 ? unit : 0.1;
    const ticks = buildAxisTicks(lo, hi, step, { min: lo, max: hi }).filter(
      (v) => v <= hi + step * 1e-9
    );
    return {
      scale: { min: lo, max: hi, step, ticks },
      format: explicit
        ? (v) => formatWithCode(explicit, v)
        : (v) => `${Math.round(v * 100)}%`,
    };
  }
  const scale = computeAxisScale(
    Number.isFinite(min) ? min : 0,
    Number.isFinite(max) ? max : 1,
    options
  );
  if (realFormat(code)) {
    return { scale, format: (v) => formatWithCode(code, snapTick(v, scale)) };
  }
  return { scale, format: (v) => formatAxisTick(v, scale.step) };
}

/** A tick value without floating-point noise (0.30000000000000004). */
function snapTick(v: number, scale: AxisScale) {
  const digits = Math.max(0, -Math.floor(Math.log10(scale.step || 1)) + 2);
  return Number(v.toFixed(Math.min(15, digits)));
}

/** Whether a tick lies past the ends of its scale. */
function offScale({ min, max }: AxisScale, tick: number) {
  const slack = (max - min) * 1e-9;
  return tick < min - slack || tick > max + slack;
}

export function pushAxisTitles(
  out: string[],
  area: Rect,
  plot: Rect,
  theme: ChartTheme,
  leftTitle: string,
  bottomTitle: string,
  rightTitle = "",
  formats?: ChartFormats,
  horizontal = false,
  swap: { x?: boolean; y?: boolean } = {}
) {
  const leftX = area.x + AXIS_TITLE_SIZE / 2 + 2;
  const rightX = area.x + area.width - AXIS_TITLE_SIZE / 2 - 2;
  const family = theme.fontFamily;
  const leftKey = horizontal ? "categoryAxisTitle" : "valueAxisTitle";
  const bottomKey = horizontal ? "valueAxisTitle" : "categoryAxisTitle";
  const fill = (key: "categoryAxisTitle" | "valueAxisTitle") =>
    formats?.[key]?.text ?? theme.mutedText;
  if (leftTitle) {
    const x = swap.x ? rightX : leftX;
    const y = plot.y + plot.height / 2;
    out.push(
      tagged(leftKey, [
        svgText(x, y, truncateText(leftTitle, plot.height, AXIS_TITLE_SIZE), {
          size: AXIS_TITLE_SIZE,
          fill: fill(leftKey),
          anchor: "middle",
          baseline: "central",
          weight: "600",
          rotate: -90,
          family,
        }),
      ])
    );
  }
  if (rightTitle) {
    const rightKey = horizontal
      ? "secondaryCategoryAxisTitle"
      : "secondaryValueAxisTitle";
    const x = swap.x ? leftX : rightX;
    const y = plot.y + plot.height / 2;
    out.push(
      tagged(rightKey, [
        svgText(x, y, truncateText(rightTitle, plot.height, AXIS_TITLE_SIZE), {
          size: AXIS_TITLE_SIZE,
          fill: formats?.[rightKey]?.text ?? theme.mutedText,
          anchor: "middle",
          baseline: "central",
          weight: "600",
          rotate: 90,
          family,
        }),
      ])
    );
  }
  if (bottomTitle) {
    out.push(
      tagged(bottomKey, [
        svgText(
          plot.x + plot.width / 2,
          swap.y ? area.y + AXIS_TITLE_SIZE : area.y + area.height - 3,
          truncateText(bottomTitle, plot.width, AXIS_TITLE_SIZE),
          {
            size: AXIS_TITLE_SIZE,
            fill: fill(bottomKey),
            anchor: "middle",
            weight: "600",
            family,
          }
        ),
      ])
    );
  }
}

/** The categories along the category axis, in pixels. */
export type CategoryScale = {
  /** Size of one category band. */
  band: number;
  /** Start of band `i`. */
  bandStart: (i: number) => number;
  /** Centre of category `i`. */
  catCoord: (i: number) => number;
  /** Centre of a (fractional, 0-based) place on the axis. */
  slotCoord: (slot: number) => number;
  /** The place of category `i`: its number, or its date. */
  slot: (i: number) => number;
};

export type CategoryFrame = CategoryScale & {
  plot: Rect;
  count: number;
  /** The categories of the series on the secondary axis. */
  secondaryCategories: CategoryScale;
  horizontal: boolean;
  /** Value → pixel along the value axis. */
  vPos: (v: number, secondary?: boolean) => number;
  /** The value where bars start (0 clamped into the axis). */
  baseline: (secondary?: boolean) => number;
  /** (category pixel, value pixel) → (x, y). */
  point: (cat: number, val: number) => [number, number];
  /** Behind the marks: plot fill, gridlines. */
  pre: string[];
  /** Above the marks: axis lines, tick labels, titles. */
  post: string[];
};

export type CategoryFrameOptions = {
  count: number;
  labels: string[];
  primary: ValueAxis;
  secondary?: ValueAxis;
  horizontal?: boolean;
  /** Area charts: first and last category on the plot edges. */
  edgeToEdge?: boolean;
  /**
   * With `edgeToEdge`: the bands are as wide as the space between two
   * categories, so the outer halves of the first and last lie off the plot.
   */
  wideBands?: boolean;
  /** Order and crossing of the category axis. */
  categoryAxis?: ChartCategoryAxisOptions;
  /** Category axis of the secondary series, when it is shown. */
  secondaryCategoryAxis?: ChartSecondaryCategoryAxis & {
    labels: string[];
    edgeToEdge: boolean;
    dates?: DateScale;
    dateFormat?: (serial: number) => string;
  };
  /** Categories at their dates. */
  dates?: DateScale;
  dateFormat?: (serial: number) => string;
  categoryTitle?: string;
  valueTitle?: string;
  secondaryTitle?: string;
  gridlines?: boolean;
  style?: ChartStyleSpec;
  /** Hide the value axis labels (funnel-like charts). */
  hideValueAxis?: boolean;
  hideSecondaryValueAxis?: boolean;
  secondaryGridlines?: boolean;
  secondaryMinorGridlines?: boolean;
  /** Hide the category axis (line and labels). */
  hideCategoryAxis?: boolean;
  /** Major gridlines of the category axis. */
  categoryGridlines?: boolean;
  minorGridlines?: boolean;
  minorCategoryGridlines?: boolean;
  formats?: ChartFormats;
  /** Room kept under the plot (a data table) instead of category labels. */
  bottomReserve?: number;
  /** Minimum room left of the plot (the data table's series names). */
  minLeft?: number;
} & OverPlot;

/**
 * A chart over another one, with axes of its own: it has the other's plot
 * area, and leaves that area's fill and outline to it.
 */
export type OverPlot = { plot?: Rect; over?: boolean };

/** What the frame of every chart takes from its model. */
export function frameChrome(model: ChartRenderModel) {
  return {
    categoryTitle: model.categoryAxisTitle,
    valueTitle: model.valueAxisTitle,
    secondaryTitle: model.secondaryValueAxisTitle,
    gridlines: model.gridlines,
    style: model.style,
    hideValueAxis: model.hideValueAxis,
    hideSecondaryValueAxis: model.hideSecondaryValueAxis,
    secondaryGridlines: model.secondaryGridlines,
    secondaryMinorGridlines: model.secondaryMinorGridlines,
    hideCategoryAxis: model.hideCategoryAxis,
    categoryGridlines: model.categoryGridlines,
    minorGridlines: model.minorGridlines,
    minorCategoryGridlines: model.minorCategoryGridlines,
    formats: model.formats,
  };
}

/** A group of elements that can be picked in the sheet. */
export function tagged(el: string, parts: string[], extra = "") {
  const body = parts.join("");
  return body ? `<g data-chart-el="${el}"${extra}>${body}</g>` : "";
}

/** The transparent hit area of the plot, with its fill / outline. */
export function plotAreaRect(
  plot: Rect,
  style: ChartStyleSpec | undefined,
  formats: ChartFormats | undefined
) {
  const f = formats?.plotArea;
  let fill = style?.plotFill ?? "transparent";
  if (f?.fill !== undefined) fill = f.fill ?? "transparent";
  const stroke = f?.line
    ? ` stroke="${escapeXml(f.line)}" stroke-width="${Number(f.lineWidth ?? 1)}"`
    : "";
  return rect(
    plot,
    fill,
    `${stroke}${effectsAttr(
      f?.effects ?? (f?.shadow ? legacyShadowEffects() : null)
    )} data-chart-el="plotArea"`
  );
}

/** Muted text colour of an axis (its Text Fill when formatted). */
function axisText(
  theme: ChartTheme,
  formats: ChartFormats | undefined,
  key: "categoryAxis" | "valueAxis"
) {
  return formats?.[key]?.text ?? theme.mutedText;
}

/** A line's colour; `null` is No Line. */
function lineColor(color: string | null | undefined, usual: string) {
  return color === null ? "none" : (color ?? usual);
}

/** The format of a secondary axis (or its title), by default the primary's. */
function secondaryFormat(
  formats: ChartFormats | undefined,
  key: "CategoryAxis" | "ValueAxis" | "CategoryAxisTitle" | "ValueAxisTitle"
) {
  const primary = (key[0].toLowerCase() + key.slice(1)) as keyof ChartFormats;
  return formats?.[`secondary${key}`] ?? formats?.[primary];
}

export function layoutCategoryFrame(
  area: Rect,
  theme: ChartTheme,
  o: CategoryFrameOptions
): CategoryFrame {
  const horizontal = !!o.horizontal;
  const family = theme.fontFamily;
  const { count } = o;
  const pScale = o.primary.scale;
  const valueLabels = pScale.ticks.map((t) => o.primary.format(t));
  const showValues = !o.hideValueAxis && o.primary.labels !== "none";
  const valueLabelW = showValues ? widestText(valueLabels, LABEL_SIZE, 8) : 0;
  type Dated = Pick<CategoryFrameOptions, "dates" | "dateFormat">;
  const dateLabels = (most: number, { dates, dateFormat }: Dated = o) =>
    (dates?.ticks(most) ?? []).map(({ at, serial }) => ({
      slot: at,
      text: dateFormat?.(serial) ?? String(serial),
    }));
  const sScale = o.secondary?.scale;
  const secondaryLabels = sScale
    ? sScale.ticks.map((t) => o.secondary!.format(t))
    : [];
  const secondaryLabelW = sScale
    ? widestText(secondaryLabels, LABEL_SIZE, 8)
    : 0;

  const catTitle = o.categoryTitle?.trim() || "";
  const valTitle = o.valueTitle?.trim() || "";
  const secTitle = sScale ? o.secondaryTitle?.trim() || "" : "";
  const leftTitle = horizontal ? catTitle : valTitle;
  const bottomTitle = horizontal ? valTitle : catTitle;

  const slots = o.dates?.slots ?? count;
  // a category axis from 0 to 1; crossing at a category is on its tick, or
  // before its band when the axis crosses between the categories
  const unitAxis = (
    options: ChartCategoryAxisOptions | undefined,
    size: number,
    onTicks: boolean,
    dates?: DateScale
  ): ValueAxis => {
    const steps = Math.max(1, onTicks && size > 1 ? size - 1 : size);
    // dates that are drawn as categories have no place for a date
    const evenly = options?.date && !dates && options.crossesAt != null;
    const { crossing } = crossingOf(evenly ? undefined : options);
    const place =
      crossing != null && dates && Number.isFinite(crossing)
        ? dates.slotOf(crossing)
        : (crossing ?? 1) - 1;
    return {
      scale: {
        min: 0,
        max: 1,
        step: 1,
        ticks: [],
        reversed: !!options?.reversed,
      },
      format: String,
      ...(crossing != null ? { crossing: place / steps } : {}),
    };
  };
  const edge = !!o.edgeToEdge && slots > 1;
  const catAxis = unitAxis(o.categoryAxis, slots, edge, o.dates);
  const reversed = !!catAxis.scale.reversed;
  const valueAt = labelPlace(catAxis, o.primary.labels);
  const catAt = labelPlace(o.primary, o.categoryAxis?.labelPosition);
  // the secondary axes, by default across from the primary ones; two axes
  // on one edge would cover each other's labels
  const second =
    sScale && o.secondaryCategoryAxis?.visible
      ? o.secondaryCategoryAxis
      : undefined;
  const secondSlots = second
    ? (second.dates?.slots ?? second.labels.length)
    : slots;
  const { crosses, crossesAt } = o.secondaryCategoryAxis ?? {};
  const secondAxis = unitAxis(
    {
      reversed: second?.reversed ?? reversed,
      crosses:
        crosses ??
        (o.categoryAxis?.crosses === "max" ? ("min" as const) : "max"),
      ...(crosses == null && crossesAt != null
        ? { crosses: undefined, crossesAt }
        : {}),
      date: second ? second.date : o.categoryAxis?.date,
    },
    secondSlots,
    second ? second.edgeToEdge : edge,
    second ? second.dates : o.dates
  );
  let secondValueAt = labelPlace(secondAxis, o.secondary?.labels);
  if (sameEdge(secondValueAt, valueAt)) secondValueAt = opposite(valueAt);
  let secondCatAt = second
    ? labelPlace(o.secondary!, second.labelPosition ?? "nextTo")
    : opposite(catAt);
  if (sameEdge(secondCatAt, catAt)) secondCatAt = opposite(catAt);
  const showSecondValues =
    !!sScale && !o.hideSecondaryValueAxis && o.secondary!.labels !== "none";
  const showSecondCats = !!second && second.labelPosition !== "none";
  const secondCatTitle = second?.title?.trim() || "";
  const swapX = horizontal ? catAt.far : valueAt.far;
  const swapY = horizontal ? valueAt.far : catAt.far && !o.bottomReserve;

  const hideCat = !!o.hideCategoryAxis;
  const catLabelsShown =
    !hideCat && !o.bottomReserve && o.categoryAxis?.labelPosition !== "none";
  const shownLabels = o.dates ? dateLabels(20).map((l) => l.text) : o.labels;
  const catLabelW =
    horizontal && catLabelsShown
      ? Math.min(widestText(shownLabels, LABEL_SIZE, 8), area.width * 0.3)
      : 0;
  const secondCatLabelW =
    horizontal && showSecondCats
      ? Math.min(
          widestText(
            second!.dates
              ? dateLabels(20, second).map((l) => l.text)
              : second!.labels,
            LABEL_SIZE,
            8
          ),
          area.width * 0.3
        )
      : 0;
  const leftLabelW = horizontal ? catLabelW : valueLabelW;
  const leftTitleW = leftTitle ? AXIS_TITLE_SIZE + 8 : 0;
  const rightTitleW = secTitle ? AXIS_TITLE_SIZE + 8 : 0;
  const bottomTitleH = bottomTitle ? AXIS_TITLE_SIZE + 8 : 0;
  const topTitleH = secondCatTitle ? AXIS_TITLE_SIZE + 8 : 0;
  const textH = LABEL_SIZE + 8;
  const bottomShown = horizontal ? showValues : catLabelsShown;

  // room on the primary axis' side and across from it
  const [xAt, yAt] = horizontal ? [catAt, valueAt] : [valueAt, catAt];
  const rooms = (
    total: number,
    first: [size: number, at: LabelPlace, title: number],
    other: [size: number, at: LabelPlace, title: number] | null,
    least: number
  ) => {
    const space = total - first[2] - (other?.[2] ?? 0) - 6;
    let near = first[2] + labelRoom(first[0], first[1], space);
    let across = least;
    if (other) {
      const room = labelRoom(other[0], other[1], space);
      const same = other[1].far === first[1].far;
      if (same) near += room;
      across = (same ? least : room) + other[2];
    }
    return first[1].far ? [across, near] : [near, across];
  };
  const [leftPad, rightPad] = rooms(
    area.width,
    [leftLabelW + 6, xAt, leftTitleW],
    // across from the primary axis on the left: the secondary values, or
    // the secondary categories of a bar chart
    horizontal
      ? second
        ? [
            showSecondCats ? secondCatLabelW + 6 : 6,
            secondCatAt,
            secondCatTitle ? AXIS_TITLE_SIZE + 8 : 0,
          ]
        : null
      : sScale
        ? [
            showSecondValues ? secondaryLabelW + 8 : 6,
            secondValueAt,
            rightTitleW,
          ]
        : null,
    horizontal ? valueLabelW / 2 : 6
  );
  const [bottomPad, topPad] = o.bottomReserve
    ? [bottomTitleH + o.bottomReserve, showSecondCats ? textH + topTitleH : 6]
    : rooms(
        area.height,
        [bottomShown ? textH : 6, yAt, bottomTitleH],
        horizontal
          ? sScale
            ? [showSecondValues ? textH : 6, secondValueAt, rightTitleW]
            : null
          : second
            ? [showSecondCats ? textH : 6, secondCatAt, topTitleH]
            : null,
        6
      );
  const plot: Rect = {
    x: Math.max(area.x + leftPad, area.x + (o.minLeft ?? 0)),
    y: area.y + topPad,
    width: 0,
    height: 0,
  };
  plot.width = Math.max(10, area.x + area.width - rightPad - plot.x);
  plot.height = Math.max(10, area.y + area.height - bottomPad - plot.y);
  if (o.plot) Object.assign(plot, o.plot);

  const scaleFor = (secondary?: boolean) =>
    secondary && sScale ? sScale : pScale;
  const vPos = (v: number, secondary?: boolean) => {
    const s = scaleFor(secondary);
    const at = axisFraction(s, v);
    return horizontal
      ? plot.x + at * plot.width
      : plot.y + plot.height - at * plot.height;
  };
  const baseline = (secondary?: boolean) =>
    crossingValue(secondary && o.secondary ? o.secondary : o.primary);
  const catSpan = horizontal ? plot.height : plot.width;
  const categoriesAt = (
    size: number,
    toEdge: boolean,
    backwards: boolean,
    slot: (i: number) => number
  ): CategoryScale & { wide: boolean } => {
    const wide = toEdge && size > 1 && !!o.wideBands;
    const band = catSpan / Math.max(1, wide ? size - 1 : size);
    /** The place on the axis counted from the left or bottom. */
    const place = (s: number) => (backwards ? size - 1 - s : s);
    const slotStart = (s: number) => {
      const at = place(s) - (wide ? 0.5 : 0);
      return horizontal
        ? plot.y + plot.height - (at + 1) * band
        : plot.x + at * band;
    };
    const slotCoord = (s: number) => {
      if (toEdge && size > 1 && !wide)
        return horizontal
          ? plot.y + plot.height - (place(s) * plot.height) / (size - 1)
          : plot.x + (place(s) * plot.width) / (size - 1);
      if (!toEdge || size > 1) return slotStart(s) + band / 2;
      return plot.x + plot.width / 2;
    };
    return {
      wide,
      band,
      slot,
      slotCoord,
      bandStart: (i) => slotStart(slot(i)),
      catCoord: (i) => slotCoord(slot(i)),
    };
  };
  const primaryCats = categoriesAt(
    slots,
    !!o.edgeToEdge,
    reversed,
    o.dates ? (i) => o.dates!.positions[i] : (i) => i
  );
  const secondaryCats = second
    ? categoriesAt(
        secondSlots,
        second.edgeToEdge,
        !!secondAxis.scale.reversed,
        second.dates ? (i) => second.dates!.positions[i] : (i) => i
      )
    : primaryCats;
  const point = (cat: number, val: number): [number, number] =>
    horizontal ? [val, cat] : [cat, val];

  /** How many dates have room beside each other. */
  const maxDates = (dated: Dated = o) =>
    horizontal
      ? catSpan / (LABEL_SIZE + 4)
      : catSpan /
        (Math.max(
          20,
          widestText(
            dateLabels(2, dated).map((l) => l.text),
            LABEL_SIZE,
            0
          )
        ) +
          8);

  const pre: string[] = [];
  const post: string[] = [];
  if (!o.over) pre.push(plotAreaRect(plot, o.style, o.formats));
  const dash = o.style?.gridDash ? ' stroke-dasharray="3 3"' : "";
  const gridColor = lineColor(o.formats?.majorGridlines?.line, theme.gridline);
  const grid: string[] = [];
  const minor: string[] = [];
  const valueText: string[] = [];
  const secondValueText: string[] = [];
  const secondValueFormat = secondaryFormat(o.formats, "ValueAxis");
  const catText: string[] = [];
  const valueFill = axisText(theme, o.formats, "valueAxis");
  const catFill = axisText(theme, o.formats, "categoryAxis");

  // Gridlines (major, minor) and value-axis labels
  const valueLine = (p: number, color: string, into: string[]) =>
    into.push(
      horizontal
        ? line(p, plot.y, p, plot.y + plot.height, color, 1, dash)
        : line(plot.x, p, plot.x + plot.width, p, color, 1, dash)
    );
  const labelX = ({ at, far }: LabelPlace) =>
    plot.x + at * plot.width + (far ? 5 : -5);
  const labelY = ({ at, far }: LabelPlace) =>
    plot.y + (1 - at) * plot.height + (far ? -5 : LABEL_SIZE + 4);
  const anchorOf = ({ far }: LabelPlace) => (far ? "start" : "end");
  pScale.ticks.forEach((t, i) => {
    if (offScale(pScale, t)) return;
    const p = vPos(t);
    if (o.gridlines !== false) valueLine(p, gridColor, grid);
    if (o.minorGridlines) {
      minorTicks(pScale, i).forEach((v) =>
        valueLine(vPos(v), gridColor, minor)
      );
    }
    if (!showValues) return;
    valueText.push(
      horizontal
        ? svgText(p, labelY(valueAt), valueLabels[i], {
            size: LABEL_SIZE,
            fill: valueFill,
            anchor: "middle",
            family,
          })
        : svgText(labelX(valueAt), p, valueLabels[i], {
            size: LABEL_SIZE,
            fill: valueFill,
            anchor: anchorOf(valueAt),
            baseline: "central",
            family,
          })
    );
  });
  const categoryGrid = (
    cats: CategoryScale,
    size: number,
    axis: {
      edge: boolean;
      /** Ticks on the categories, rather than between them. */
      onTicks: boolean;
      backwards: boolean;
      major: boolean;
      minor: boolean;
    } & Dated
  ) => {
    const { dates } = axis;
    const across = (p: number) =>
      horizontal
        ? line(plot.x, p, plot.x + plot.width, p, gridColor, 1, dash)
        : line(p, plot.y, p, plot.y + plot.height, gridColor, 1, dash);
    if (dates) {
      const at = (slot: number, into: string[]) => {
        if (slot > 0)
          into.push(across(cats.slotCoord(axis.edge ? slot : slot - 0.5)));
      };
      const ticks = dates.ticks(maxDates(axis)).map((t) => t.at);
      if (axis.major) ticks.forEach((slot) => at(slot, grid));
      if (axis.minor)
        dates.minorTicks(100).forEach((slot) => {
          if (!ticks.includes(slot)) at(slot, minor);
        });
      return;
    }
    const steps = axis.edge && axis.onTicks ? size - 1 : size;
    const step = catSpan / Math.max(1, steps);
    for (let i = 0; i <= steps; i += 1) {
      const p = (axis.backwards ? steps - i : i) * step;
      const at = horizontal ? plot.y + plot.height - p : plot.x + p;
      const half = horizontal !== axis.backwards ? -step / 2 : step / 2;
      if (axis.major && i > 0) grid.push(across(at));
      if (axis.minor && i < steps) minor.push(across(at + half));
    }
  };
  if (o.categoryGridlines || o.minorCategoryGridlines)
    categoryGrid(primaryCats, count, {
      edge,
      onTicks: !!o.categoryAxis?.crossBetween,
      backwards: reversed,
      major: !!o.categoryGridlines,
      minor: !!o.minorCategoryGridlines,
      dates: o.dates,
      dateFormat: o.dateFormat,
    });
  if (second?.gridlines || second?.minorGridlines)
    categoryGrid(secondaryCats, second.labels.length, {
      edge: second.edgeToEdge && secondSlots > 1,
      onTicks: true,
      backwards: !!secondAxis.scale.reversed,
      major: !!second.gridlines,
      minor: !!second.minorGridlines,
      dates: second.dates,
      dateFormat: second.dateFormat,
    });
  if (sScale && (o.secondaryGridlines || o.secondaryMinorGridlines))
    sScale.ticks.forEach((t, i) => {
      if (offScale(sScale, t)) return;
      if (o.secondaryGridlines) valueLine(vPos(t, true), gridColor, grid);
      if (o.secondaryMinorGridlines)
        minorTicks(sScale, i).forEach((v) =>
          valueLine(vPos(v, true), gridColor, minor)
        );
    });
  pre.push(tagged("minorGridlines", minor));
  pre.push(tagged("majorGridlines", grid));
  if (sScale && showSecondValues) {
    sScale.ticks.forEach((t, i) => {
      if (offScale(sScale, t)) return;
      secondValueText.push(
        horizontal
          ? svgText(vPos(t, true), labelY(secondValueAt), secondaryLabels[i], {
              size: LABEL_SIZE,
              fill: secondValueFormat?.text ?? theme.mutedText,
              anchor: "middle",
              family,
            })
          : svgText(labelX(secondValueAt), vPos(t, true), secondaryLabels[i], {
              size: LABEL_SIZE,
              fill: secondValueFormat?.text ?? theme.mutedText,
              anchor: anchorOf(secondValueAt),
              baseline: "central",
              family,
            })
      );
    });
  }

  // Axis lines: the category axis crosses at zero, unless set elsewhere;
  // the value axis has a line where it crosses within the plot.
  const base = vPos(baseline());
  const axisColor = lineColor(o.formats?.categoryAxis?.line, theme.axisLine);
  if (!hideCat) {
    catText.push(
      horizontal
        ? line(base, plot.y, base, plot.y + plot.height, axisColor)
        : line(plot.x, base, plot.x + plot.width, base, axisColor)
    );
  }
  const valueAxisLine = (
    axis: ValueAxis,
    into: string[],
    own: string | null | undefined
  ) => {
    if (!crossesInside(axis)) return;
    const color = lineColor(own, theme.axisLine);
    const at = axisFraction(axis.scale, crossingValue(axis));
    const x = plot.x + at * plot.width;
    const y = plot.y + plot.height - at * plot.height;
    into.push(
      horizontal
        ? line(plot.x, y, plot.x + plot.width, y, color)
        : line(x, plot.y, x, plot.y + plot.height, color)
    );
  };
  if (!o.hideValueAxis)
    valueAxisLine(catAxis, valueText, o.formats?.valueAxis?.line);
  if (sScale && !o.hideSecondaryValueAxis)
    valueAxisLine(secondAxis, secondValueText, secondValueFormat?.line);

  // Category labels
  const labelStep = (cats: CategoryScale, labels: { text: string }[]) => {
    const needed = widestText(
      labels.map((l) => l.text),
      LABEL_SIZE,
      0
    );
    return horizontal
      ? Math.max(1, Math.ceil((LABEL_SIZE + 2) / Math.max(1, cats.band)))
      : Math.max(
          1,
          Math.ceil(Math.min(needed, 80) / Math.max(1, cats.band - 2))
        );
  };
  const categoryText = (
    cats: CategoryScale,
    labels: { slot: number; text: string }[],
    at: LabelPlace,
    into: string[],
    dated: boolean,
    interval: number | undefined,
    fill = catFill,
    room = leftLabelW
  ) => {
    const maxLabel = horizontal ? room : cats.band - 2;
    const own = Math.round(interval ?? 0);
    let every = own >= 1 ? own : labelStep(cats, labels);
    if (dated) every = 1;
    for (let i = 0; i < labels.length; i += every) {
      const wideEnough = dated ? Infinity : maxLabel * every;
      const label = truncateText(
        labels[i].text,
        horizontal ? maxLabel : Math.max(wideEnough, 20),
        LABEL_SIZE
      );
      const p = cats.slotCoord(labels[i].slot);
      into.push(
        horizontal
          ? svgText(labelX(at), p, label, {
              size: LABEL_SIZE,
              fill,
              anchor: anchorOf(at),
              baseline: "central",
              family,
            })
          : svgText(p, labelY(at), label, {
              size: LABEL_SIZE,
              fill,
              anchor: "middle",
              family,
            })
      );
    }
  };
  const numbered = (labels: string[], size: number) =>
    Array.from({ length: size }, (_, i) => ({
      slot: i,
      text: labels[i] ?? "",
    }));
  if (count > 0 && catLabelsShown)
    categoryText(
      primaryCats,
      o.dates ? dateLabels(maxDates()) : numbered(o.labels, count),
      catAt,
      catText,
      !!o.dates,
      o.categoryAxis?.labelInterval
    );
  const secondText: string[] = [];
  if (second) {
    const at = vPos(baseline(true), true);
    const own = secondaryFormat(o.formats, "CategoryAxis");
    const color = lineColor(own?.line, theme.axisLine);
    secondText.push(
      horizontal
        ? line(at, plot.y, at, plot.y + plot.height, color)
        : line(plot.x, at, plot.x + plot.width, at, color)
    );
    if (showSecondCats)
      categoryText(
        secondaryCats,
        second.dates
          ? dateLabels(maxDates(second), second)
          : numbered(second.labels, second.labels.length),
        secondCatAt,
        secondText,
        !!second.dates,
        second.labelInterval,
        own?.text ?? theme.mutedText,
        secondCatLabelW
      );
  }
  post.push(tagged("valueAxis", valueText));
  post.push(tagged("secondaryValueAxis", secondValueText));
  post.push(tagged("categoryAxis", catText));
  post.push(tagged("secondaryCategoryAxis", secondText));
  /** The title of a horizontal axis across from the usual one. */
  const topTitle = (
    key: "secondaryCategoryAxisTitle" | "secondaryValueAxisTitle",
    text: string
  ) =>
    post.push(
      tagged(key, [
        svgText(
          plot.x + plot.width / 2,
          swapY ? area.y + area.height - 3 : area.y + AXIS_TITLE_SIZE,
          truncateText(text, plot.width, AXIS_TITLE_SIZE),
          {
            size: AXIS_TITLE_SIZE,
            fill: o.formats?.[key]?.text ?? theme.mutedText,
            anchor: "middle",
            weight: "600",
            family,
          }
        ),
      ])
    );
  if (horizontal && secTitle) topTitle("secondaryValueAxisTitle", secTitle);
  if (!horizontal && secondCatTitle)
    topTitle("secondaryCategoryAxisTitle", secondCatTitle);

  pushAxisTitles(
    post,
    area,
    plot,
    theme,
    leftTitle,
    bottomTitle,
    horizontal ? secondCatTitle : secTitle,
    o.formats,
    horizontal,
    { x: swapX, y: swapY }
  );

  return {
    plot,
    count,
    ...primaryCats,
    secondaryCategories: secondaryCats,
    horizontal,
    vPos,
    baseline,
    point,
    pre,
    post,
  };
}

export type XYFrame = {
  plot: Rect;
  xPos: (x: number) => number;
  yPos: (y: number) => number;
  pre: string[];
  post: string[];
};

/** Scatter / bubble frame: value axes on both sides. */
export function layoutXYFrame(
  area: Rect,
  theme: ChartTheme,
  o: {
    x: ValueAxis;
    y: ValueAxis;
    xTitle?: string;
    yTitle?: string;
    gridlines?: boolean;
    style?: ChartStyleSpec;
    /** Hide the X (horizontal) / Y (vertical) value axis. */
    hideXAxis?: boolean;
    hideYAxis?: boolean;
    /** Vertical gridlines at the X ticks. */
    xGridlines?: boolean;
    minorGridlines?: boolean;
    minorXGridlines?: boolean;
    formats?: ChartFormats;
  } & OverPlot
): XYFrame {
  const family = theme.fontFamily;
  const yLabels = o.y.scale.ticks.map((t) => o.y.format(t));
  const xLabels = o.x.scale.ticks.map((t) => o.x.format(t));
  const showY = !o.hideYAxis && o.y.labels !== "none";
  const showX = !o.hideXAxis && o.x.labels !== "none";
  const yLabelW = showY ? widestText(yLabels, LABEL_SIZE, 8) : 0;
  const leftTitle = o.yTitle?.trim() || "";
  const bottomTitle = o.xTitle?.trim() || "";
  const leftTitleW = leftTitle ? AXIS_TITLE_SIZE + 8 : 0;
  const bottomTitleH = bottomTitle ? AXIS_TITLE_SIZE + 8 : 0;
  const yAt = labelPlace(o.x, o.y.labels);
  const xAt = labelPlace(o.y, o.x.labels);
  const swapX = yAt.far;
  const swapY = xAt.far;
  const otherW = Math.max(yLabelW / 2, 6);
  const labelW =
    leftTitleW + labelRoom(yLabelW + 6, yAt, area.width - leftTitleW - otherW);
  const labelH =
    bottomTitleH +
    labelRoom(showX ? LABEL_SIZE + 8 : 6, xAt, area.height - bottomTitleH - 6);
  const plot: Rect = {
    x: area.x + (swapX ? otherW : labelW),
    y: area.y + (swapY ? labelH : 6),
    width: 0,
    height: 0,
  };
  plot.width = Math.max(
    10,
    area.x + area.width - (swapX ? labelW : otherW) - plot.x
  );
  plot.height = Math.max(
    10,
    area.y + area.height - (swapY ? 6 : labelH) - plot.y
  );
  if (o.plot) Object.assign(plot, o.plot);
  const xs = o.x.scale;
  const ys = o.y.scale;
  const xPos = (x: number) => plot.x + axisFraction(xs, x) * plot.width;
  const yPos = (y: number) =>
    plot.y + plot.height - axisFraction(ys, y) * plot.height;
  const pre: string[] = [];
  const post: string[] = [];
  if (!o.over) pre.push(plotAreaRect(plot, o.style, o.formats));
  const dash = o.style?.gridDash ? ' stroke-dasharray="3 3"' : "";
  const gridColor = lineColor(o.formats?.majorGridlines?.line, theme.gridline);
  const grid: string[] = [];
  const minor: string[] = [];
  const yText: string[] = [];
  const xText: string[] = [];
  const yFill = axisText(theme, o.formats, "valueAxis");
  const xFill = axisText(theme, o.formats, "categoryAxis");
  ys.ticks.forEach((t, i) => {
    if (offScale(ys, t)) return;
    const p = yPos(t);
    if (o.gridlines !== false)
      grid.push(line(plot.x, p, plot.x + plot.width, p, gridColor, 1, dash));
    if (o.minorGridlines) {
      minorTicks(ys, i).forEach((v) => {
        const m = yPos(v);
        minor.push(line(plot.x, m, plot.x + plot.width, m, gridColor, 1, dash));
      });
    }
    if (!showY) return;
    yText.push(
      svgText(plot.x + yAt.at * plot.width + (swapX ? 5 : -5), p, yLabels[i], {
        size: LABEL_SIZE,
        fill: yFill,
        anchor: swapX ? "start" : "end",
        baseline: "central",
        family,
      })
    );
  });
  const xLabelY =
    plot.y + (1 - xAt.at) * plot.height + (swapY ? -5 : LABEL_SIZE + 4);
  xs.ticks.forEach((t, i) => {
    if (offScale(xs, t)) return;
    const p = xPos(t);
    if (o.xGridlines)
      grid.push(line(p, plot.y, p, plot.y + plot.height, gridColor, 1, dash));
    if (o.minorXGridlines) {
      minorTicks(xs, i).forEach((v) => {
        const m = xPos(v);
        minor.push(
          line(m, plot.y, m, plot.y + plot.height, gridColor, 1, dash)
        );
      });
    }
    if (!showX) return;
    xText.push(
      svgText(p, xLabelY, xLabels[i], {
        size: LABEL_SIZE,
        fill: xFill,
        anchor: "middle",
        family,
      })
    );
  });
  pre.push(tagged("minorGridlines", minor));
  pre.push(tagged("majorGridlines", grid));
  const base = yPos(crossingValue(o.y));
  if (!o.hideXAxis)
    xText.push(
      line(
        plot.x,
        base,
        plot.x + plot.width,
        base,
        lineColor(o.formats?.categoryAxis?.line, theme.axisLine)
      )
    );
  if (!o.hideYAxis && crossesInside(o.x)) {
    const at = xPos(crossingValue(o.x));
    const color = lineColor(o.formats?.valueAxis?.line, theme.axisLine);
    yText.push(line(at, plot.y, at, plot.y + plot.height, color));
  }
  post.push(tagged("valueAxis", yText));
  post.push(tagged("categoryAxis", xText));
  pushAxisTitles(
    post,
    area,
    plot,
    theme,
    leftTitle,
    bottomTitle,
    "",
    o.formats,
    false,
    { x: swapX, y: swapY }
  );
  return { plot, xPos, yPos, pre, post };
}
