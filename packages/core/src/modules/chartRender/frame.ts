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
import type {
  ChartCategoryAxisOptions,
  ChartFormats,
  ChartStyleSpec,
  ChartTheme,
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
};

/** The place on an axis where the other one crosses it. */
function crossingOf(options: ChartValueAxisOptions | undefined) {
  if (options?.crosses === "min") return { crossing: -Infinity };
  if (options?.crosses === "max") return { crossing: Infinity };
  const at = options?.crossesAt;
  return at != null && Number.isFinite(at) ? { crossing: at } : {};
}

function crossingValue({ scale, crossing }: ValueAxis) {
  return Math.min(scale.max, Math.max(scale.min, crossing ?? 0));
}

/**
 * Whether the labels of the crossing axis stand at the top or right edge.
 * They keep to the axis' low end, unless the axis crosses at its high end.
 */
function crossesHigh({ scale, crossing }: ValueAxis) {
  return (
    (crossing != null && crossing >= scale.max) !== (scale.reversed === true)
  );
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
    const x = swap.x ? leftX : rightX;
    const y = plot.y + plot.height / 2;
    out.push(
      svgText(x, y, truncateText(rightTitle, plot.height, AXIS_TITLE_SIZE), {
        size: AXIS_TITLE_SIZE,
        fill: theme.mutedText,
        anchor: "middle",
        baseline: "central",
        weight: "600",
        rotate: 90,
        family,
      })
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

export type CategoryFrame = {
  plot: Rect;
  count: number;
  /** Size of one category band along the category axis. */
  band: number;
  horizontal: boolean;
  /**
   * Start of band `i` (bar charts list the first category at the bottom, in
   * reverse order at the top).
   */
  bandStart: (i: number) => number;
  /** Pixel of a (fractional, 0-based) category position's centre. */
  catCoord: (i: number) => number;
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
  categoryTitle?: string;
  valueTitle?: string;
  secondaryTitle?: string;
  gridlines?: boolean;
  style?: ChartStyleSpec;
  /** Hide the value axis labels (funnel-like charts). */
  hideValueAxis?: boolean;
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
};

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
  const valueLabelW = o.hideValueAxis
    ? 0
    : widestText(valueLabels, LABEL_SIZE, 8);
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

  const reversed = !!o.categoryAxis?.reversed;
  const edge = !!o.edgeToEdge && count > 1;
  // the category axis from 0 to 1; crossing at a category is on its tick,
  // or before its band when the axis crosses between the categories
  const catSteps = Math.max(1, edge ? count - 1 : count);
  const { crossing } = crossingOf(o.categoryAxis);
  const catAxis: ValueAxis = {
    scale: { min: 0, max: 1, step: 1, ticks: [], reversed },
    format: String,
    ...(crossing != null ? { crossing: (crossing - 1) / catSteps } : {}),
  };
  // sides that change places: value labels to the right (or top of bar
  // charts), category labels to the top (or right of bar charts)
  const valueSwap = crossesHigh(catAxis);
  const catSwap = crossesHigh(o.primary);
  const swapX = horizontal ? catSwap : valueSwap;
  const swapY = horizontal ? valueSwap : catSwap && !o.bottomReserve;

  const hideCat = !!o.hideCategoryAxis;
  const catLabelsShown = !hideCat && !o.bottomReserve;
  let leftLabelW: number;
  if (horizontal) {
    const maxCat = widestText(o.labels, LABEL_SIZE, 8);
    leftLabelW = hideCat ? 0 : Math.min(maxCat, area.width * 0.3);
  } else {
    leftLabelW = valueLabelW;
  }
  const leftTitleW = leftTitle ? AXIS_TITLE_SIZE + 8 : 0;
  const rightTitleW = secTitle ? AXIS_TITLE_SIZE + 8 : 0;
  const bottomTitleH = bottomTitle ? AXIS_TITLE_SIZE + 8 : 0;
  let bottomLabelH = LABEL_SIZE + 8;
  if (o.bottomReserve) bottomLabelH = o.bottomReserve;
  else if (!horizontal && hideCat) bottomLabelH = 6;
  else if (horizontal && o.hideValueAxis) bottomLabelH = 6;

  const labelSide = leftTitleW + leftLabelW + 6;
  let otherSide = horizontal ? valueLabelW / 2 : 6;
  if (sScale) otherSide = secondaryLabelW + 8 + rightTitleW;
  const [leftPad, rightPad] = swapX
    ? [otherSide, labelSide]
    : [labelSide, otherSide];
  const labelH = bottomTitleH + bottomLabelH;
  const [topPad, bottomPad] = swapY ? [labelH, 6] : [6, labelH];
  const plot: Rect = {
    x: Math.max(area.x + leftPad, area.x + (o.minLeft ?? 0)),
    y: area.y + topPad,
    width: 0,
    height: 0,
  };
  plot.width = Math.max(10, area.x + area.width - rightPad - plot.x);
  plot.height = Math.max(10, area.y + area.height - bottomPad - plot.y);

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
  const wide = edge && !!o.wideBands;
  const band = catSpan / Math.max(1, wide ? count - 1 : count);
  /** The place of category `i` counted from the left or bottom. */
  const place = (i: number) => (reversed ? count - 1 - i : i);
  const bandStart = (i: number) => {
    const at = place(i) - (wide ? 0.5 : 0);
    return horizontal
      ? plot.y + plot.height - (at + 1) * band
      : plot.x + at * band;
  };
  const catCoord = (i: number) => {
    if (edge && !wide)
      return horizontal
        ? plot.y + plot.height - (place(i) * plot.height) / (count - 1)
        : plot.x + (place(i) * plot.width) / (count - 1);
    if (!o.edgeToEdge || count > 1) return bandStart(i) + band / 2;
    return plot.x + plot.width / 2;
  };
  const point = (cat: number, val: number): [number, number] =>
    horizontal ? [val, cat] : [cat, val];

  const pre: string[] = [];
  const post: string[] = [];
  pre.push(plotAreaRect(plot, o.style, o.formats));
  const dash = o.style?.gridDash ? ' stroke-dasharray="3 3"' : "";
  const gridColor = o.formats?.majorGridlines?.line ?? theme.gridline;
  const grid: string[] = [];
  const minor: string[] = [];
  const valueText: string[] = [];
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
  const sideX = (right: boolean) =>
    right ? plot.x + plot.width + 5 : plot.x - 5;
  pScale.ticks.forEach((t, i) => {
    if (offScale(pScale, t)) return;
    const p = vPos(t);
    const labelY = swapY ? plot.y - 5 : plot.y + plot.height + LABEL_SIZE + 4;
    if (o.gridlines !== false) valueLine(p, gridColor, grid);
    if (o.minorGridlines) {
      minorTicks(pScale, i).forEach((v) =>
        valueLine(vPos(v), gridColor, minor)
      );
    }
    if (o.hideValueAxis) return;
    valueText.push(
      horizontal
        ? svgText(p, labelY, valueLabels[i], {
            size: LABEL_SIZE,
            fill: valueFill,
            anchor: "middle",
            family,
          })
        : svgText(sideX(swapX), p, valueLabels[i], {
            size: LABEL_SIZE,
            fill: valueFill,
            anchor: swapX ? "start" : "end",
            baseline: "central",
            family,
          })
    );
  });
  if (o.categoryGridlines || o.minorCategoryGridlines) {
    // the category axis' ticks: between the categories or on them
    const steps = edge && o.categoryAxis?.crossBetween ? count - 1 : count;
    const step = catSpan / Math.max(1, steps);
    for (let i = 0; i <= steps; i += 1) {
      const p = (reversed ? steps - i : i) * step;
      const at = horizontal ? plot.y + plot.height - p : plot.x + p;
      const half = horizontal !== reversed ? -step / 2 : step / 2;
      const major = (edge: number) =>
        horizontal
          ? line(plot.x, edge, plot.x + plot.width, edge, gridColor, 1, dash)
          : line(edge, plot.y, edge, plot.y + plot.height, gridColor, 1, dash);
      if (o.categoryGridlines && i > 0) grid.push(major(at));
      if (o.minorCategoryGridlines && i < steps) minor.push(major(at + half));
    }
  }
  pre.push(tagged("minorGridlines", minor));
  pre.push(tagged("majorGridlines", grid));
  if (sScale) {
    sScale.ticks.forEach((t, i) => {
      if (offScale(sScale, t)) return;
      valueText.push(
        svgText(sideX(!swapX), vPos(t, true), secondaryLabels[i], {
          size: LABEL_SIZE,
          fill: valueFill,
          anchor: swapX ? "end" : "start",
          baseline: "central",
          family,
        })
      );
    });
  }

  // Axis lines: the category axis crosses at zero, unless set elsewhere;
  // the value axis has a line where it crosses within the plot.
  const base = vPos(baseline());
  const axisColor = o.formats?.categoryAxis?.line ?? theme.axisLine;
  if (!hideCat) {
    catText.push(
      horizontal
        ? line(base, plot.y, base, plot.y + plot.height, axisColor)
        : line(plot.x, base, plot.x + plot.width, base, axisColor)
    );
  }
  if (!o.hideValueAxis && crossesInside(catAxis)) {
    const at = axisFraction(catAxis.scale, crossingValue(catAxis));
    const color = o.formats?.valueAxis?.line ?? theme.axisLine;
    const x = plot.x + at * plot.width;
    const y = plot.y + plot.height - at * plot.height;
    valueText.push(
      horizontal
        ? line(plot.x, y, plot.x + plot.width, y, color)
        : line(x, plot.y, x, plot.y + plot.height, color)
    );
  }

  // Category labels
  const belowPlot = plot.y + plot.height + LABEL_SIZE + 4;
  if (count > 0 && catLabelsShown) {
    const maxLabel = horizontal ? leftLabelW : band - 2;
    const needed = widestText(o.labels, LABEL_SIZE, 0);
    const every = horizontal
      ? Math.max(1, Math.ceil((LABEL_SIZE + 2) / Math.max(1, band)))
      : Math.max(1, Math.ceil(Math.min(needed, 80) / Math.max(1, band - 2)));
    for (let i = 0; i < count; i += every) {
      const label = truncateText(
        o.labels[i] ?? "",
        horizontal ? maxLabel : Math.max(maxLabel * every, 20),
        LABEL_SIZE
      );
      if (horizontal) {
        catText.push(
          svgText(sideX(swapX), catCoord(i), label, {
            size: LABEL_SIZE,
            fill: catFill,
            anchor: swapX ? "start" : "end",
            baseline: "central",
            family,
          })
        );
      } else {
        catText.push(
          svgText(catCoord(i), swapY ? plot.y - 5 : belowPlot, label, {
            size: LABEL_SIZE,
            fill: catFill,
            anchor: "middle",
            family,
          })
        );
      }
    }
  }
  post.push(tagged("valueAxis", valueText));
  post.push(tagged("categoryAxis", catText));

  pushAxisTitles(
    post,
    area,
    plot,
    theme,
    leftTitle,
    bottomTitle,
    secTitle,
    o.formats,
    horizontal,
    { x: swapX, y: swapY }
  );

  return {
    plot,
    count,
    band,
    horizontal,
    bandStart,
    catCoord,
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
  }
): XYFrame {
  const family = theme.fontFamily;
  const yLabels = o.y.scale.ticks.map((t) => o.y.format(t));
  const xLabels = o.x.scale.ticks.map((t) => o.x.format(t));
  const yLabelW = o.hideYAxis ? 0 : widestText(yLabels, LABEL_SIZE, 8);
  const leftTitle = o.yTitle?.trim() || "";
  const bottomTitle = o.xTitle?.trim() || "";
  const leftTitleW = leftTitle ? AXIS_TITLE_SIZE + 8 : 0;
  const bottomTitleH = bottomTitle ? AXIS_TITLE_SIZE + 8 : 0;
  const swapX = crossesHigh(o.x);
  const swapY = crossesHigh(o.y);
  const labelW = leftTitleW + yLabelW + 6;
  const otherW = Math.max(yLabelW / 2, 6);
  const labelH = bottomTitleH + (o.hideXAxis ? 6 : LABEL_SIZE + 8);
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
  const xs = o.x.scale;
  const ys = o.y.scale;
  const xPos = (x: number) => plot.x + axisFraction(xs, x) * plot.width;
  const yPos = (y: number) =>
    plot.y + plot.height - axisFraction(ys, y) * plot.height;
  const pre: string[] = [];
  const post: string[] = [];
  pre.push(plotAreaRect(plot, o.style, o.formats));
  const dash = o.style?.gridDash ? ' stroke-dasharray="3 3"' : "";
  const gridColor = o.formats?.majorGridlines?.line ?? theme.gridline;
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
    if (o.hideYAxis) return;
    yText.push(
      svgText(swapX ? plot.x + plot.width + 5 : plot.x - 5, p, yLabels[i], {
        size: LABEL_SIZE,
        fill: yFill,
        anchor: swapX ? "start" : "end",
        baseline: "central",
        family,
      })
    );
  });
  const xLabelY = swapY ? plot.y - 5 : plot.y + plot.height + LABEL_SIZE + 4;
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
    if (o.hideXAxis) return;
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
        o.formats?.categoryAxis?.line ?? theme.axisLine
      )
    );
  if (!o.hideYAxis && crossesInside(o.x)) {
    const at = xPos(crossingValue(o.x));
    const color = o.formats?.valueAxis?.line ?? theme.axisLine;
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
