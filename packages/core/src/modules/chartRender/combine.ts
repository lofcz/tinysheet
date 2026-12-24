/**
 * Combinations whose groups do not share one pair of axes: horizontal bars
 * with other types, whose axes run the other way, and scatter series with an
 * X axis of their own. They are drawn as two charts over one plot area.
 */
import { isScattered, onSecondary } from "./groups";
import type {
  ChartFormats,
  ChartGroupKey,
  ChartRenderModel,
  ChartRenderSeries,
  ChartType,
  ChartValueAxisOptions,
} from "./types";

type Part = {
  model: ChartRenderModel;
  /** Drawn with the axes of the secondary group. */
  secondary: boolean;
};

/** Labels at an end of the other axis, whatever values there are. */
export const LABELS_AT = { min: "low", max: "high" } as const;

export type Combination = {
  base: Part;
  over?: Part & {
    xy: boolean;
    /** The X values are on the value axis of the bars below. */
    sharedX?: boolean;
    /**
     * The Y values are on the value axis of the chart below, or among the
     * categories of its bars: 1 is the first.
     */
    sharedY?: "value" | "category";
  };
};

/** Whether the primary axes stand at the right and at the top of the plot. */
function primarySides(
  model: Pick<ChartRenderModel, "categoryAxisOptions" | "valueAxis">,
  lying: boolean
) {
  const end = (o: ChartValueAxisOptions | undefined) =>
    (o?.crosses === "max") !== !!o?.reversed;
  // an axis stands where it crosses the other one
  const byCategories = end(model.categoryAxisOptions);
  const byValues = end(model.valueAxis);
  return lying
    ? { right: byValues, top: byCategories }
    : { right: byCategories, top: byValues };
}

/**
 * Where the secondary axes stand when their options do not say: across from
 * the primary ones. `lying`: the primary axes are those of horizontal bars;
 * `across`: the secondary ones are.
 */
export function secondaryCrossings(
  o: { lying: boolean; across: boolean },
  model: Pick<
    ChartRenderModel,
    | "categoryAxisOptions"
    | "valueAxis"
    | "secondaryCategoryAxis"
    | "secondaryValueAxis"
  >
) {
  const primary = model.categoryAxisOptions;
  // axes that run the other way have a direction of their own
  const alike = o.lying === o.across;
  const reversed =
    model.secondaryCategoryAxis?.reversed ?? (alike && !!primary?.reversed);
  const taken = primarySides(model, o.lying);
  const [byCategory, byValue] = o.across
    ? [!taken.top, !taken.right]
    : [!taken.right, !taken.top];
  const at = (end: boolean) => (end ? ("max" as const) : ("min" as const));
  return {
    reversed,
    /** Where the value axis stands on the category axis. */
    onCategories: alike
      ? at(primary?.crosses !== "max")
      : at(byCategory !== reversed),
    /** Where the category axis, or its labels, stand on the value axis. */
    onValues: at(byValue !== !!model.secondaryValueAxis?.reversed),
  };
}

/** Series with the axes of one group, as a chart of its own. */
function axisGroup(
  model: ChartRenderModel,
  series: ChartRenderSeries[],
  type: ChartType,
  secondary: boolean,
  /** The primary axes run the same way as those of this group. */
  alike = true
): ChartRenderModel {
  const alone = {
    type,
    series: series.map((s) => ({ ...s, secondary: false })),
    secondaryValueAxis: undefined,
    secondaryCategoryAxis: undefined,
    secondaryCategories: undefined,
    secondaryCategoryDates: undefined,
    secondaryValueAxisTitle: undefined,
    dataTable: undefined,
    // (that is for a chart with a single series)
    varyColors: false,
    secondaryGridlines: undefined,
    secondaryMinorGridlines: undefined,
    hideSecondaryValueAxis: undefined,
  };
  // points of a combination are joined unless their series says else
  if (type === "scatter") Object.assign(alone, { scatterLines: true });
  if (!secondary) return { ...model, ...alone };
  const xy = type === "scatter";
  const shown = model.secondaryCategoryAxis?.visible;
  const across = model.secondaryCategoryAxis ?? {};
  const primary = model.categoryAxisOptions;
  const lying = type === "bar";
  const usual = secondaryCrossings(
    { lying: lying === alike, across: lying },
    model
  );
  const values = model.secondaryValueAxis ?? {};
  const placed = values.crosses != null || values.crossesAt != null;
  const formats: ChartFormats = {
    ...model.formats,
    valueAxis: model.formats?.secondaryValueAxis ?? model.formats?.valueAxis,
    categoryAxis:
      model.formats?.secondaryCategoryAxis ?? model.formats?.categoryAxis,
    valueAxisTitle: model.formats?.secondaryValueAxisTitle,
    categoryAxisTitle: model.formats?.secondaryCategoryAxisTitle,
  };
  const groupings = Object.fromEntries(
    (["Column", "Line", "Area"] as const).flatMap((kind) => {
      const own = model.groupings?.[`secondary${kind}`];
      return own ? [[kind.toLowerCase() as ChartGroupKey, own]] : [];
    })
  );
  return {
    ...model,
    ...alone,
    formats,
    groupings,
    categories: (shown && model.secondaryCategories) || model.categories,
    categoryDates: shown ? model.secondaryCategoryDates : model.categoryDates,
    valueAxis: {
      ...values,
      ...(xy && !placed ? { crosses: usual.onValues } : {}),
    },
    categoryAxisScale: model.secondaryCategoryAxisScale,
    categoryAxisOptions: {
      ...(shown ? {} : { date: primary?.date }),
      ...across,
      reversed: usual.reversed,
      crossBetween:
        across.crossBetween ?? (alike ? primary?.crossBetween : undefined),
      crosses:
        across.crosses ??
        (across.crossesAt == null ? usual.onCategories : undefined),
      labelPosition:
        across.labelPosition ??
        (xy || placed ? undefined : LABELS_AT[usual.onValues]),
    },
    axisFormats: {
      value: model.axisFormats?.secondary,
      category: model.axisFormats?.secondaryCategory,
    },
    categoryAxisTitle: shown ? across.title : undefined,
    valueAxisTitle: model.secondaryValueAxisTitle,
    hideCategoryAxis: !shown,
    hideValueAxis: model.hideSecondaryValueAxis,
    gridlines: !!model.secondaryGridlines,
    minorGridlines: model.secondaryMinorGridlines,
    categoryGridlines: shown && across.gridlines,
    minorCategoryGridlines: shown && across.minorGridlines,
    gapWidth: model.secondaryGapWidth,
    overlap: model.secondaryOverlap,
  };
}

/** The two charts of a combination; null: one with common axes. */
export function splitCombination(model: ChartRenderModel): Combination | null {
  if (model.type !== "combo") return null;
  const series = model.series.map((s, i) => ({ ...s, index: s.index ?? i }));
  const all = { ...model, series };
  const second = (s: ChartRenderSeries) => onSecondary(model, s);
  const points = (s: ChartRenderSeries) => isScattered(model, s);
  const ownX = !!model.secondaryCategoryAxis?.visible;
  const hidden = !!model.hideSecondaryValueAxis;
  const bars = series.filter((s) => s.type === "bar");
  if (!bars.length) {
    const across = series.filter(second);
    const rest = series.filter((s) => !second(s));
    if (!ownX || !rest.length || !across.length || !across.every(points))
      return null;
    return {
      base: {
        model: axisGroup(all, rest, "combo", false),
        secondary: false,
      },
      over: {
        model: axisGroup(all, across, "scatter", true),
        secondary: true,
        xy: true,
        sharedY: hidden ? "value" : undefined,
      },
    };
  }
  const rest = series.filter((s) => s.type !== "bar");
  if (!rest.length)
    return { base: { model: { ...all, type: "bar" }, secondary: false } };
  const swapped = bars.every(second);
  const base =
    bars.some(second) && !swapped
      ? { ...all, type: "bar" as const, series: bars }
      : axisGroup(all, bars, "bar", swapped, false);
  const xy = rest.every(points);
  const own = rest.some(second);
  const others = axisGroup(
    all,
    rest,
    xy ? "scatter" : "combo",
    !swapped,
    false
  );
  if (swapped || !xy)
    return {
      base: { model: base, secondary: swapped },
      over: {
        // without axes of their own their scale is not that of the bars
        model:
          swapped || own
            ? others
            : { ...others, hideValueAxis: true, hideCategoryAxis: true },
        secondary: !swapped,
        xy,
      },
    };
  return {
    base: { model: base, secondary: false },
    over: {
      model: others,
      secondary: true,
      xy,
      sharedX: !own || !ownX,
      sharedY: !own || hidden ? "category" : undefined,
    },
  };
}
