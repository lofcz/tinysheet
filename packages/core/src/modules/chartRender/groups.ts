/**
 * Chart groups: the series of one type on one axis (c:barChart, c:lineChart,
 * c:areaChart). Each is stacked or not for itself.
 */
import type {
  ChartGroupKey,
  ChartRenderModel,
  ChartRenderSeries,
} from "./types";

export function chartGroupKey(
  kind: "column" | "bar" | "line" | "area",
  secondary: boolean
): ChartGroupKey {
  const type = kind === "bar" ? "column" : kind;
  if (!secondary) return type;
  return (
    {
      column: "secondaryColumn",
      line: "secondaryLine",
      area: "secondaryArea",
    } as const
  )[type];
}

/** Whether a series is on the secondary axes. */
export function onSecondary(model: ChartRenderModel, s: ChartRenderSeries) {
  return (
    !!s.secondary &&
    ["combo", "column", "bar", "line", "area"].includes(model.type)
  );
}

/** A scatter series over the categories of a combination. */
export const isScattered = (model: ChartRenderModel, s: ChartRenderSeries) =>
  model.type === "combo" && s.type === "line" && !!s.xValues;
