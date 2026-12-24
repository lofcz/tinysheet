/**
 * Chart groups: the series of one type on one axis (c:barChart, c:lineChart,
 * c:areaChart). Each is stacked or not for itself.
 */
import type { ChartGroupKey } from "./types";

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
