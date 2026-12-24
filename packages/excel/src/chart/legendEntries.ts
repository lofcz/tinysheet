/**
 * Deleted legend entries (c:legendEntry with c:delete). An entry has no name
 * but a number: Excel counts the series by type (area, bar, line) and axis,
 * bars of a bar chart backwards, then the trendlines; a legend of points
 * counts these. (LibreOffice reads and writes the numbers the same way:
 * oox LegendConverter::legendEntriesFormatting.)
 */
import type { Chart, ChartSeries, ChartTrendline } from "@lofcz/tinysheet-core";
import { child, children, val, XmlNode } from "./xml";

type LegendChart = Pick<
  Chart,
  "type" | "series" | "varyColors" | "hiddenLegendPoints"
>;

const listsPoints = ({ type, varyColors, series }: LegendChart) =>
  type === "pie" ||
  type === "doughnut" ||
  (!!varyColors &&
    series.length === 1 &&
    (type === "column" || type === "bar"));

/** The series and trendlines in the order their entries are counted. */
function entries(chart: LegendChart): (ChartSeries | ChartTrendline)[] {
  const layer = (s: ChartSeries) =>
    chart.type === "combo"
      ? ["area", "column", "bar", "line"].indexOf(s.type ?? "column")
      : 0;
  const listed = chart.series.filter((s) => !s.filtered);
  const series = listed.slice().sort(
    (a, b) =>
      layer(a) - layer(b) ||
      Number(!!a.secondary) - Number(!!b.secondary) ||
      // horizontal bars are counted backwards
      (a.type === "bar" ? listed.indexOf(b) - listed.indexOf(a) : 0)
  );
  if (chart.type === "bar") series.reverse();
  return [...series, ...listed.flatMap((s) => s.trendlines ?? [])];
}

export function legendEntriesXml(chart: LegendChart): string {
  const hidden = listsPoints(chart)
    ? (chart.hiddenLegendPoints ?? [])
    : entries(chart).flatMap((e, i) => (e.legendHidden ? [i] : []));
  return hidden
    .map(
      (i) =>
        `<c:legendEntry><c:idx val="${i}"/><c:delete val="1"/></c:legendEntry>`
    )
    .join("");
}

/** Marks what the legend of a file does not list. */
export function readLegendEntries(
  chart: LegendChart,
  legend: XmlNode | undefined
) {
  const deleted = children(legend, "legendEntry")
    .filter((e) => {
      const node = child(e, "delete");
      return node && node.attrs.val !== "0" && node.attrs.val !== "false";
    })
    .map((e) => Number(val(e, "idx")))
    .filter((i) => Number.isInteger(i) && i >= 0);
  if (!deleted.length) return;
  if (listsPoints(chart)) {
    chart.hiddenLegendPoints = Array.from(new Set(deleted)).sort(
      (a, b) => a - b
    );
    return;
  }
  const all = entries(chart);
  deleted.forEach((i) => {
    if (all[i]) all[i].legendHidden = true;
  });
}
