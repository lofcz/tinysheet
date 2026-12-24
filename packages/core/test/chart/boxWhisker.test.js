import { makeContext, input } from "../formula/helpers";
import {
  computeBoxStatistics,
  getChartRanges,
  insertChart,
  renderChartToSvg,
  setChartSource,
  setChartType,
} from "../../src";

describe("the statistics of a box", () => {
  it("has the quartiles of Excel", () => {
    // the examples of QUARTILE.EXC and QUARTILE.INC in Excel's help
    const exc = [6, 7, 15, 36, 39, 40, 41, 42, 43, 47, 49];
    expect(computeBoxStatistics(exc)).toMatchObject({ q1: 15, q3: 43 });
    const inc = [1, 2, 4, 7, 8, 9, 10, 12];
    expect(computeBoxStatistics(inc, "inclusive")).toMatchObject({
      q1: 3.5,
      median: 7.5,
      q3: 9.25,
      low: 1,
      high: 12,
    });
  });

  it("tells outliers, which are no part of the whiskers", () => {
    const box = computeBoxStatistics([null, 10, 100, 11, 12, 13, 14, 15, -50]);
    // quartiles 10.25 and 14.75: from 3.5 to 21.5 is no outlier
    expect(box).toMatchObject({
      q1: 10.25,
      median: 12.5,
      q3: 14.75,
      low: 10,
      high: 15,
      outliers: [-50, 100],
      inner: [10, 11, 12, 13, 14, 15],
      mean: 125 / 8,
    });
  });

  it("is there for one value, not for none", () => {
    expect(computeBoxStatistics([5])).toMatchObject({
      q1: 5,
      q3: 5,
      low: 5,
      high: 5,
      outliers: [],
    });
    expect(computeBoxStatistics([null])).toBe(null);
  });
});

/** Two groups of five in two series, with an outlier in the first box. */
function setup() {
  const ctx = makeContext({ rows: 30, cols: 8 });
  const rows = [
    ["", "Before", "After"],
    ...[1, 2, 3, 4, 40].map((v) => ["a", v, v + 1]),
    ...[10, 11, 12, 13, 14].map((v) => ["b", v, v + 2]),
  ];
  rows.forEach((row, r) =>
    row.forEach((v, c) => v !== "" && input(ctx, `${"ABC"[c]}${r + 1}`, `${v}`))
  );
  const chart = insertChart(ctx, {
    type: "boxWhisker",
    range: { sheetId: "id_1", row: [0, 10], column: [0, 2] },
  });
  const live = () =>
    ctx.luckysheetfile[0].charts.find((c) => c.id === chart.id);
  const svg = () => renderChartToSvg(ctx, live());
  const count = (tag, text = svg()) =>
    (text.match(new RegExp(`<${tag}\\b`, "g")) ?? []).length;
  /** What is drawn for a series. */
  const series = (i) =>
    new RegExp(`data-chart-el="series:${i}">(.*?)</g>`, "s").exec(svg())[1];
  return { ctx, chart, live, svg, count, series };
}

describe("box-and-whisker charts", () => {
  it("draw a box for every category of a series", () => {
    const { count, series, svg, live } = setup();
    expect(live().series).toHaveLength(2);
    expect(live().legend).toBe("top");
    expect(count("rect", series(0))).toBe(2);
    expect(count("rect", series(1))).toBe(2);
    // every category once on the axis
    expect(svg().match(/>a</g)).toHaveLength(1);
    expect(svg().match(/>Before</g)).toHaveLength(1);
  });

  it("show what the series options say", () => {
    const { live, count, series } = setup();
    // quartiles 1.5 and 22: 40 is no outlier without the median, it is with it
    expect(count("circle", series(0))).toBe(0);
    expect(count("path", series(0))).toBe(2);
    expect(count("polyline", series(0))).toBe(0);
    live().series[0].box = {
      quartileMethod: "inclusive",
      meanLine: true,
      meanMarker: false,
    };
    expect(count("circle", series(0))).toBe(1);
    expect(count("path", series(0))).toBe(0);
    expect(count("polyline", series(0))).toBe(1);
    live().series[0].box = {
      quartileMethod: "inclusive",
      outliers: false,
      innerPoints: true,
    };
    expect(count("circle", series(0))).toBe(9);
  });

  it("label the box, the whiskers and the mean", () => {
    const { live, svg } = setup();
    live().series.pop();
    live().dataLabels = true;
    live().dataLabelOptions = { numberFormat: "0.00" };
    ["10.50", "12.00", "13.50", "14.00", "1.50", "22.00"].forEach((text) =>
      expect(svg()).toContain(`>${text}<`)
    );
  });

  it("keep their options with other data, and draw without categories", () => {
    const { ctx, chart, live, series, count } = setup();
    live().series[0].box = { meanLine: true };
    setChartSource(ctx, chart.id, {
      sheetId: "id_1",
      row: [0, 10],
      column: [1, 2],
    });
    expect(live().series[0].box).toEqual({ meanLine: true });
    expect(live().series[0].categories).toBe(undefined);
    expect(count("rect", series(0))).toBe(1);
    setChartType(ctx, chart.id, "column", "stacked");
    setChartType(ctx, chart.id, "boxWhisker");
    expect(live().grouping).toBe(undefined);
    expect(getChartRanges(live())).toHaveLength(4);
  });
});
