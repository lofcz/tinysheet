import {
  applyChartElement,
  insertChart,
  parseChartLiteral,
  parseChartRange,
  renderChartSvg,
  setChartDataRange,
  setChartSource,
  setChartType,
} from "../../src";

const series = (extra = {}) =>
  ["a", "b", "c", "d"].map((name, i) => ({
    name,
    color: `#00000${i + 1}`,
    values: [10, 20],
    type: i < 2 ? "column" : "line",
    ...extra[name],
  }));
const draw = (extra, each) =>
  renderChartSvg(
    {
      type: "combo",
      grouping: "stacked",
      legend: "none",
      categories: ["x", "y"],
      series: series(each),
      ...extra,
    },
    400,
    300
  );
const heights = (svg) =>
  Array.from(svg.matchAll(/<circle cx="[^"]*" cy="([^"]*)"/g)).map(
    (m) => +m[1]
  );
const labels = (svg) =>
  Array.from(svg.matchAll(/<text [^>]*>([^<]*)</g)).map((m) => m[1]);

test("lines over stacked columns are not stacked unless they are", () => {
  // both lines have the same values
  const [a, , b] = heights(draw({ groupings: { line: "clustered" } }));
  expect(a).toBe(b);
  const [c, , d] = heights(draw({}));
  expect(d).toBeLessThan(c);
});

test("each axis is stacked for itself", () => {
  const each = { c: { secondary: true }, d: { secondary: true } };
  const [a, , b] = heights(
    draw({ groupings: { secondaryLine: "clustered" } }, each)
  );
  expect(a).toBe(b);
  const [c, , d] = heights(draw({ groupings: { line: "clustered" } }, each));
  expect(d).toBeLessThan(c);
});

test("an axis is in percent when all on it is", () => {
  const percent = { grouping: "percentStacked" };
  expect(labels(draw(percent))).toContain("100%");
  expect(
    labels(draw({ ...percent, groupings: { line: "clustered" } }))
  ).toContain("25");
  const each = { c: { secondary: true }, d: { secondary: true } };
  const mixed = labels(
    draw({ ...percent, groupings: { secondaryLine: "clustered" } }, each)
  );
  expect(mixed).toContain("100%");
  expect(mixed).toContain("25");
});

const cell = (v) => ({ v, m: String(v), ct: { fa: "General", t: "n" } });
const context = () => ({
  currentSheetId: "1",
  allowEdit: true,
  config: {},
  luckysheetfile: [
    {
      id: "1",
      name: "Data",
      config: {},
      data: [
        [cell(1), cell(2), cell(3)],
        [cell(4), cell(5), cell(6)],
        [cell(7), cell(8), cell(9)],
      ],
    },
  ],
});
const range = { sheetId: "1", row: [0, 2], column: [0, 2] };

test("groups keep their stacking until a type is chosen for the chart", () => {
  const ctx = context();
  const { id } = insertChart(ctx, { type: "combo", range });
  const chart = ctx.luckysheetfile[0].charts[0];
  chart.grouping = "stacked";
  chart.groupings = { line: "clustered" };
  setChartSource(ctx, id, range);
  expect(chart.groupings).toEqual({ line: "clustered" });
  // trendlines only for what is not in a stack
  applyChartElement(chart, "trendline", "linear");
  expect(chart.series.map((s) => !!s.trendlines)).toEqual(
    chart.series.map((s) => s.type === "line")
  );
  setChartType(ctx, id, "column", "clustered");
  expect(chart.groupings).toBeUndefined();
});

test("a series keeps its formatting when the data range changes", () => {
  const format = {
    color: "#112233",
    outline: null,
    shadow: true,
    effects: { glow: { rad: 5, color: "#ff0000" } },
    pointColors: ["#111111"],
    pointOutlines: { 1: "#222222" },
    smooth: true,
    legendHidden: true,
  };
  const ctx = context();
  const { id } = insertChart(ctx, { type: "line", range });
  const chart = ctx.luckysheetfile[0].charts[0];
  Object.assign(chart.series[0], format);
  setChartSource(ctx, id, range);
  expect(chart.series[0]).toMatchObject(format);
  setChartDataRange(ctx, chart, range);
  expect(chart.series[0]).toMatchObject(format);
});

test("a legend that is added again lists every series", () => {
  const chart = { type: "pie", series: series({ a: { legendHidden: true } }) };
  chart.hiddenLegendPoints = [1];
  applyChartElement(chart, "legend", "left");
  expect(chart.series[0].legendHidden).toBe(true);
  applyChartElement(chart, "legend", "none");
  applyChartElement(chart, "legend", "right");
  expect(chart.series[0].legendHidden).toBeUndefined();
  expect(chart.hiddenLegendPoints).toBeUndefined();
});

test("sheet names in references are found regardless of case", () => {
  expect(parseChartRange(context(), "DATA!$A$1:$B$2", "1")).toEqual({
    sheetId: "1",
    row: [0, 1],
    column: [0, 1],
  });
  expect(parseChartRange(context(), "Other!$A$1", "1")).toBeNull();
});

test("separators inside the texts of an array constant are kept", () => {
  expect(parseChartLiteral('={"a;b",2;"c,d"}')).toEqual(["a;b", 2, "c,d"]);
});
