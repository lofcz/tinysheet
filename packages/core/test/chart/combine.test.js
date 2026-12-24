import {
  chartElementToggles,
  chartAxisFor,
  chartSecondaryXHasValues,
  applyChartElement,
  renderChartSvg,
  setChartSeriesSecondary,
  setChartSeriesType,
} from "../../src";

const CATS = ["a", "b", "c", "d", "e"];
const draw = (extra) =>
  renderChartSvg(
    { type: "combo", legend: "none", categories: CATS, ...extra },
    400,
    300
  );
const bars = (extra) => ({
  name: "b",
  color: "#000001",
  values: [5, 9, 3, 12, 7],
  type: "bar",
  ...extra,
});
const line = (extra) => ({
  name: "l",
  color: "#000002",
  values: [200, 350, 120, 480, 300],
  type: "line",
  ...extra,
});
const points = (extra) => ({
  name: "p",
  color: "#000003",
  values: [1, 2, 3, 4, 5],
  xValues: [4, 8, 2, 11, 6],
  type: "line",
  lines: false,
  ...extra,
});
const attrs = (tag) =>
  Object.fromEntries(
    Array.from(tag.matchAll(/([\w-]+)="([^"]*)"/g)).map((m) => [
      m[1],
      Number.isNaN(Number(m[2])) ? m[2] : Number(m[2]),
    ])
  );
const all = (svg, tag, color) =>
  (svg.match(new RegExp(`<${tag} [^>]*>`, "g")) ?? [])
    .map(attrs)
    .filter((a) => a.fill === color || a.stroke === color);
const plotOf = (svg) =>
  attrs(/<rect[^>]*data-chart-el="plotArea"/.exec(svg)[0]);
const texts = (svg, el) =>
  Array.from(
    (
      new RegExp(`<g data-chart-el="${el}"[^>]*>(.*?)</g>`, "s").exec(
        svg
      )?.[1] ?? ""
    ).matchAll(/<text ([^>]*)>([^<]*)</g)
  ).map((m) => ({ ...attrs(m[1]), text: m[2] }));
const middle = (r) => r.y + r.height / 2;

test("horizontal bars and a line have axes of their own", () => {
  const svg = draw({
    series: [bars(), line({ secondary: true })],
    secondaryCategoryAxis: { visible: true },
  });
  const plot = plotOf(svg);
  const [first, second] = all(svg, "rect", "#000001");
  // bars lie, from the bottom up, on a scale along the bottom
  expect(first.width / second.width).toBeCloseTo(5 / 9, 1);
  expect(first.y).toBeGreaterThan(second.y);
  const at = (el) => texts(svg, el);
  expect(at("categoryAxis").every((t) => t.x < plot.x)).toBe(true);
  expect(at("valueAxis").every((t) => t.y > plot.y + plot.height)).toBe(true);
  // the line runs from left to right, its values stand on the right
  const dots = all(svg, "circle", "#000002");
  expect(dots[1].cx).toBeGreaterThan(dots[0].cx);
  expect(dots[1].cy).toBeLessThan(dots[0].cy);
  expect(at("secondaryValueAxis").every((t) => t.x > plot.x + plot.width)).toBe(
    true
  );
  expect(at("secondaryCategoryAxis").map((t) => t.text)).toEqual(CATS);
  expect(at("secondaryCategoryAxis").every((t) => t.y < plot.y)).toBe(true);
});

test("points share the axes of the bars that have none of their own", () => {
  const svg = draw({ series: [bars(), points()] });
  const rects = all(svg, "rect", "#000001");
  const dots = all(svg, "circle", "#000003");
  dots.forEach((d, i) => expect(d.cy).toBeCloseTo(middle(rects[i]), 0));
  // 8 on the scale of the bars, of which the second is 9
  const { x } = plotOf(svg);
  expect((dots[1].cx - x) / rects[1].width).toBeCloseTo(8 / 9, 1);
  // on secondary axes only their Y values have a scale of their own
  const own = draw({ series: [bars(), points({ secondary: true })] });
  expect(texts(own, "secondaryValueAxis").length).toBeGreaterThan(2);
  expect(all(own, "circle", "#000003")[1].cy).not.toBeCloseTo(
    middle(all(own, "rect", "#000001")[1]),
    0
  );
});

test("scatter series over columns have a second horizontal scale", () => {
  const xValues = [100, 150, 220, 300, 380];
  const series = [
    bars({ type: "column" }),
    points({ xValues, secondary: true, lines: undefined }),
  ];
  const shown = { visible: true, title: "X" };
  const svg = draw({
    series,
    secondaryCategoryAxis: shown,
    secondaryCategoryAxisScale: { min: 0, max: 500, majorUnit: 100 },
  });
  const plot = plotOf(svg);
  expect(texts(svg, "secondaryCategoryAxis").map((t) => t.text)).toEqual([
    "0",
    "100",
    "200",
    "300",
    "400",
    "500",
  ]);
  all(svg, "circle", "#000003").forEach((d, i) =>
    expect((d.cx - plot.x) / plot.width).toBeCloseTo(xValues[i] / 500, 2)
  );
  expect(all(svg, "path", "#000003")).toHaveLength(1);
  // the columns keep their categories and their scale
  expect(texts(svg, "categoryAxis").map((t) => t.text)).toEqual(CATS);
  expect(all(svg, "rect", "#000001")).toHaveLength(5);
  // without the secondary value axis they are on the scale of the columns
  const one = draw({
    series,
    secondaryCategoryAxis: shown,
    hideSecondaryValueAxis: true,
  });
  const p = plotOf(one);
  const [dot] = all(one, "circle", "#000003");
  const [col] = all(one, "rect", "#000001");
  expect((p.y + p.height - dot.cy) / col.height).toBeCloseTo(1 / 5, 1);
});

test("bar charts have a secondary axis, across from the primary one", () => {
  const svg = draw({
    type: "bar",
    series: [
      bars({ type: undefined }),
      line({ type: undefined, secondary: true }),
    ],
  });
  const plot = plotOf(svg);
  const labels = texts(svg, "secondaryValueAxis");
  expect(labels.map((t) => t.text)).toContain("500");
  expect(labels.every((t) => t.y < plot.y)).toBe(true);
  const [a, b] = all(svg, "rect", "#000002");
  expect(a.width / b.width).toBeCloseTo(200 / 350, 1);
});

test("a series that becomes horizontal bars leaves the others the secondary axes", () => {
  const c = {
    type: "combo",
    grouping: "clustered",
    series: [
      { type: "column", values: null },
      { type: "column", values: null, secondary: true },
      { type: "line", values: null },
    ],
  };
  setChartSeriesType(c, 1, "bar", "stacked");
  expect(c.series.map((s) => [s.type, !!s.secondary])).toEqual([
    ["column", true],
    ["bar", false],
    ["line", true],
  ]);
  expect(chartAxisFor(c, "horizontal")).toBe("value");
  expect(chartAxisFor(c, "horizontal", true)).toBe("category");
  setChartSeriesType(c, 0, "scatter");
  setChartSeriesType(c, 2, "scatter");
  expect(chartSecondaryXHasValues(c)).toBe(true);
  // the axes of bars change places in the menu
  const two = {
    type: "bar",
    series: [{ values: null }, { values: null, secondary: true }],
  };
  expect(chartElementToggles(two, "axes")).toMatchObject({
    secondaryHorizontal: true,
    secondaryVertical: false,
  });
  applyChartElement(two, "axes", "secondaryVertical");
  expect(two.secondaryCategoryAxis).toEqual({ visible: true });
});

test("markers have their shape, size, fill and line", () => {
  const marked = (marker, extra) =>
    draw({
      type: "line",
      legend: "right",
      series: [line({ type: undefined, marker })],
      ...extra,
    });
  const count = (svg) => svg.match(/<circle /g)?.length ?? 0;
  // five points and the legend's
  expect(count(marked(undefined))).toBe(6);
  const symbols = [
    "square",
    "diamond",
    "triangle",
    "x",
    "star",
    "dot",
    "dash",
    "plus",
  ];
  const shapes = symbols.map((symbol) => {
    const svg = marked({ symbol });
    expect(count(svg)).toBe(0);
    // the line, five points and the legend's
    expect(svg.match(/<path /g)).toHaveLength(7);
    return svg;
  });
  expect(new Set(shapes).size).toBe(symbols.length);
  const big = marked({ size: 10, fill: null, line: "#ff0000", lineWidth: 2 });
  expect(big).toMatch(
    /<circle [^>]*r="7" fill="none" stroke="#ff0000" stroke-width="2"/
  );
  const radar = marked({ symbol: "square" }, { type: "radar" });
  expect(count(radar)).toBe(0);
});

test("the series of the primary axes are drawn first", () => {
  const svg = draw({ series: [line(), bars({ secondary: true })] });
  expect(svg.indexOf('stroke="#000002"')).toBeLessThan(
    svg.indexOf('fill="#000001"')
  );
  expect(texts(svg, "valueAxis").every((t) => t.x < plotOf(svg).x)).toBe(true);
  expect(
    texts(svg, "secondaryValueAxis").every((t) => t.y < plotOf(svg).y)
  ).toBe(true);
});

test("groups stay stacked as they were when a series moves", () => {
  const make = () => ({
    type: "combo",
    grouping: "stacked",
    groupings: { line: "clustered" },
    series: ["column", "column", "line", "line"].map((type) => ({
      type,
      values: null,
    })),
  });
  const moved = make();
  setChartSeriesSecondary(moved, 2, true);
  expect(moved.groupings).toEqual({
    line: "clustered",
    secondaryLine: "clustered",
  });
  const barred = make();
  setChartSeriesType(barred, 0, "bar", "percentStacked");
  // the bars have the primary axes, the others the secondary ones
  expect(barred.grouping).toBe("percentStacked");
  expect(barred.groupings).toEqual({
    secondaryColumn: "stacked",
    secondaryLine: "clustered",
  });
});

test("bar charts have a data table", () => {
  // Microsoft: "data tables can be displayed in line, area, column, and bar
  // charts"
  const chart = (extra) =>
    draw({
      type: "bar",
      dataTable: { legendKeys: true },
      series: [bars({ type: undefined })],
      ...extra,
    });
  const svg = chart();
  const table = texts(svg, "dataTable").map((t) => t.text);
  expect(table).toEqual([...CATS, "b", "5", "9", "3", "12", "7"]);
  const top = Math.min(...texts(svg, "dataTable").map((t) => t.y));
  expect(texts(svg, "valueAxis").every((t) => t.y < top)).toBe(true);
  const combined = chart({
    type: "combo",
    series: [bars(), line({ secondary: true })],
  });
  expect(texts(combined, "dataTable").map((t) => t.text)).toContain("350");
});

test("points and series of a radar can have markers of their own", () => {
  const pointMarkers = { 1: { symbol: "square", size: 9 }, 2: null };
  const svg = draw({
    type: "line",
    series: [line({ type: undefined, pointMarkers })],
  });
  expect(all(svg, "circle", "#000002")).toHaveLength(3);
  expect(
    all(svg, "path", "#000002").filter((p) => p.fill !== "none")
  ).toHaveLength(1);
  // they follow their points when some are hidden
  const less = draw({
    type: "line",
    hiddenPoints: [true],
    series: [line({ type: undefined, pointMarkers })],
  });
  expect(all(less, "circle", "#000002")).toHaveLength(2);
  const radar = draw({
    type: "radar",
    series: [
      line({ type: undefined, markers: false }),
      points({ type: undefined, xValues: undefined, lines: false }),
    ],
  });
  expect(all(radar, "circle", "#000002")).toHaveLength(0);
  expect(all(radar, "path", "#000002")).toHaveLength(1);
  expect(all(radar, "circle", "#000003")).toHaveLength(5);
  expect(all(radar, "path", "#000003")).toHaveLength(0);
});

test("scatter series have error bars across and up", () => {
  const svg = draw({
    type: "scatter",
    series: [
      points({
        type: undefined,
        values: [5],
        xValues: [10],
        errorBars: { type: "fixed", value: 1, color: "#00ff00", endCap: false },
        xErrorBars: {
          type: "fixed",
          value: 4,
          color: "#0000ff",
          endCap: false,
        },
      }),
    ],
  });
  const [dot] = all(svg, "circle", "#000003");
  const [up] = all(svg, "line", "#00ff00");
  const [across] = all(svg, "line", "#0000ff");
  expect([up.x1, up.x2]).toEqual([dot.cx, dot.cx]);
  expect([across.y1, across.y2]).toEqual([dot.cy, dot.cy]);
  expect((across.x1 + across.x2) / 2).toBeCloseTo(dot.cx, 0);
  // the axis reaches as far as they do
  expect(across.x2).toBeLessThanOrEqual(plotOf(svg).x + plotOf(svg).width);
  const c = { type: "scatter", series: [{ values: null }] };
  applyChartElement(c, "errorBars", "stdErr");
  expect(c.series[0].xErrorBars).toEqual({ type: "stdErr" });
  applyChartElement(c, "errorBars", "none");
  expect(c.series[0]).toEqual({ values: null });
});
