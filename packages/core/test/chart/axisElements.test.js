import {
  adjustChartsForChange,
  applyChartElement,
  chartTitleLink,
  chartElementToggles,
  chartLegendEntries,
  chartSelectableElements,
  chartSeriesGrouping,
  deleteChartElement,
  renderChartSvg,
  resolveChartModel,
  setChartTitle,
  setChartSeriesType,
  setLegendEntry,
} from "../../src";

const draw = (extra) =>
  renderChartSvg(
    {
      type: "column",
      legend: "none",
      categories: ["aa", "bb", "cc", "dd"],
      series: [
        { name: "s", color: "#000001", values: [1, 2, 3, 4] },
        { name: "t", color: "#000002", values: [10, 20, 30, 40] },
      ],
      ...extra,
    },
    400,
    300
  );
const secondary = [
  { name: "s", color: "#000001", values: [1, 2, 3, 4] },
  { name: "t", color: "#000002", values: [10, 20, 30, 40], secondary: true },
];
const group = (svg, el) =>
  new RegExp(`<g data-chart-el="${el}"[^>]*>(.*?)</g>`, "s").exec(svg)?.[1] ??
  "";
const texts = (svg) =>
  Array.from(
    svg.matchAll(/<text [^>]*>(?:<title>[^<]*<\/title>)?([^<]*)</g)
  ).map((m) => m[1]);
const chart = (extra) => ({
  id: "c",
  type: "column",
  series: [
    { name: "s", values: null },
    { name: "t", values: null, secondary: true },
  ],
  left: 0,
  top: 0,
  width: 400,
  height: 300,
  ...extra,
});

test("the secondary value axis has an element, a format and gridlines of its own", () => {
  const svg = draw({
    series: secondary,
    secondaryGridlines: true,
    formats: {
      valueAxis: { text: "#ff0000" },
      secondaryValueAxis: { text: "#00ff00" },
    },
  });
  expect(texts(group(svg, "valueAxis"))).toContain("4");
  expect(group(svg, "valueAxis")).toContain("#ff0000");
  expect(texts(group(svg, "secondaryValueAxis"))).toContain("40");
  expect(group(svg, "secondaryValueAxis")).toContain("#00ff00");
  expect(group(svg, "secondaryValueAxis")).not.toContain("#ff0000");
  // without one it looks like the primary axis
  const same = draw({
    series: secondary,
    formats: { valueAxis: { text: "#ff0000" } },
  });
  expect(group(same, "secondaryValueAxis")).toContain("#ff0000");
  const hidden = draw({ series: secondary, hideSecondaryValueAxis: true });
  // deleted: its series follow the primary axis
  expect(group(hidden, "secondaryValueAxis")).toBe("");
  expect(texts(group(hidden, "valueAxis"))).toContain("40");
});

test("No line hides an axis line and gridlines", () => {
  const lines = (formats, el) =>
    group(draw({ formats }), el).match(/<line [^>]*>/g) ?? [];
  const visible = (list) => list.filter((l) => !l.includes('stroke="none"'));
  expect(visible(lines({}, "categoryAxis"))).not.toHaveLength(0);
  expect(
    visible(lines({ categoryAxis: { line: null } }, "categoryAxis"))
  ).toHaveLength(0);
  expect(visible(lines({}, "majorGridlines"))).not.toHaveLength(0);
  expect(
    visible(lines({ majorGridlines: { line: null } }, "majorGridlines"))
  ).toHaveLength(0);
});

test("the interval between labels is the one that is set", () => {
  const shown = (labelInterval) =>
    texts(
      group(draw({ categoryAxisOptions: { labelInterval } }), "categoryAxis")
    );
  expect(shown(undefined)).toEqual(["aa", "bb", "cc", "dd"]);
  expect(shown(2)).toEqual(["aa", "cc"]);
  expect(shown(3)).toEqual(["aa", "dd"]);
});

test("waterfall, histogram, Pareto and funnel charts follow their axis options", () => {
  const values = [5, 9, 3, 12, 4, 7, 8, 15];
  const one = (type, extra) =>
    draw({
      type,
      categories: values.map((_, i) => `k${i}`),
      series: [{ name: "s", color: "#000001", values }],
      ...extra,
    });
  ["waterfall", "histogram", "pareto"].forEach((type) => {
    const all = texts(one(type)).length;
    expect(texts(group(one(type), "valueAxis"))).not.toHaveLength(0);
    expect(texts(one(type, { hideValueAxis: true })).length).toBeLessThan(all);
    expect(texts(one(type, { hideCategoryAxis: true })).length).toBeLessThan(
      all
    );
    expect(one(type, { gridlines: false })).not.toBe(one(type));
    expect(one(type, { categoryGridlines: true })).not.toBe(one(type));
  });
  const pareto = one("pareto");
  expect(texts(pareto)).toContain("100%");
  expect(texts(one("pareto", { hideSecondaryValueAxis: true }))).not.toContain(
    "100%"
  );
  const funnel = one("funnel", { categoryAxisTitle: "Stage" });
  expect(texts(funnel)).toEqual(expect.arrayContaining(["Stage", "k0"]));
  expect(texts(one("funnel", { hideCategoryAxis: true }))).not.toContain("k0");
});

test("Add Chart Element has the secondary axes once a series is on them", () => {
  const plain = chart({ series: [{ name: "s", values: null }] });
  expect(chartElementToggles(plain, "axes")).toEqual({
    horizontal: true,
    vertical: true,
  });
  const c = chart();
  expect(chartElementToggles(c, "axes")).toMatchObject({
    secondaryHorizontal: false,
    secondaryVertical: true,
  });
  applyChartElement(c, "axes", "secondaryVertical");
  expect(c.axes).toEqual({ secondaryValue: false });
  applyChartElement(c, "axes", "secondaryVertical");
  expect(c.axes).toBeUndefined();
  applyChartElement(c, "axes", "secondaryHorizontal");
  applyChartElement(c, "axisTitles", "secondaryHorizontal");
  applyChartElement(c, "gridlines", "secondaryMajorVertical");
  expect(c.secondaryCategoryAxis).toEqual({
    visible: true,
    title: "Axis Title",
    gridlines: true,
  });
  applyChartElement(c, "gridlines", "secondaryMajorHorizontal");
  expect(c.secondaryGridlines).toBe(true);
  expect(chartSelectableElements(c)).toEqual(
    expect.arrayContaining([
      "secondaryValueAxis",
      "secondaryCategoryAxis",
      "secondaryCategoryAxisTitle",
    ])
  );
});

test("Delete takes the selected element away", () => {
  const c = chart({
    title: "T",
    legend: "right",
    valueAxisTitle: "V",
    secondaryValueAxisTitle: "W",
    secondaryCategoryAxis: { visible: true, title: "X", reversed: true },
  });
  [
    "title",
    "legend",
    "valueAxisTitle",
    "secondaryValueAxisTitle",
    "secondaryCategoryAxisTitle",
    "secondaryCategoryAxis",
    "valueAxis",
    "majorGridlines",
  ].forEach((el) => expect(deleteChartElement(c, el)).toBe(true));
  expect(c).toMatchObject({
    legend: "none",
    axes: { value: false },
    gridlines: false,
    secondaryCategoryAxis: { reversed: true },
  });
  ["title", "valueAxisTitle", "secondaryValueAxisTitle"].forEach((key) =>
    expect(c[key]).toBeUndefined()
  );
  expect(deleteChartElement(c, "series:0")).toBe(true);
  expect(c.series.map((s) => s.name)).toEqual(["t"]);
  // the chart itself
  expect(deleteChartElement(c, "chartArea")).toBe(false);
  expect(deleteChartElement(c, "plotArea")).toBe(false);
});

test("a series of a combination takes its type with a grouping", () => {
  const c = chart({
    type: "combo",
    grouping: "stacked",
    series: ["column", "column", "column"].map((type) => ({
      type,
      values: null,
    })),
  });
  const all = () => c.series.map((_, i) => chartSeriesGrouping(c, i));
  setChartSeriesType(c, 2, "line", "clustered");
  expect(c.series[2].type).toBe("line");
  expect(all()).toEqual(["stacked", "stacked", "clustered"]);
  setChartSeriesType(c, 1, "line", "percentStacked");
  expect(all()).toEqual(["stacked", "percentStacked", "percentStacked"]);
  setChartSeriesType(c, 0, "line", "clustered");
  expect(all()).toEqual(["clustered", "clustered", "clustered"]);
  expect(c.groupings).toBeUndefined();
});

test("legend entries are listed, deleted and put back", () => {
  const ctx = { luckysheetfile: [] };
  const c = chart({
    series: [
      { name: "s", values: null, trendlines: [{ type: "linear" }] },
      { name: "t", values: null },
      { name: "u", values: null, filtered: true },
    ],
  });
  const list = () => chartLegendEntries(ctx, c).map((e) => [e.id, e.hidden]);
  expect(list()).toEqual([
    ["series:0", false],
    ["trendline:0:0", false],
    ["series:1", false],
  ]);
  setLegendEntry(c, "trendline:0:0", false);
  setLegendEntry(c, "series:1", false);
  expect(list().map((e) => e[1])).toEqual([false, true, true]);
  setLegendEntry(c, "series:1", true);
  expect(c.series[1]).toEqual({ name: "t", values: null });
  // the legend that is added again has them all
  applyChartElement(c, "legend", "none");
  applyChartElement(c, "legend", "right");
  expect(list().map((e) => e[1])).toEqual([false, false, false]);
});

test("series have lines and markers of their own", () => {
  const values = [1, 2, 3, 4];
  const lined = (first, extra) =>
    draw({
      type: "line",
      legend: "right",
      series: [
        { name: "s", color: "#000001", values, ...first },
        { name: "t", color: "#000002", values },
      ],
      ...extra,
    });
  const count = (svg, tag, color) =>
    (svg.match(new RegExp(`<${tag} [^>]*${color}"`, "g")) ?? []).length;
  const both = lined({});
  expect(count(both, "path", "#000001")).toBe(1);
  // four points and the legend's
  expect(count(both, "circle", "#000001")).toBe(5);
  const points = lined({ lines: false });
  expect(count(points, "path", "#000001")).toBe(0);
  expect(count(points, "line", "#000001")).toBe(0);
  expect(count(points, "path", "#000002")).toBe(1);
  const plain = lined({ markers: false });
  expect(count(plain, "circle", "#000001")).toBe(0);
  expect(count(plain, "circle", "#000002")).toBe(5);
  const dashed = lined({ lineWidth: 4, lineDash: "dash" });
  expect(dashed).toMatch(/stroke-width="4"[^>]*stroke-dasharray="16 12"/);
  // a name that is no dash
  expect(lined({ lineDash: "constructor" })).not.toContain("dasharray");
  const scatter = lined(
    { lines: true, xValues: values },
    { type: "scatter", scatterLines: false }
  );
  expect(count(scatter, "path", "#000001")).toBe(1);
  expect(count(scatter, "path", "#000002")).toBe(0);
});

test("high-low lines join the lines of the secondary axis when only it has some", () => {
  const svg = (hiLowLines) =>
    draw({
      type: "combo",
      hiLowLines,
      series: [
        { name: "v", color: "#000001", values: [9, 9], type: "column" },
        ...[5, 1, 3].map((v) => ({
          name: "p",
          color: "#000002",
          values: [v, v + 1],
          type: "line",
          secondary: true,
        })),
      ],
      categories: ["a", "b"],
    });
  const lines = (s) => s.match(/<line /g).length;
  expect(lines(svg(true))).toBe(lines(svg(false)) + 2);
});

const text = (v) => ({ v, m: String(v) });
const num = (v) => ({ v, m: String(v), ct: { fa: "General", t: "n" } });

test("a linked title shows its cell until it is written over", () => {
  const sheet = { id: "1", name: "S", config: {}, data: [[text("Sales")]] };
  const c = chart();
  sheet.charts = [c];
  const ctx = { luckysheetfile: [sheet] };
  const ref = { sheetId: "1", row: [0, 0], column: [0, 0] };
  const shown = () => resolveChartModel(ctx, c).title;
  setChartTitle(ctx, c, "title", "", ref);
  expect(shown()).toBe("Sales");
  sheet.data[0][0] = text("Costs");
  expect(shown()).toBe("Costs");
  // rows above move the cell
  adjustChartsForChange(ctx, {
    type: "insert",
    sheetId: "1",
    axis: "row",
    index: 0,
    count: 2,
  });
  expect(chartTitleLink(c, "title").row).toEqual([2, 2]);
  c.title = "Own";
  expect(shown()).toBe("Own");
  expect(chartTitleLink(c, "title")).toBeUndefined();
  setChartTitle(ctx, c, "title", "Other");
  expect(c.titleLinks).toBeUndefined();
});

test("a scatter series of a combination stands at its X values", () => {
  const range = (column) => ({
    sheetId: "1",
    row: [0, 2],
    column: [column, column],
  });
  const data = [
    [text("a"), num(4), num(1), num(5)],
    [text("b"), num(6), num(2.5), num(6)],
    [text("c"), num(8), num(3), num(7)],
  ];
  const ctx = { luckysheetfile: [{ id: "1", name: "S", config: {}, data }] };
  const c = chart({
    type: "combo",
    legend: "none",
    series: [
      {
        name: "p",
        type: "line",
        scatter: true,
        color: "#000002",
        categories: range(2),
        values: range(3),
      },
      {
        name: "s",
        type: "column",
        color: "#000001",
        categories: range(0),
        values: range(1),
      },
    ],
  });
  const model = resolveChartModel(ctx, c);
  expect(model.categories).toEqual(["a", "b", "c"]);
  const svg = renderChartSvg(model, 400, 300);
  const bars = Array.from(
    svg.matchAll(/<rect x="([^"]*)" y="[^"]*" width="([^"]*)"[^>]*#000001"/g)
  ).map((m) => +m[1] + +m[2] / 2);
  const dots = Array.from(
    svg.matchAll(/<circle cx="([^"]*)"[^>]*fill="#000002"/g)
  ).map((m) => +m[1]);
  expect(dots).toHaveLength(3);
  expect(dots[0]).toBeCloseTo(bars[0], 0);
  expect(dots[1]).toBeCloseTo((bars[1] + bars[2]) / 2, 0);
  expect(dots[2]).toBeCloseTo(bars[2], 0);
  // more points than categories add none
  c.series[0].values = null;
  c.series[0].categories = null;
  c.series[0].cache = { values: [1, 2, 3, 4, 5] };
  const again = renderChartSvg(resolveChartModel(ctx, c), 400, 300);
  expect(texts(group(again, "categoryAxis"))).toEqual(["a", "b", "c"]);
  expect(resolveChartModel(ctx, c).series[0].xValues).toEqual([1, 2, 3, 4, 5]);
});
