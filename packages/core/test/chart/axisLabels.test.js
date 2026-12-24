import {
  insertChart,
  pasteChart,
  renderChartSvg,
  resolveChartModel,
  setChartSource,
  setChartType,
} from "../../src";

const attrs = (text) =>
  Object.fromEntries(
    Array.from(text.matchAll(/([\w-]+)="([^"]*)"/g)).map((m) => [
      m[1],
      Number.isNaN(Number(m[2])) ? m[2] : Number(m[2]),
    ])
  );
const draw = (extra) =>
  renderChartSvg(
    {
      type: "column",
      legend: "none",
      categories: ["aa", "bb"],
      series: [{ name: "s", color: "#000001", values: [-4, 6] }],
      ...extra,
    },
    400,
    300
  );
const group = (svg, el) =>
  new RegExp(`<g data-chart-el="${el}"[^>]*>(.*?)</g>`, "s").exec(svg)?.[1] ??
  "";
const linesOf = (svg, el) =>
  Array.from(group(svg, el).matchAll(/<line [^>]*>/g)).map((m) => attrs(m[0]));
const texts = (svg) =>
  Array.from(
    svg.matchAll(/<text ([^>]*)>(?:<title>[^<]*<\/title>)?([^<]*)</g)
  ).map((m) => ({ ...attrs(m[1]), text: m[2] }));
const label = (svg, text) => texts(svg).find((t) => t.text === text);
const plotOf = (svg) => {
  const p = attrs(/<rect[^>]*data-chart-el="plotArea"/.exec(svg)[0]);
  return { ...p, right: p.x + p.width, bottom: p.y + p.height };
};
const barsOf = (svg, color = "#000001") =>
  Array.from(svg.matchAll(/<rect [^>]*>/g))
    .map((m) => attrs(m[0]))
    .filter((r) => r.fill === color);

const category = (labelPosition, extra) =>
  draw({ ...extra, categoryAxisOptions: { labelPosition } });

test("category labels stand at the axis line, at an end or nowhere", () => {
  const nextTo = category("nextTo");
  const [axis] = linesOf(nextTo, "categoryAxis");
  // right below the line, inside the plot
  expect(label(nextTo, "aa").y).toBeCloseTo(axis.y1 + 14, 0);
  expect(label(nextTo, "aa").y).toBeLessThan(plotOf(nextTo).bottom);
  // which has the room of the labels
  expect(plotOf(nextTo).height).toBeGreaterThan(plotOf(draw({})).height);
  expect(category("low")).toBe(draw({}));
  expect(label(draw({}), "aa").y).toBeGreaterThan(plotOf(draw({})).bottom);
  const high = category("high");
  expect(label(high, "aa").y).toBeLessThan(plotOf(high).y);
  const none = category("none");
  expect(label(none, "aa")).toBeUndefined();
  expect(linesOf(none, "categoryAxis")).toHaveLength(1);
});

test("without negative values the labels of an axis at zero are at the edge", () => {
  const series = [{ name: "s", color: "#000001", values: [4, 6] }];
  expect(category("nextTo", { series })).toBe(draw({ series }));
});

test("the labels of all negative values are below the axis at the top", () => {
  const svg = category("nextTo", {
    series: [{ name: "s", color: "#000001", values: [-4, -6] }],
  });
  expect(label(svg, "aa").y).toBeGreaterThan(plotOf(svg).y);
  expect(label(svg, "aa").y).toBeLessThan(plotOf(svg).y + 20);
});

test("bar charts and reversed values turn the labels with the axis", () => {
  const bar = category("nextTo", { type: "bar" });
  const [axis] = linesOf(bar, "categoryAxis");
  expect(label(bar, "aa")).toMatchObject({ "text-anchor": "end" });
  expect(label(bar, "aa").x).toBeCloseTo(axis.x1 - 5, 0);
  const reversed = category("nextTo", {
    type: "bar",
    valueAxis: { reversed: true },
  });
  const [line] = linesOf(reversed, "categoryAxis");
  expect(label(reversed, "aa")).toMatchObject({ "text-anchor": "start" });
  expect(label(reversed, "aa").x).toBeCloseTo(line.x1 + 5, 0);
});

test("the labels of the value axis follow it into the plot", () => {
  const options = { categoryAxisOptions: { crossesAt: 2 } };
  const svg = draw(options);
  const [axis] = linesOf(svg, "valueAxis");
  expect(label(svg, "6").x).toBeCloseTo(axis.x1 - 5, 0);
  const low = draw({ ...options, valueAxis: { labelPosition: "low" } });
  expect(label(low, "6").x).toBeLessThan(plotOf(low).x);
  const high = draw({ valueAxis: { labelPosition: "high" } });
  expect(label(high, "6").x).toBeGreaterThan(plotOf(high).right);
  const none = draw({ valueAxis: { labelPosition: "none" } });
  expect(label(none, "6")).toBeUndefined();
});

test("scatter charts have both label positions", () => {
  const xy = {
    type: "scatter",
    categories: [],
    series: [
      { name: "s", color: "#000001", xValues: [-3, 5], values: [-20, 60] },
    ],
  };
  const both = draw({
    ...xy,
    valueAxis: { labelPosition: "nextTo" },
    categoryAxisOptions: { labelPosition: "nextTo" },
  });
  const plot = plotOf(both);
  expect(label(both, "60").x).toBeGreaterThan(plot.x);
  expect(label(both, "4").y).toBeLessThan(plot.bottom);
  expect(label(draw(xy), "60").x).toBeLessThan(plotOf(draw(xy)).x);
});

const two = {
  type: "combo",
  series: [
    { name: "a", color: "#000001", values: [1, 2] },
    { name: "b", color: "#000002", values: [10, 20, 30], secondary: true },
  ],
  secondaryCategories: ["x1", "x2", "x3"],
};

test("a secondary category axis has its own categories, order and place", () => {
  const svg = draw({
    ...two,
    secondaryCategoryAxis: { visible: true, reversed: true, title: "Above" },
    secondaryValueAxis: { crosses: "max" },
  });
  const plot = plotOf(svg);
  const second = barsOf(svg, "#000002");
  expect(second).toHaveLength(3);
  expect(second[0].x).toBeGreaterThan(second[2].x);
  expect(barsOf(svg)[0].x).toBeLessThan(barsOf(svg)[1].x);
  expect(label(svg, "x1").x).toBeCloseTo(second[0].x + second[0].width / 2, 0);
  expect(label(svg, "x1").y).toBeLessThan(plot.y);
  expect(label(svg, "aa").y).toBeGreaterThan(plot.bottom);
  expect(label(svg, "Above").y).toBeLessThan(label(svg, "x1").y);
});

test("a hidden secondary category axis changes nothing", () => {
  const hidden = { ...two, secondaryCategories: undefined };
  expect(draw({ ...hidden, secondaryCategoryAxis: { reversed: true } })).toBe(
    draw(hidden)
  );
});

const day = (y, m, d) =>
  Math.round((Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000);
const dated = (dates, date, extra) =>
  draw({
    type: "line",
    categories: dates.map(String),
    categoryDates: { values: dates, format: "yyyy-mm-dd" },
    categoryAxisOptions: { crossBetween: "midCat", date },
    series: [
      { name: "s", color: "#000001", values: dates.map((_, i) => i + 1) },
    ],
    ...extra,
  });
const dots = (svg) =>
  Array.from(svg.matchAll(/<circle [^>]*>/g)).map((m) => attrs(m[0]));

test("a date axis has its points at their distance in time", () => {
  const dates = [day(2024, 1, 1), day(2024, 1, 2), day(2024, 1, 11)];
  const svg = dated(dates, {});
  const [a, b, c] = dots(svg);
  expect((c.cx - a.cx) / (b.cx - a.cx)).toBeCloseTo(10, 0);
  expect(label(svg, "2024-01-01").x).toBeCloseTo(a.cx, 0);
  // text axes and tables keep a place for each category
  const even = dots(dated(dates, undefined));
  expect(even[2].cx - even[1].cx).toBeCloseTo(even[1].cx - even[0].cx, 0);
});

test("dates are drawn in order, those out of bounds are not", () => {
  const dates = [day(2024, 1, 11), day(2024, 1, 1), null, day(2024, 1, 6)];
  const svg = dated(dates, {});
  const xs = dots(svg).map((p) => p.cx);
  expect(xs).toHaveLength(3);
  expect(xs).toEqual(xs.slice().sort((a, b) => a - b));
  // the value of the first date is the second one's
  expect(dots(svg)[0].cy).toBeGreaterThan(dots(svg)[2 - 1].cy);
  expect(dots(dated(dates, { max: day(2024, 1, 6) }))).toHaveLength(2);
});

test("months count as months, whatever their length", () => {
  const dates = [day(2024, 1, 31), day(2024, 2, 29), day(2024, 4, 30)];
  const svg = dated(dates, { majorUnit: 1 });
  const [a, b, c] = dots(svg);
  expect((c.cx - a.cx) / (b.cx - a.cx)).toBeCloseTo(3, 1);
  expect(label(svg, "2024-03-01").x).toBeCloseTo((b.cx + c.cx) / 2, 0);
  const days = dots(dated(dates, { baseUnit: "days" }));
  expect((days[2].cx - days[0].cx) / (days[1].cx - days[0].cx)).toBeCloseTo(
    90 / 29,
    1
  );
});

test("the units give the labels and gridlines, the crossing is a date", () => {
  const dates = [day(2023, 12, 1), day(2025, 11, 30)];
  const svg = dated(
    dates,
    { baseUnit: "days", majorUnit: 1, majorTimeUnit: "years" },
    { categoryGridlines: true }
  );
  expect(label(svg, "2024-12-01")).toBeDefined();
  expect(
    linesOf(svg, "majorGridlines").filter((l) => l.x1 === l.x2)
  ).toHaveLength(1);
  const crossed = dated(dates, undefined, {
    categoryAxisOptions: {
      date: { baseUnit: "days" },
      crossBetween: "midCat",
      crossesAt: day(2024, 11, 30),
    },
  });
  const plot = plotOf(crossed);
  expect(linesOf(crossed, "valueAxis")[0].x1).toBeCloseTo(
    plot.x + plot.width / 2,
    0
  );
  // units far too small end somewhere
  const far = dated([1, 2000000], { baseUnit: "days", majorUnit: 1 });
  expect(far.length).toBeLessThan(400000);
});

test("bars, trendlines and stock charts follow the dates", () => {
  const dates = [day(2024, 1, 1), day(2024, 1, 2), day(2024, 1, 5)];
  const bars = barsOf(
    dated(dates, {}, { type: "column", categoryAxisOptions: { date: {} } })
  );
  expect((bars[2].x - bars[0].x) / (bars[1].x - bars[0].x)).toBeCloseTo(4, 1);
  const trend = dated(
    dates,
    {},
    {
      series: [
        {
          name: "s",
          color: "#000001",
          values: [1, 2, 5],
          trendlines: [{ type: "linear", displayEquation: true }],
        },
      ],
    }
  );
  expect(trend).toContain("y = x");
  const stock = dated(
    dates,
    {},
    {
      type: "stock",
      series: [6, 1, 3].map((v) => ({
        name: "s",
        color: "#000001",
        values: [v, v, v],
      })),
    }
  );
  const wicks = Array.from(stock.matchAll(/<line [^>]*>/g))
    .map((m) => attrs(m[0]))
    .filter((l) => l.x1 === l.x2 && l.y1 !== l.y2)
    .map((l) => l.x1);
  expect((wicks[2] - wicks[0]) / (wicks[1] - wicks[0])).toBeCloseTo(4, 1);
});

const twoDated = (own, dates, extra) =>
  draw({
    type: "combo",
    categories: ["p", "q", "r"],
    series: [
      { name: "a", color: "#000001", values: [1, 2, 3] },
      {
        name: "b",
        color: "#000002",
        type: "line",
        values: dates.map((_, i) => i + 1),
        secondary: true,
      },
    ],
    secondaryCategories: dates.map(String),
    secondaryCategoryDates: { values: dates, format: "yyyy-mm-dd" },
    secondaryCategoryAxis: { visible: true, crossBetween: "midCat", ...own },
    ...extra,
  });

test("a secondary date axis has its points at their distance in time", () => {
  const dates = [day(2024, 1, 1), day(2024, 1, 2), day(2024, 1, 11)];
  const ratio = (svg) => {
    const [a, b, c] = dots(svg).map((d) => d.cx);
    return (c - a) / (b - a);
  };
  const svg = twoDated({ date: {} }, dates);
  expect(ratio(svg)).toBeCloseTo(10, 0);
  expect(
    ratio(twoDated({}, dates, { secondaryCategoryDates: undefined }))
  ).toBeCloseTo(2, 0);
  expect(label(svg, "2024-01-01").y).toBeLessThan(plotOf(svg).y);
  expect(label(svg, "2024-01-01").x).toBeCloseTo(dots(svg)[0].cx, 0);
  // the primary categories keep their places
  const bars = barsOf(svg);
  expect(bars[2].x - bars[1].x).toBeCloseTo(bars[1].x - bars[0].x, 1);
  // reversed: from the right
  const [first, second] = dots(twoDated({ date: {}, reversed: true }, dates));
  expect(first.cx).toBeGreaterThan(second.cx);
});

test("the secondary dates have their own order, bounds, units and gridlines", () => {
  const dates = [day(2024, 3, 1), day(2024, 1, 1), day(2024, 12, 1), null];
  const all = dots(twoDated({ date: {} }, dates));
  expect(all).toHaveLength(3);
  // in order of date: the first point is the second value
  expect(all[0].cx).toBeLessThan(all[1].cx);
  expect(all[0].cy).toBeLessThan(all[1].cy);
  expect(
    dots(twoDated({ date: { max: day(2024, 6, 1) } }, dates))
  ).toHaveLength(2);
  const date = {
    baseUnit: "months",
    majorUnit: 4,
    minorUnit: 1,
    majorTimeUnit: "months",
  };
  const svg = twoDated({ date, gridlines: true, minorGridlines: true }, dates, {
    gridlines: false,
  });
  const found = texts(svg).filter((t) => t.text.startsWith("2024"));
  expect(found.map((t) => t.text)).toEqual([
    "2024-01-01",
    "2024-05-01",
    "2024-09-01",
  ]);
  expect(linesOf(svg, "majorGridlines").map((l) => l.x1)).toEqual([
    found[1].x,
    found[2].x,
  ]);
  expect(linesOf(svg, "minorGridlines")).toHaveLength(9);
});

test("both category axes can be date axes, each with its own dates", () => {
  const dates = [day(2024, 1, 1), day(2024, 1, 2), day(2024, 1, 5)];
  const svg = twoDated({ date: {} }, dates, {
    categoryDates: {
      values: [day(2023, 6, 9), day(2023, 6, 1), day(2023, 6, 2)],
      format: "yyyy-mm-dd",
    },
    categoryAxisOptions: { date: {} },
  });
  const bars = barsOf(svg);
  expect((bars[2].x - bars[0].x) / (bars[1].x - bars[0].x)).toBeCloseTo(8, 0);
  // the second value is the first date's
  expect(bars[0].height).toBeCloseTo(bars[2].height * 2, 0);
  const [a, b, c] = dots(svg);
  expect((c.cx - a.cx) / (b.cx - a.cx)).toBeCloseTo(4, 0);
  expect(b.cy).toBeLessThan(a.cy);
});

test("the value axis crosses the secondary dates at a date", () => {
  const dates = [day(2024, 1, 1), day(2024, 1, 11)];
  const svg = twoDated(
    { date: { baseUnit: "days" }, crossesAt: day(2024, 1, 6) },
    dates
  );
  const plot = plotOf(svg);
  expect(linesOf(svg, "secondaryValueAxis")[0].x1).toBeCloseTo(
    plot.x + plot.width / 2,
    0
  );
});

test("dates drawn as categories have no place for a crossing date", () => {
  const dates = [day(2024, 1, 1), day(2024, 1, 11)];
  const table = { dataTable: {} };
  const at = (crossesAt) =>
    dated(dates, undefined, {
      ...table,
      categoryAxisOptions: { date: {}, crossesAt },
    });
  expect(at(dates[1])).toBe(at(undefined));
});

const cell = (v, fa = "General") => ({ v, m: String(v), ct: { fa, t: "n" } });
const text = (v) => ({ v, m: v, ct: { fa: "General", t: "g" } });

test("the cells give the dates; texts make a text axis; edits keep it all", () => {
  const ctx = {
    currentSheetId: "1",
    allowEdit: true,
    config: {},
    luckysheetfile: [
      {
        id: "1",
        name: "S",
        config: {},
        data: [
          [text("Day"), text("A")],
          [cell(45292, "yyyy-mm-dd"), cell(5)],
          [cell(45299, "yyyy-mm-dd"), cell(8)],
        ],
      },
    ],
  };
  const range = { sheetId: "1", row: [0, 2], column: [0, 1] };
  const { id } = insertChart(ctx, { type: "line", range });
  const live = () => ctx.luckysheetfile[0].charts[0];
  live().series[0].categories = { sheetId: "1", row: [1, 2], column: [0, 0] };
  live().series[0].values = { sheetId: "1", row: [1, 2], column: [1, 1] };
  const settings = {
    valueAxis: { labelPosition: "high" },
    categoryAxisOptions: { date: { baseUnit: "days" }, labelPosition: "none" },
    secondaryCategoryAxis: { visible: true, reversed: true },
  };
  Object.assign(live(), settings);
  expect(resolveChartModel(ctx, live()).categoryDates).toEqual({
    values: [45292, 45299],
    format: "yyyy-mm-dd",
  });
  setChartType(ctx, id, "column");
  setChartSource(ctx, id, range);
  expect(live()).toMatchObject(settings);
  expect(pasteChart(ctx, live())).toMatchObject(settings);
  live().secondaryCategoryAxis.date = { baseUnit: "months" };
  live().series.push({
    ...live().series[0],
    categories: { sheetId: "1", row: [1, 2], column: [0, 0] },
    secondary: true,
  });
  expect(resolveChartModel(ctx, live()).secondaryCategoryDates).toEqual({
    values: [45292, 45299],
    format: "yyyy-mm-dd",
  });
  live().series.pop();
  live().series[0].categories = { sheetId: "1", row: [0, 2], column: [0, 0] };
  expect(resolveChartModel(ctx, live()).categoryDates).toBeUndefined();
});
