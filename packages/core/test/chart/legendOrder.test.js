import { renderChartSvg } from "../../src";

// The order of legend entries in Excel, by chart type, stacking and axis:
// https://peltiertech.com/order-series-legend-entries-excel-charts/

/** Names in the legend as they are listed, with the colour beside each. */
const legend = (extra, series = "abc") => {
  const list = Array.from(series, (name, i) => ({
    name,
    color: `#00000${i + 1}`,
    values: [i + 1, 2],
    ...extra.each?.[name],
  }));
  const svg = renderChartSvg(
    { categories: ["x", "y"], legend: "right", ...extra, series: list },
    500,
    300
  );
  const body = /<g data-chart-el="legend"[^>]*>(.*?)<\/g>/s.exec(svg)[1];
  const entries = Array.from(
    body.matchAll(
      /(#00000\d)[^#]*?(?:#00000\d[^#]*?)?<text x="([\d.]+)" y="([\d.]+)"[^>]*>(?:<title>[^<]*<\/title>)?([^<]*)</g
    )
  ).map((m) => ({ color: m[1], x: +m[2], y: +m[3], name: m[4] }));
  // each entry has its own series' colour
  entries.forEach((e) => {
    const s = list.find((x) => x.name === e.name);
    if (s) expect(e.color).toBe(s.color);
  });
  return entries
    .sort((a, b) => a.y - b.y || a.x - b.x)
    .map((e) => e.name)
    .join("");
};
const STACKED = ["stacked", "percentStacked"];

test("stacked columns and areas are listed as they are stacked", () => {
  ["column", "area"].forEach((type) =>
    STACKED.forEach((grouping) => {
      expect(legend({ type, grouping })).toBe("cba");
      expect(legend({ type, grouping, legend: "left" })).toBe("cba");
      // above and below from the first series on
      expect(legend({ type, grouping, legend: "top" })).toBe("abc");
      expect(legend({ type, grouping, legend: "bottom" })).toBe("abc");
    })
  );
});

test("what is not stacked keeps the order of the series", () => {
  ["column", "area", "line", "combo"].forEach((type) =>
    expect(legend({ type, grouping: "clustered" })).toBe("abc")
  );
  expect(legend({ type: "column" })).toBe("abc");
});

test("reversed axes do not turn the legend of a column chart", () => {
  const reversed = {
    valueAxis: { reversed: true },
    categoryAxisOptions: { reversed: true },
  };
  expect(legend({ type: "column", grouping: "stacked", ...reversed })).toBe(
    "cba"
  );
  expect(legend({ type: "column", ...reversed })).toBe("abc");
});

test("stacked bars are listed from the left", () => {
  STACKED.forEach((grouping) =>
    expect(legend({ type: "bar", grouping })).toBe("abc")
  );
});

test("each chart type and axis is a stack of its own", () => {
  const combo = { type: "combo", grouping: "stacked" };
  // a line over the columns is last, wherever it is in the data
  expect(legend({ ...combo, each: { c: { type: "line" } } })).toBe("bac");
  expect(legend({ ...combo, each: { a: { type: "line" } } })).toBe("cba");
  expect(
    legend(
      { ...combo, each: { a: { type: "line" }, d: { type: "area" } } },
      "abcd"
    )
  ).toBe("dcba");
  // the primary axis is before the secondary one
  const secondary = { b: { secondary: true }, c: { secondary: true } };
  expect(
    legend({ type: "column", grouping: "stacked", each: secondary }, "abcd")
  ).toBe("dacb");
});

test("types that are not stacked are listed by type and axis", () => {
  const combo = { type: "combo", grouping: "clustered" };
  const each = { a: { type: "line" }, b: { type: "area" } };
  ["right", "left", "top", "bottom"].forEach((position) =>
    expect(legend({ ...combo, legend: position, each }, "abcd")).toBe("bcda")
  );
  const secondary = { a: { secondary: true } };
  expect(legend({ type: "column", each: secondary })).toBe("bca");
  // above a stack: by type as well, but from its first series on
  expect(
    legend({ ...combo, grouping: "stacked", legend: "top", each }, "abcd")
  ).toBe("bcda");
});

test("a stacked line chart is listed from the top line down", () => {
  STACKED.forEach((grouping) =>
    expect(legend({ type: "line", grouping })).toBe("cba")
  );
  expect(legend({ type: "line", grouping: "stacked", legend: "top" })).toBe(
    "abc"
  );
});

test("only the groups that are stacked are listed backwards", () => {
  const chart = {
    type: "combo",
    grouping: "stacked",
    groupings: { line: "clustered" },
    each: { c: { type: "line" }, d: { type: "line" } },
  };
  expect(legend(chart, "abcd")).toBe("bacd");
});

test("deleted entries are not listed", () => {
  expect(legend({ type: "column", each: { b: { legendHidden: true } } })).toBe(
    "ac"
  );
  const trendlines = [{ type: "linear", name: "t", legendHidden: true }];
  expect(legend({ type: "line", each: { a: { trendlines } } })).toBe("abc");
  const pie = {
    type: "pie",
    hiddenLegendPoints: [1],
    categories: ["p", "q", "r"],
    each: {
      a: { values: [1, 2, 3], pointColors: ["#000001", "#000002", "#000003"] },
    },
  };
  expect(legend(pie, "a")).toBe("pr");
  // the points keep their entries when others are filtered
  expect(legend({ ...pie, hiddenPoints: [true] }, "a")).toBe("r");
});

test("trendlines stay below the series, filtered series are left out", () => {
  const each = { a: { trendlines: [{ type: "linear", name: "t" }] } };
  expect(legend({ type: "column", each })).toBe("abct");
  expect(
    legend({
      type: "column",
      grouping: "stacked",
      each: { b: { hidden: true } },
    })
  ).toBe("ca");
});

test("one series with a colour for each point lists its points", () => {
  const each = { a: { pointColors: ["#000001", "#000002"] } };
  const chart = { type: "column", grouping: "stacked", varyColors: true };
  expect(legend({ ...chart, each }, "a")).toBe("xy");
});
