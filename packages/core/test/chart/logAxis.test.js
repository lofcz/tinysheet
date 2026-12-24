import {
  axisFraction,
  computeAxisScale,
  renderChartSvg,
  resolveChartModel,
} from "../../src";

const log = (min, max, more) =>
  computeAxisScale(min, max, { logBase: 10, ...more });

test("a logarithmic axis runs over the powers around the data", () => {
  expect(log(5, 5000).ticks).toEqual([1, 10, 100, 1000, 10000]);
  expect(log(10, 1000).ticks).toEqual([10, 100, 1000]);
  expect(log(0.02, 3).ticks).toEqual([0.01, 0.1, 1, 10]);
  expect(computeAxisScale(3, 30, { logBase: 2 }).ticks).toEqual([
    2, 4, 8, 16, 32,
  ]);
});

test("each power takes the same room", () => {
  const scale = log(1, 10000);
  expect([1, 10, 100, 10000].map((v) => axisFraction(scale, v))).toEqual([
    0, 0.25, 0.5, 1,
  ]);
  // zero and less lie on the axis' end
  expect(axisFraction(scale, 0)).toBe(0);
  expect(axisFraction(scale, -5)).toBe(0);
});

test("explicit bounds are kept, those of zero or less are not used", () => {
  const own = log(5, 5000, { min: 2, max: 8000 });
  expect([own.min, own.max]).toEqual([2, 8000]);
  expect(log(5, 5000, { min: 0 }).min).toBe(1);
  expect(log(0, 500).min).toBe(1);
  expect(log(-5, -1).min).toBeGreaterThan(0);
});

test("a base Excel does not allow is no logarithmic scale", () => {
  [1, 0, -10, 1001, NaN].forEach((logBase) =>
    expect(computeAxisScale(0, 100, { logBase }).logBase).toBeUndefined()
  );
});

test("a logarithmic axis over the whole number range has few ticks", () => {
  const scale = computeAxisScale(1e-300, 1e300, { logBase: 2 });
  expect(scale.ticks.length).toBeLessThan(30);
  expect(scale.ticks.every(Number.isFinite)).toBe(true);
  expect(scale.max).toBeGreaterThanOrEqual(1e300);
});

const heights = (svg) =>
  Array.from(svg.matchAll(/<rect [^>]*height="([\d.]+)" fill="#123456"/g)).map(
    (m) => Number(m[1])
  );
const texts = (svg) =>
  Array.from(svg.matchAll(/>([^<>]+)<\/text>/g)).map((m) => m[1]);

test("columns of a logarithmic chart grow by powers", () => {
  const svg = renderChartSvg(
    {
      type: "column",
      legend: "none",
      categories: ["a", "b", "c"],
      valueAxis: { logBase: 10, min: 1 },
      series: [{ name: "s", color: "#123456", values: [10, 100, 1000] }],
    },
    400,
    300
  );
  const [a, b, c] = heights(svg);
  expect(b).toBeCloseTo(2 * a, 1);
  expect(c).toBeCloseTo(3 * a, 1);
  expect(texts(svg)).toEqual(expect.arrayContaining(["1", "10", "1000"]));
});

test("a scatter chart takes the bounds of its X axis", () => {
  const chart = {
    id: "c",
    type: "scatter",
    legend: "none",
    series: [
      { values: null, cache: { values: [1, 2], categories: ["5", "6"] } },
    ],
    categoryAxisScale: { min: 4, max: 8, majorUnit: 2 },
    left: 0,
    top: 0,
    width: 400,
    height: 300,
  };
  const model = resolveChartModel({ luckysheetfile: [] }, chart);
  expect(texts(renderChartSvg(model, 400, 300)).slice(-3)).toEqual([
    "4",
    "6",
    "8",
  ]);
});

test("a 100% axis takes explicit bounds and unit", () => {
  const svg = renderChartSvg(
    {
      type: "column",
      grouping: "percentStacked",
      legend: "none",
      categories: ["a"],
      valueAxis: { min: 0.5, max: 1, majorUnit: 0.25 },
      series: [
        { name: "s", color: "#123456", values: [3] },
        { name: "t", color: "#654321", values: [1] },
      ],
    },
    400,
    300
  );
  expect(texts(svg).filter((t) => t.endsWith("%"))).toEqual([
    "50%",
    "75%",
    "100%",
  ]);
});
