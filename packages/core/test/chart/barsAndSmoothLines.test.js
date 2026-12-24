import {
  insertChart,
  pasteChart,
  renderChartSvg,
  resolveChartModel,
  setChartSource,
  switchChartRowColumn,
} from "../../src";

const bars = (svg) =>
  Array.from(
    svg.matchAll(
      /<rect x="([\d.-]+)" y="[\d.-]+" width="([\d.]+)" height="[\d.]+" fill="(#0000\d\d)"/g
    )
  ).map((m) => ({ x: Number(m[1]), w: Number(m[2]), color: m[3] }));

const draw = (extra, series = 2) =>
  renderChartSvg(
    {
      type: "column",
      legend: "none",
      categories: ["a", "b"],
      series: Array.from({ length: series }, (_, i) => ({
        name: "s",
        color: `#00000${i + 1}`,
        values: [3, 5],
      })),
      ...extra,
    },
    400,
    300
  );
const plotWidth = (svg) =>
  Number(/width="([\d.]+)"[^>]*data-chart-el="plotArea"/.exec(svg)[1]);

test("the gap is a share of a bar's width", () => {
  [0, 50, 150, 500].forEach((gapWidth) => {
    const svg = draw({ gapWidth });
    const [a, b] = bars(svg);
    expect(a.w * (2 + gapWidth / 100)).toBeCloseTo(plotWidth(svg) / 2, 0);
    // the next category is one band on
    expect(b.x - a.x).toBeCloseTo(plotWidth(svg) / 2, 0);
  });
  expect(draw({ gapWidth: 150 })).toBe(draw());
});

test("overlap moves the bars of a category over each other", () => {
  const step = (overlap) => {
    const all = bars(draw({ overlap }));
    return (all[2].x - all[0].x) / all[0].w;
  };
  expect(step(0)).toBeCloseTo(1, 1);
  expect(step(100)).toBeCloseTo(0, 1);
  expect(step(25)).toBeCloseTo(0.75, 1);
  expect(step(-100)).toBeCloseTo(2, 1);
  expect(draw({ overlap: 0 })).toBe(draw());
  const stacked = { grouping: "stacked" };
  expect(draw({ ...stacked, overlap: 100 })).toBe(draw(stacked));
  const all = bars(draw({ ...stacked, overlap: 0 }));
  expect(all[2].x - all[0].x).toBeCloseTo(all[0].w, 1);
});

test("values past the format's limits are held at them", () => {
  expect(draw({ gapWidth: 9999 })).toBe(draw({ gapWidth: 500 }));
  expect(draw({ gapWidth: -5 })).toBe(draw({ gapWidth: 0 }));
  expect(draw({ overlap: 900 })).toBe(draw({ overlap: 100 }));
  expect(draw({ gapWidth: NaN })).toBe(draw());
});

test("the secondary axis has its own gap", () => {
  const series = [
    { name: "a", color: "#000001", values: [1, 2] },
    { name: "b", color: "#000002", values: [1, 2], secondary: true },
  ];
  const [a, , b] = bars(draw({ series, gapWidth: 0, secondaryGapWidth: 300 }));
  expect(a.w / b.w).toBeCloseTo(4, 1);
});

const path = (svg) => /<path d="([^"]*)"/.exec(svg)[1];
const line = (series, extra) =>
  path(
    renderChartSvg(
      {
        type: "line",
        legend: "none",
        categories: [],
        series: [{ name: "s", color: "#000000", ...series }],
        ...extra,
      },
      400,
      300
    )
  );

test("a smoothed line is curved and runs through every point", () => {
  const values = [1, 5, 2, 4];
  const straight = line({ values });
  const smooth = line({ values, smooth: true });
  expect(smooth.replace(/[^A-Z]/g, "")).toBe("MCCC");
  const ends = smooth
    .split(/(?=[MC])/)
    .map((c) => c.trim().slice(1).split(" ").slice(-2).join(" "));
  expect(ends).toEqual(
    straight.split(/(?=[ML])/).map((c) => c.trim().slice(1))
  );
  // points on a line stay on it
  const nums = line({ values: [1, 2, 3], smooth: true })
    .replace(/[MC]/g, "")
    .split(" ")
    .map(Number);
  const slope = (nums[7] - nums[1]) / (nums[6] - nums[0]);
  for (let i = 0; i < nums.length; i += 2)
    expect(nums[i + 1]).toBeCloseTo(nums[1] + slope * (nums[i] - nums[0]), 0);
});

test("a smoothed line breaks at gaps, scatter lines curve too", () => {
  const values = [1, 5, null, 4, 2];
  expect(line({ values, smooth: true }).replace(/[^A-Z]/g, "")).toBe("MCMC");
  const scatter = line(
    { values: [1, 5, 2], xValues: [1, 2, 4], smooth: true },
    { type: "scatter", scatterLines: true }
  );
  expect(scatter.replace(/[^A-Z]/g, "")).toBe("MCC");
});

const cell = (v) => ({ v, m: String(v), ct: { fa: "General", t: "n" } });
const context = () => ({
  currentSheetId: "1",
  allowEdit: true,
  config: {},
  luckysheetfile: [
    {
      id: "1",
      name: "S",
      config: {},
      data: [
        [cell(1), cell(2), cell(3)],
        [cell(4), cell(5), cell(6)],
        [cell(7), cell(8), cell(9)],
      ],
    },
  ],
});

test("the settings stay when the chart is edited and copied", () => {
  const ctx = context();
  const range = { sheetId: "1", row: [0, 2], column: [0, 2] };
  const chart = insertChart(ctx, { type: "line", range });
  chart.series[0].smooth = true;
  chart.gapWidth = 80;
  chart.overlap = -20;
  setChartSource(ctx, chart.id, range);
  switchChartRowColumn(ctx, chart.id);
  const live = ctx.luckysheetfile[0].charts[0];
  expect(live.series[0].smooth).toBe(true);
  const copy = pasteChart(ctx, live);
  expect([copy.series[0].smooth, copy.gapWidth, copy.overlap]).toEqual([
    true,
    80,
    -20,
  ]);
  const model = resolveChartModel(ctx, copy);
  expect([model.series[0].smooth, model.gapWidth, model.overlap]).toEqual([
    true,
    80,
    -20,
  ]);
});
