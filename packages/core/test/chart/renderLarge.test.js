// Charts over whole columns and long cell texts.
import { CHART_TYPES, renderChartSvg } from "../../src";

const LIMIT_MS = 5000;

function timed(run) {
  const start = performance.now();
  const out = run();
  expect(performance.now() - start).toBeLessThan(LIMIT_MS);
  return out;
}

const numbers = (n) => Array.from({ length: n }, (_, i) => (i % 7) + 1);

test.each(CHART_TYPES)(
  "%s: more points than a call takes arguments",
  (type) => {
    const values = numbers(150000);
    const svg = renderChartSvg(
      {
        type,
        dataLabels: true,
        categories: [],
        series: [{ name: "s", color: "#4472C4", values, xValues: values }],
      },
      400,
      300
    );
    expect(svg.startsWith("<svg")).toBe(true);
  }
);

test("labels as long as a cell can hold are shortened in linear time", () => {
  const long = "W".repeat(32767);
  const svg = timed(() =>
    renderChartSvg(
      {
        type: "column",
        categories: new Array(60).fill(long),
        series: [{ name: long, color: "#4472C4", values: numbers(60) }],
      },
      400,
      300
    )
  );
  expect(svg).toMatch(/>W+…<\/text>/);
  expect(svg.length).toBeLessThan(100000);
});

test("labels on the last point only do not search it for every point", () => {
  const values = [...numbers(60000), null, null];
  const svg = timed(() =>
    renderChartSvg(
      {
        type: "line",
        markers: false,
        legend: "none",
        dataLabels: true,
        dataLabelOptions: { lastPointOnly: true, showSeriesName: true },
        categories: [],
        series: [{ name: "last one", color: "#4472C4", values }],
      },
      400,
      300
    )
  );
  expect(svg.match(/last one/g)).toHaveLength(1);
});
