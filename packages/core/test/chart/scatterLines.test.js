import { renderChartSvg } from "../../src";

const scatter = (series) =>
  renderChartSvg(
    {
      type: "scatter",
      scatterLines: true,
      legend: "none",
      categories: [],
      series: series.map((s) => ({ name: "s", color: "#4472C4", ...s })),
    },
    400,
    300
  );
const moves = (svg) => /<path d="([^"]*)"/.exec(svg)[1].replace(/[^ML]/g, "");

test("a scatter line breaks at an empty cell, as a line chart's does", () => {
  const values = [1, null, 3, 4];
  const xValues = [1, 2, 3, 4];
  expect(moves(scatter([{ xValues, values }]))).toBe("MML");
  expect(moves(scatter([{ xValues, values, connect: [false, true] }]))).toBe(
    "MLL"
  );
});

test("forecasts of several series do not add up on the X axis", () => {
  const one = {
    xValues: [1, 2, 3],
    values: [1, 2, 3],
    trendlines: [{ type: "linear", forward: 2 }],
  };
  const texts = (svg) => svg.match(/>[^<]*<\/text>/g);
  expect(texts(scatter([one, one, one]))).toEqual(texts(scatter([one])));
});
