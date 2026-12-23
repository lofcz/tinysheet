// Trendlines over X values far from zero (dates) or far below one.
import { fitTrendline } from "../../src";

const near = (fit, xs, ys) =>
  xs.forEach((x, i) => expect(fit.predict(x)).toBeCloseTo(ys[i], 5));

const dates = Array.from({ length: 12 }, (_, i) => 45000 + i);

test.each([2, 3, 4, 5, 6])("polynomial of order %i over dates", (order) => {
  const ys = dates.map((x) => ((x - 45005) / 3) ** order + 7);
  const fit = fitTrendline({ type: "polynomial", order }, dates, ys);
  near(fit, dates, ys);
  expect(fit.rSquared).toBeCloseTo(1);
});

test("exponential and power fits over dates", () => {
  const growth = dates.map((x) => 5 * Math.exp((x - 45000) / 4));
  near(fitTrendline({ type: "exponential" }, dates, growth), dates, growth);
  const power = dates.map((x) => (x / 45000) ** 30);
  near(fitTrendline({ type: "power" }, dates, power), dates, power);
});

test("small X values have a trendline too", () => {
  const fit = fitTrendline({ type: "linear" }, [1e-8, 2e-8, 3e-8], [1, 2, 3]);
  expect(fit.predict(4e-8)).toBeCloseTo(4);
});

test("points that share one X value have none", () => {
  expect(fitTrendline({ type: "linear" }, [2, 2, 2], [1, 2, 3])).toBeNull();
});
