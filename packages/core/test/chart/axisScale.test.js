import { computeAxisScale, formatAxisTick } from "../../src";

const labels = (scale) => scale.ticks.map((t) => formatAxisTick(t, scale.step));

test("a major unit is kept when it makes many ticks", () => {
  const auto = computeAxisScale(0, 100, { majorUnit: 1 });
  expect(auto.step).toBe(1);
  expect(auto.max).toBeGreaterThanOrEqual(105);
  const fixed = computeAxisScale(0, 100, { min: 0, max: 100, majorUnit: 1 });
  expect(fixed.max).toBe(100);
  expect(fixed.ticks).toHaveLength(101);
  expect(fixed.ticks[100]).toBe(100);
});

test("a major unit far too small still covers the data", () => {
  const scale = computeAxisScale(0, 100, { majorUnit: 1e-7 });
  expect(scale.max).toBeGreaterThanOrEqual(100);
  expect(scale.ticks.length).toBeLessThanOrEqual(1000);
});

test("very small values get an axis of their own size", () => {
  const scale = computeAxisScale(0, 3e-13);
  expect(scale.min).toBe(0);
  expect(scale.max).toBe(3.5e-13);
  expect(scale.ticks).toHaveLength(8);
  expect(labels(scale).slice(0, 3)).toEqual(["0", "5E-14", "1E-13"]);
  const nano = computeAxisScale(0, 6e-8);
  expect(nano.ticks.slice(0, 3)).toEqual([0, 1e-8, 2e-8]);
});

test("very large values keep steps of 1, 2 or 5", () => {
  const scale = computeAxisScale(0, 1e300);
  expect(scale.step).toBe(2e299);
  expect(scale.ticks).toHaveLength(7);
  expect(labels(computeAxisScale(0, 2e22))[2]).toBe("1E+22");
});
