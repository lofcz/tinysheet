import { makeHost, type, val } from "../editing/historyHarness";
import {
  calculateNow,
  isCalculationPending,
  setCalcSettings,
} from "../../src/modules/calculation";

// With manual calculation undo brings back results of an earlier state; the
// next F9 calculates them again.
test("F9 after undo calculates what undo brought back", () => {
  const host = makeHost();
  type(host, "A1", "1");
  type(host, "B1", "=A1*2");
  host.act((d) => {
    setCalcSettings(d, { mode: "manual" });
  });
  type(host, "A1", "5");
  host.act((d) => calculateNow(d));
  expect(val(host.ctx, "B1")).toBe(10);
  expect(isCalculationPending(host.ctx)).toBe(false);
  host.undo();
  expect(val(host.ctx, "B1")).toBe(2);
  expect(isCalculationPending(host.ctx)).toBe(true);
  host.act((d) => calculateNow(d));
  expect(val(host.ctx, "B1")).toBe(10);
});

test("F9 after undo of an entry follows the entry", () => {
  const host = makeHost();
  type(host, "A1", "1");
  type(host, "B1", "=A1*2");
  host.act((d) => {
    setCalcSettings(d, { mode: "manual" });
  });
  type(host, "A1", "5");
  host.act((d) => calculateNow(d), { noHistory: true });
  host.undo();
  expect(val(host.ctx, "A1")).toBe(1);
  host.act((d) => calculateNow(d));
  expect(val(host.ctx, "B1")).toBe(2);
});
