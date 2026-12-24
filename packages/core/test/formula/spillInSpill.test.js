import { cell, input, makeContext, value, values } from "./helpers";
import {
  cellAt,
  makeHost,
  snapshot,
  type,
  val,
} from "../editing/historyHarness";
import { calculateNow, setCalcSettings } from "../../src/modules/calculation";
import { fillSelectionFromEdge } from "../../src/modules/dropCell";

// Microsoft, "How to correct a #SPILL! error": the formula whose spill range
// is not blank shows #SPILL!, here the one entered first.
test("a formula entered in the spill of another one spills", () => {
  const ctx = makeContext();
  input(ctx, "D1", "=SEQUENCE(3,1)");
  input(ctx, "D2", "=SEQUENCE(3,1,7)");
  expect(values(ctx, "D1", "D5")).toEqual([
    ["#SPILL!"],
    [7],
    [8],
    [9],
    [undefined],
  ]);
  expect(cell(ctx, "D3").spillFrom).toEqual({ dr: 1, dc: 0 });
  // the first one spills again when the second one goes
  input(ctx, "D2", "");
  expect(values(ctx, "D1", "D4")).toEqual([[1], [2], [3], [undefined]]);
});

test("cells that read either spill follow", () => {
  const ctx = makeContext();
  input(ctx, "F1", "=SUM(A1:C6)");
  input(ctx, "G1", "=C2");
  input(ctx, "A1", "=SEQUENCE(3,3)");
  expect(value(ctx, "F1")).toBe(45);
  input(ctx, "B2", "=SEQUENCE(2,1,10)");
  expect(values(ctx, "A1", "C3")).toEqual([
    ["#SPILL!", undefined, undefined],
    [undefined, 10, undefined],
    [undefined, 11, undefined],
  ]);
  expect(value(ctx, "F1")).toBe("#SPILL!");
  expect(value(ctx, "G1")).toBe(0);
});

test("a formula beside a spill still cannot write into it", () => {
  const ctx = makeContext();
  input(ctx, "B1", "=SEQUENCE(3,1)");
  input(ctx, "A2", "=SEQUENCE(1,3)");
  expect(values(ctx, "B1", "B3")).toEqual([[1], [2], [3]]);
  expect(value(ctx, "A2")).toBe("#SPILL!");
});

test("undo and redo bring back either state", () => {
  const host = makeHost();
  type(host, "B1", "=SEQUENCE(3,1)");
  const before = snapshot(host.ctx);
  type(host, "B2", "=SEQUENCE(3,1,7)");
  const after = snapshot(host.ctx);
  expect(["B1", "B2", "B3", "B4"].map((a) => val(host.ctx, a))).toEqual([
    "#SPILL!",
    7,
    8,
    9,
  ]);
  host.undo();
  expect(snapshot(host.ctx)).toEqual(before);
  host.redo();
  expect(snapshot(host.ctx)).toEqual(after);
});

test("values filled from a spill are values of their own at once", () => {
  const host = makeHost();
  type(host, "A1", "=SEQUENCE(2,3)");
  type(host, "F5", "=SUM(C:C)");
  expect(val(host.ctx, "F5")).toBe(9);
  host.select("B1", "D2");
  host.act((d) => fillSelectionFromEdge(d, "right"));
  expect(cellAt(host.ctx, "C1")).toEqual({
    v: 2,
    m: "2",
    ct: { fa: "General", t: "n" },
  });
  expect(val(host.ctx, "A1")).toBe("#SPILL!");
  expect(val(host.ctx, "F5")).toBe(7);
});

test("F9 writes the changed cells of a spill and leaves the others", () => {
  const host = makeHost();
  host.act((d) => {
    setCalcSettings(d, { mode: "manual" });
  });
  type(host, "D5", "=A1:C1");
  type(host, "C1", "5");
  host.act((d) => calculateNow(d));
  expect(["D5", "E5", "F5"].map((a) => val(host.ctx, a))).toEqual([0, 0, 5]);
});

test("an array formula replaces a formula in a cell", () => {
  const host = makeHost();
  type(host, "A1", "8");
  type(host, "C1", "=A1*2");
  type(host, "E1", "=SUM(C:C)");
  const before = snapshot(host.ctx);
  type(host, "C1", "=SEQUENCE(3,1,A1)");
  expect(cellAt(host.ctx, "C1").f).toBe("=SEQUENCE(3,1,A1)");
  const shown = () => ["C1", "C2", "C3", "E1"].map((a) => val(host.ctx, a));
  expect(shown()).toEqual([8, 9, 10, 27]);
  host.undo();
  expect(snapshot(host.ctx)).toEqual(before);
  host.redo();
  expect(shown()).toEqual([8, 9, 10, 27]);
  type(host, "A1", "1");
  expect(shown()).toEqual([1, 2, 3, 6]);
  type(host, "C1", "=A1");
  expect(shown()).toEqual([1, undefined, undefined, 1]);
});

test("a formula entered over an array clears what that one spilled", () => {
  const host = makeHost();
  type(host, "B2", "=SEQUENCE(4,2)");
  type(host, "B2", "=SEQUENCE(2,3)");
  const row = (r) => ["B", "C", "D"].map((c) => val(host.ctx, c + r));
  expect([2, 3, 4].map(row)).toEqual([
    [1, 2, 3],
    [4, 5, 6],
    [undefined, undefined, undefined],
  ]);
  expect(cellAt(host.ctx, "B2").spill).toEqual({ rs: 2, cs: 3 });
  type(host, "B2", "=SEQUENCE(1,3,7)");
  expect([2, 3].map(row)).toEqual([
    [7, 8, 9],
    [undefined, undefined, undefined],
  ]);
});

test("a formula that blocks an array it reads sees the array gone", () => {
  const host = makeHost();
  type(host, "B2", "=SEQUENCE(3,2)");
  type(host, "C2", "=COUNTA(B4:E5)");
  expect(val(host.ctx, "B2")).toBe("#SPILL!");
  expect(val(host.ctx, "C2")).toBe(0);
});

test("formulas filled over an array clear what it spilled", () => {
  const host = makeHost();
  type(host, "B2", "=E1:F2");
  type(host, "B4", "=SEQUENCE(2,4)");
  host.select("B2", "B5");
  host.act((d) => fillSelectionFromEdge(d, "down"));
  ["D4", "E4", "D5", "E5"].forEach((a1) =>
    expect(cellAt(host.ctx, a1)).toBeNull()
  );
});
