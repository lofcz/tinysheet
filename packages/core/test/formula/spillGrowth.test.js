import { cell, input, makeContext, values } from "./helpers";
import { calculateNow, setCalcSettings } from "../../src/modules/calculation";

// The sheet has 12 rows: it grows for the array, whose cells show #SPILL!
// until then.
test("an array that read a blank cell follows a spill the sheet grows for", () => {
  const ctx = makeContext();
  input(ctx, "D1", "=A12:B12");
  expect(values(ctx, "D1", "E1")).toEqual([[0, 0]]);
  input(ctx, "B12", "=SEQUENCE(3,1,0)");
  expect(ctx.luckysheetfile[0].data.length).toBeGreaterThan(12);
  expect(values(ctx, "B12", "B14")).toEqual([[0], [1], [2]]);
  expect(values(ctx, "D1", "E1")).toEqual([[0, 0]]);
});

test.each([
  ["30", 30],
  ["=10*3", 30],
])("an array grows the sheet by the number just entered (%s)", (text, n) => {
  const ctx = makeContext();
  input(ctx, "A1", "2");
  input(ctx, "D1", "=SEQUENCE(A1)");
  input(ctx, "F1", "=SUM(D:D)");
  input(ctx, "A1", text);
  expect(values(ctx, "D1", "D2")).toEqual([[1], [2]]);
  expect(values(ctx, "D30", "D31")).toEqual([[n], [undefined]]);
  expect(values(ctx, "F1", "F1")).toEqual([[465]]);
});

test("everything that reads the entered cell follows, too", () => {
  const ctx = makeContext();
  input(ctx, "A1", "2");
  input(ctx, "B1", "=A1*2");
  input(ctx, "D1", "=SEQUENCE(A1)");
  input(ctx, "A1", "30");
  expect(values(ctx, "A1", "B1")).toEqual([[30, 60]]);
});

test("an array replaces a formula when the sheet grows for it", () => {
  const ctx = makeContext();
  input(ctx, "C1", "8");
  input(ctx, "D1", "=C1*2");
  input(ctx, "E1", "=D1");
  input(ctx, "D1", "=SEQUENCE(30,1,C1)");
  expect(cell(ctx, "D1").f).toBe("=SEQUENCE(30,1,C1)");
  expect(values(ctx, "D1", "D2")).toEqual([[8], [9]]);
  expect(values(ctx, "D30", "D30")).toEqual([[37]]);
  expect(values(ctx, "E1", "E1")).toEqual([[8]]);
  input(ctx, "C1", "10");
  expect(values(ctx, "D1", "E1")).toEqual([[10, 10]]);
  expect(values(ctx, "D30", "D30")).toEqual([[39]]);
});

test("a formula that makes an array grow the sheet stays a formula", () => {
  const ctx = makeContext();
  input(ctx, "B1", "2");
  input(ctx, "A1", "=B1");
  input(ctx, "D1", "=SEQUENCE(A1)");
  input(ctx, "A1", "=B1*15");
  expect(cell(ctx, "A1")).toMatchObject({ f: "=B1*15", v: 30, m: "30" });
  input(ctx, "B1", "1");
  expect(values(ctx, "A1", "A1")).toEqual([[15]]);
  expect(values(ctx, "D15", "D16")).toEqual([[15], [undefined]]);
});

test("F9 grows the sheet and reaches what reads an array", () => {
  const ctx = makeContext();
  input(ctx, "A1", "2");
  input(ctx, "D1", "=SEQUENCE(A1)");
  input(ctx, "F1", "=D4");
  input(ctx, "G1", "=SUM(D:D)");
  setCalcSettings(ctx, { mode: "manual" });
  input(ctx, "A1", "5");
  expect(values(ctx, "F1", "G1")).toEqual([[0, 3]]);
  calculateNow(ctx);
  expect(values(ctx, "F1", "G1")).toEqual([[4, 15]]);
  input(ctx, "A1", "30");
  calculateNow(ctx);
  expect(values(ctx, "D30", "D30")).toEqual([[30]]);
  expect(values(ctx, "F1", "G1")).toEqual([[4, 465]]);
});

test("references past the edge stay as they are when the sheet grows", () => {
  const ctx = makeContext();
  input(ctx, "F1", "=SUM(A1:A20)");
  input(ctx, "A10", "=SEQUENCE(5)");
  expect(cell(ctx, "F1")).toMatchObject({ f: "=SUM(A1:A20)", v: 15 });
  input(ctx, "C11", "=SORT(E1:E15)");
  expect(cell(ctx, "C11").f).toBe("=SORT(E1:E15)");
});
