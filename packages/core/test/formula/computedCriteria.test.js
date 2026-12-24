import { input, makeContext, value } from "./helpers";
import { saveDefinedName } from "../../src/modules/names";

// Microsoft, "Filter by using advanced criteria", criteria created as the
// result of a formula: the label of the criterion is empty or no label of the
// list, and the formula refers to the first record by a relative reference.
// DSUM (Microsoft, "DSUM function") takes the same criteria.

function database() {
  const ctx = makeContext({ rows: 20, cols: 10 });
  const rows = [
    ["Type", "Salesperson", "Sales"],
    ["Beverages", "Suyama", "5122"],
    ["Meat", "Davolio", "450"],
    ["produce", "Buchanan", "6328"],
    ["Produce", "Davolio", "6544"],
  ];
  rows.forEach((row, r) =>
    row.forEach((v, c) => input(ctx, `${"ABC"[c]}${r + 6}`, v))
  );
  return ctx;
}

test("a formula in the criteria is calculated for every record", () => {
  const ctx = database();
  input(ctx, "E1", "Calculated Average");
  input(ctx, "E2", "=C7>AVERAGE($C$7:$C$10)");
  input(ctx, "G1", '=DSUM(A6:C10,"Sales",E1:E2)');
  input(ctx, "G2", '=DCOUNTA(A6:C10,"Type",E1:E2)');
  input(ctx, "G3", '=DGET(A6:C10,"Salesperson",E4:E5)');
  // Excel compares text in any case; EXACT does not
  input(ctx, "E4", "Exact Match");
  input(ctx, "E5", '=EXACT(A7, "Produce")');
  expect(value(ctx, "G1")).toBe(5122 + 6328 + 6544);
  expect(value(ctx, "G2")).toBe(3);
  expect(value(ctx, "G3")).toBe("Davolio");
});

test("with other criteria, over several rows and without a label", () => {
  const ctx = database();
  input(ctx, "E1", "Type");
  input(ctx, "E2", "produce");
  input(ctx, "F2", "=C7>6400");
  input(ctx, "F3", "=C7<500");
  saveDefinedName(ctx, { name: "list", refersTo: "=Sheet1!$A$6:$C$10" });
  input(ctx, "G1", '=DSUM(list,"Sales",E1:F2)');
  input(ctx, "G2", '=DSUM(list,"Sales",E1:F3)');
  input(ctx, "G4", '=DSUM(Sheet1!A6:C10,"Sales",Sheet1!F1:F3)', "id_2");
  expect(value(ctx, "G1")).toBe(6544);
  expect(value(ctx, "G2")).toBe(6544 + 450);
  expect(value(ctx, "G4", "id_2")).toBe(6544 + 450);
});

test('INFO("numfile") counts the sheets', () => {
  const ctx = database();
  input(ctx, "G1", '=INFO("numfile")');
  expect(value(ctx, "G1")).toBe(ctx.luckysheetfile.length);
  input(ctx, "G2", '=INFO("release")');
  expect(value(ctx, "G2")).toBe("16.0");
});

test("an error matches no record, a constant applies to all", () => {
  const ctx = database();
  input(ctx, "E2", "=1/(C7-450)>0");
  input(ctx, "F2", "TRUE");
  input(ctx, "G1", '=DCOUNT(A6:C10,"Sales",E1:E2)');
  input(ctx, "G2", '=DCOUNT(A6:C10,"Sales",F1:F2)');
  expect(value(ctx, "G1")).toBe(3);
  expect(value(ctx, "G2")).toBe(4);
});

test("follows the cells the criterion reads outside the list", () => {
  const ctx = database();
  input(ctx, "H1", "6000");
  ["1", "1", "0", "1"].forEach((v, i) => input(ctx, `D${i + 7}`, v));
  input(ctx, "E2", "=(C7>$H$1)*D7");
  input(ctx, "G1", '=DSUM(A6:C10,"Sales",E1:E2)');
  expect(value(ctx, "G1")).toBe(6544);
  input(ctx, "D9", "1");
  expect(value(ctx, "G1")).toBe(6544 + 6328);
  input(ctx, "H1", "6400");
  expect(value(ctx, "G1")).toBe(6544);
});
