import { cell, input, makeContext, value } from "./helpers";
import { deleteRowCol, insertRowCol } from "../../src/modules/rowcol";
import { groupValuesRefresh } from "../../src/modules/formula";
import { saveDefinedName } from "../../src/modules/names";

// Microsoft, "Spilled range operator": A1# is the whole range the formula in
// A1 spills into, wherever a reference may stand.

function sheet() {
  const ctx = makeContext();
  input(ctx, "A1", "3");
  input(ctx, "H1", "=SEQUENCE(A1,2)");
  saveDefinedName(ctx, { name: "corner", refersTo: "=$H$1" });
  saveDefinedName(ctx, { name: "area", refersTo: "=$H$1:$H$2" });
  return ctx;
}

const FORMULAS = {
  "SUM(H1#/A1)": 7,
  "SUM(H1#/2)": 10.5,
  "SUM(H1:H1#)": 21,
  "SUM(corner#)": 21,
  "SUM(area#)": "#REF!",
  'SUM(INDIRECT("H1#"))': 21,
  'SUM(INDIRECT("Sheet1!$H$1#"))': 21,
  'SUM(INDIRECT("R1C8#",FALSE))': 21,
  'SUM(INDIRECT("corner#"))': 21,
  'INDIRECT("A1#")': "#REF!",
  "SUM(INDEX(A1:H1,8)#)": 21,
  "SUM(OFFSET(A1,0,7)#)": 21,
  "SUM((H1)#)": 21,
  "LET(r,H1,SUM(r#))": 21,
};

test("# after a reference, a name or a function giving a reference", () => {
  const ctx = sheet();
  const results = Object.keys(FORMULAS).map((formula) => {
    input(ctx, "E9", `=${formula}`);
    return [formula, value(ctx, "E9")];
  });
  expect(Object.fromEntries(results)).toEqual(FORMULAS);
});

test("formulas with # follow the spill as it grows", () => {
  const ctx = sheet();
  const followers = [
    "SUM(corner#)",
    'SUM(INDIRECT("H1#"))',
    "SUM(INDEX(A1:H1,8)#)",
    "SUM(H1:H1#)",
  ];
  followers.forEach((f, i) => input(ctx, `E${i + 1}`, `=${f}`));
  input(ctx, "A1", "2");
  expect(followers.map((_f, i) => value(ctx, `E${i + 1}`))).toEqual([
    10, 10, 10, 10,
  ]);
  input(ctx, "A1", "4");
  expect(followers.map((_f, i) => value(ctx, `E${i + 1}`))).toEqual([
    36, 36, 36, 36,
  ]);
});

test("references next to # move with their cells", () => {
  const ctx = sheet();
  input(ctx, "E3", "=SUM(H1#/A1)");
  insertRowCol(ctx, {
    type: "row",
    index: 0,
    count: 1,
    direction: "lefttop",
    id: "id_1",
  });
  groupValuesRefresh(ctx);
  expect(cell(ctx, "E4").f).toBe("=SUM(H2#/A2)");
  deleteRowCol(ctx, { type: "row", start: 0, end: 0, id: "id_1" });
  groupValuesRefresh(ctx);
  expect(cell(ctx, "E3").f).toBe("=SUM(H1#/A1)");
  expect(value(ctx, "E3")).toBe(7);
});

test("optional LAMBDA parameters are no table columns", () => {
  const ctx = sheet();
  input(ctx, "E9", "=LAMBDA(a,[b],IF(ISOMITTED(b),a,a+b))(1)");
  expect(value(ctx, "E9")).toBe(1);
  input(ctx, "E9", "=LAMBDA(a, [corner] ,IF(ISOMITTED(corner),a,corner))(1,5)");
  expect(value(ctx, "E9")).toBe(5);
});
