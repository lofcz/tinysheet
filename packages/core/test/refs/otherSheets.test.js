import { contextFactory } from "../factories/context";
import { FormulaCache } from "../../src";
import { groupValuesRefresh } from "../../src/modules/formula";
import { cell, input, value as shown } from "../formula/helpers";
import { setSheetName } from "../../src/api/workbook";
import { deleteSheet, duplicateSheet } from "../../src/modules/sheet";
import { saveDefinedName } from "../../src/modules/names";
import { insertRowCol } from "../../src/modules/rowcol";

const NAMES = [
  "Main",
  "It's 100%",
  "2026",
  "Q1",
  "Příjmy",
  "a.b",
  "R1C1",
  "x-y",
  "Bob's 'A'",
];

const num = (v, f) => ({
  v,
  m: String(v),
  ct: { fa: "General", t: "n" },
  ...(f && { f }),
});

function book(pending = false) {
  return contextFactory({
    formulaCache: new FormulaCache(),
    groupValuesRefreshData: [],
    currentSheetId: "s0",
    defaultrowNum: 6,
    defaultcolumnNum: 5,
    luckysheetfile: NAMES.map((name, i) => {
      const data = Array.from({ length: 6 }, () => Array(5).fill(null));
      const sheet = { name, id: `s${i}`, order: i };
      if (i === 0) return { ...sheet, data };
      // A1 = i, A2 = 10i, B2 = 100i, C1 = Main!A1 * i
      const cells = [
        [0, 0, num(i)],
        [1, 0, num(10 * i)],
        [1, 1, num(100 * i)],
        [0, 2, num(0, `=Main!A1*${i}`)],
      ];
      cells.forEach(([r, c, v]) => {
        data[r][c] = v;
      });
      const calcChain = [{ r: 0, c: 2, id: `s${i}` }];
      return pending
        ? {
            ...sheet,
            calcChain,
            row: 6,
            column: 5,
            celldata: cells.map(([r, c, v]) => ({ r, c, v })),
          }
        : { ...sheet, calcChain, data };
    }),
  });
}
const value = (ctx, a1, id = "s0") => {
  groupValuesRefresh(ctx);
  return shown(ctx, a1, id);
};
const quoted = (name) => `'${name.replace(/'/g, "''")}'`;

describe.each([
  ["opened", false],
  ["not opened yet", true],
])("references to sheets %s", (_title, pending) => {
  test.each(NAMES.slice(1).map((name, k) => [name, k + 1]))("%s", (name, i) => {
    const ctx = book(pending);
    const s = quoted(name);
    const formulas = {
      A1: [`=${s}!A1`, i],
      A2: [`=SUM(${s}!A1:B2)`, 111 * i],
      A3: [`=SUM(${s}!$A:$A)`, 11 * i],
      A4: [`=SUM(${s}!2:2)`, 110 * i],
      A5: [`=${s}!A1:B2 ${s}!B2:C3`, 100 * i],
      A6: [`=SUM(${s}!A1:${s}!A2)`, 11 * i],
      B1: [`=INDIRECT("${s}!A2")`, 10 * i],
      B2: [`=ROWS(${s}!A:A)*0+COUNTIF(${s}!A:B,">0")`, 3],
      B3: [`=VLOOKUP(${10 * i},${s}!A:B,2,FALSE)`, 100 * i],
      B4: [`=SUM(OFFSET(${s}!A1,1,0,1,2))`, 110 * i],
    };
    Object.entries(formulas).forEach(([a1, [f]]) => input(ctx, a1, f, "s0"));
    Object.entries(formulas).forEach(([a1, [f, v]]) =>
      expect([f, value(ctx, a1)]).toEqual([f, v])
    );
    // the names are found in any letter case
    input(ctx, "D1", `=${s.toUpperCase()}!A1`, "s0");
    expect(value(ctx, "D1")).toBe(i);
  });

  test("recalculation in both directions", () => {
    const ctx = book(pending);
    input(ctx, "B1", "=Příjmy!C1+1", "s0");
    input(ctx, "A1", "5", "s0");
    expect(value(ctx, "B1")).toBe(21);
    expect(value(ctx, "C1", "s4")).toBe(20);
    expect(value(ctx, "C1", "s8")).toBe(40);
    // the other cells of the sheet are still there
    expect(value(ctx, "B2", "s4")).toBe(400);
  });

  test("renaming and deleting", () => {
    const ctx = book(pending);
    input(ctx, "A1", "5", "s0");
    input(ctx, "B1", "=Příjmy!A1+SUM('a.b'!A:A)&\"Příjmy!\"", "s0");
    setSheetName(ctx, "O'Neil", { id: "s4" });
    setSheetName(ctx, "Příjmy", { id: "s5" });
    expect(cell(ctx, "B1", "s0").f).toBe(
      "='O''Neil'!A1+SUM(Příjmy!A:A)&\"Příjmy!\""
    );
    input(ctx, "B2", "='o''neil'!A1", "s0");
    expect(value(ctx, "B2")).toBe(4);
    setSheetName(ctx, "Start", { id: "s0" });
    input(ctx, "A1", "6", "s0");
    expect(value(ctx, "C1", "s4")).toBe(24);
    expect(cell(ctx, "C1", "s4").f).toBe("=Start!A1*4");
    deleteSheet(ctx, "s4");
    expect(value(ctx, "B1")).toBe("#REF!");
    expect(value(ctx, "C1", "s5")).toBe(30);
  });

  test("names defined on another sheet and for another sheet", () => {
    const ctx = book(pending);
    saveDefinedName(ctx, { name: "rate", refersTo: "='a.b'!$A$1" });
    saveDefinedName(ctx, {
      name: "own",
      scope: "s1",
      refersTo: "='It''s 100%'!$A$2",
    });
    input(ctx, "A1", "=rate*2", "s0");
    input(ctx, "A2", "='It''s 100%'!own+1", "s0");
    input(ctx, "A3", "=own", "s0");
    expect([value(ctx, "A1"), value(ctx, "A2"), value(ctx, "A3")]).toEqual([
      10,
      11,
      "#NAME?",
    ]);
    setSheetName(ctx, "Plain", { id: "s1" });
    expect(cell(ctx, "A2", "s0").f).toBe("=Plain!own+1");
    input(ctx, "D1", "=Plain!own+Plain!A1", "s1");
    const copy = duplicateSheet(ctx, "s1");
    expect(cell(ctx, "D1", copy).f).toBe("='Plain (2)'!own+'Plain (2)'!A1");
    if (pending) return;
    input(ctx, "A1", "7", "s5");
    input(ctx, "A2", "70", "s1");
    expect([value(ctx, "A1"), value(ctx, "A2")]).toEqual([14, 71]);
  });

  test("rows inserted on the other sheet", () => {
    if (pending) return;
    const ctx = book();
    input(ctx, "A1", "=SUM('x-y'!A1:A2)+'x-y'!B2", "s0");
    insertRowCol(ctx, {
      type: "row",
      index: 1,
      count: 2,
      direction: "lefttop",
      id: "s7",
    });
    expect(cell(ctx, "A1", "s0").f).toBe("=SUM('x-y'!A1:A4)+'x-y'!B4");
    input(ctx, "A3", "1000", "s7");
    expect(value(ctx, "A1")).toBe(1777);
  });
});

test("whole columns follow a sheet that grows", () => {
  const ctx = book();
  input(ctx, "A1", "=SUM('Q1'!A:A)", "s0");
  insertRowCol(ctx, {
    type: "row",
    index: 5,
    count: 4,
    direction: "rightbottom",
    id: "s3",
  });
  input(ctx, "A10", "1000", "s3");
  expect(value(ctx, "A1")).toBe(1033);
});

test("names that change places", () => {
  const ctx = book();
  input(ctx, "A1", "='Q1'!A1", "s0");
  input(ctx, "A2", "='x-y'!A1", "s0");
  setSheetName(ctx, "tmp", { id: "s3" });
  setSheetName(ctx, "Q1", { id: "s7" });
  setSheetName(ctx, "x-y", { id: "s3" });
  expect([cell(ctx, "A1", "s0").f, cell(ctx, "A2", "s0").f]).toEqual([
    "='x-y'!A1",
    "='Q1'!A1",
  ]);
  input(ctx, "A1", "50", "s3");
  expect([value(ctx, "A1"), value(ctx, "A2")]).toEqual([50, 7]);
});

test("the formula's own sheet named in one operand only", () => {
  const ctx = book();
  input(ctx, "A1", "1", "s0");
  input(ctx, "A2", "2", "s0");
  input(ctx, "B1", "=SUM(A1:Main!A2)", "s0");
  input(ctx, "B2", "=SUM(Main!A1:A2 A2:B2)", "s0");
  input(ctx, "B3", "=SUM((Main!A1,A2))", "s0");
  expect(["B1", "B3"].map((a) => value(ctx, a))).toEqual([3, 3]);
  input(ctx, "A2", "5", "s0");
  expect(["B1", "B3"].map((a) => value(ctx, a))).toEqual([6, 6]);
});
