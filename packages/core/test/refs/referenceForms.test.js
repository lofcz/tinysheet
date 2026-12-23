import { input, makeContext, value } from "../formula/helpers";
import {
  adjustReferences,
  createSheetLookup,
  offsetFormula,
  rewriteFormula,
  sheetPrefix,
} from "../../src/modules/refAdjust";
import { tokenizeFormula } from "../../src/modules/formulaEditor";
import { expandFormulaNames, saveDefinedName } from "../../src/modules/names";
import { renameSheet } from "../../src/modules/sheet";
import { insertRowCol } from "../../src/modules/rowcol";

const sheets = [
  { id: "s1", name: "Sheet1" },
  { id: "s2", name: "My Sheet" },
  { id: "s3", name: "Sheet3" },
];
const rewrite = (f, change) =>
  rewriteFormula(f, change, "s1", createSheetLookup(sheets, change));
const inserted = (axis, index, count) => ({
  type: "insert",
  sheetId: "s1",
  axis,
  index,
  count,
});
const renamed = (sheetId, newName) => ({
  type: "renameSheet",
  sheetId,
  oldName: sheets.find((s) => s.id === sheetId).name,
  newName,
});

describe("references next to other notations", () => {
  test("a column name with an escaped bracket", () => {
    expect(offsetFormula("=SUM(Table1[a'[b])+A1", 1, 0)).toBe(
      "=SUM(Table1[a'[b])+A2"
    );
    expect(offsetFormula("=SUM(Table1[a'']])+A1", 1, 0)).toBe(
      "=SUM(Table1[a'']])+A2"
    );
  });

  test("references into other workbooks are copied like any other", () => {
    expect(offsetFormula("=[1]Sheet1!A1+[2]Data!$B$2:C3", 1, 1)).toBe(
      "=[1]Sheet1!B2+[2]Data!$B$2:D4"
    );
    // but another workbook's cells do not move with this one's
    expect(rewrite("=[1]Sheet1!A5+A5", inserted("row", 0, 1))).toBe(
      "=[1]Sheet1!A5+A6"
    );
  });

  test("3-D references", () => {
    const f = "=SUM(Sheet1:Sheet3!A1)";
    expect(offsetFormula(f, 1, 0)).toBe("=SUM(Sheet1:Sheet3!A2)");
    expect(rewrite(f, renamed("s1", "First"))).toBe("=SUM(First:Sheet3!A1)");
    expect(rewrite(f, renamed("s3", "The last"))).toBe(
      "=SUM('Sheet1:The last'!A1)"
    );
    expect(rewrite("=SUM('Sheet1:My Sheet'!A1)", renamed("s2", "Bob's"))).toBe(
      "=SUM('Sheet1:Bob''s'!A1)"
    );
    expect(rewrite("=SUM('Sheet1:My Sheet'!A1)", renamed("s2", "Second"))).toBe(
      "=SUM(Sheet1:Second!A1)"
    );
  });
});

test("inserting never writes a reference past the end of the grid", () => {
  expect(rewrite("=SUM(A2:A1048576)", inserted("row", 0, 2))).toBe(
    "=SUM(A4:A1048576)"
  );
  expect(rewrite("=SUM(2:1048576)", inserted("row", 0, 1))).toBe(
    "=SUM(3:1048576)"
  );
  expect(rewrite("=SUM(B:XFD)", inserted("column", 3, 1))).toBe("=SUM(B:XFD)");
  expect(rewrite("=A1048576+XFD1", inserted("row", 3, 1))).toBe("=#REF!+XFD1");
  expect(rewrite("=XFD1", inserted("column", 3, 1))).toBe("=#REF!");
});

describe("sheet names in references", () => {
  test.each([
    ["Données", "Données!"],
    ["Лист1", "'Лист1'!"],
    ["Q.2", "'Q.2'!"],
    ["Q1–Q2", "'Q1–Q2'!"],
    ["a×b", "'a×b'!"],
    ["R", "'R'!"],
    ["c", "'c'!"],
    ["RC12", "'RC12'!"],
    ["Rows", "Rows!"],
  ])("%s", (name, prefix) => {
    expect(sheetPrefix(name)).toBe(prefix);
  });

  test.each(["Лист1", "Q.2", "Q1–Q2"])(
    "formulas and names survive a rename to %s",
    (name) => {
      const ctx = makeContext();
      input(ctx, "A1", "3", "id_2");
      saveDefinedName(ctx, { name: "amount", refersTo: "='My Sheet'!$A$1" });
      input(ctx, "B1", "='My Sheet'!A1*2");
      input(ctx, "B2", "=amount*3");
      expect(renameSheet(ctx, "id_2", name)).toBeNull();
      input(ctx, "A1", "5", "id_2");
      expect(value(ctx, "B1")).toBe(10);
      expect(value(ctx, "B2")).toBe(15);
    }
  );

  test("a spill reference to a sheet named in another alphabet", () => {
    const ctx = makeContext();
    ctx.luckysheetfile[1].name = "Лист1";
    input(ctx, "A1", "=SEQUENCE(3)", "id_2");
    input(ctx, "B1", "=SUM(Лист1!A1#)");
    expect(value(ctx, "B1")).toBe(6);
  });

  test("a text ending with a backslash before a spill reference", () => {
    const ctx = makeContext();
    input(ctx, "A1", "=SEQUENCE(3)");
    input(ctx, "C1", '=LEN("C:\\")+SUM(A1#)');
    expect(value(ctx, "C1")).toBe(9);
  });
});

test("cells sharing one validation rule move its source once", () => {
  const ctx = makeContext();
  const [sheet] = ctx.luckysheetfile;
  sheet.dataVerification = {
    "4_1": { type: "dropdown", value1: "=$A$1:$A$3" },
  };
  const insert = (index, direction) =>
    insertRowCol(ctx, { type: "row", index, count: 1, direction, id: "id_1" });
  insert(4, "rightbottom");
  insert(0, "lefttop");
  expect(sheet.dataVerification["5_1"].value1).toBe("=$A$2:$A$4");
  expect(sheet.dataVerification["6_1"].value1).toBe("=$A$2:$A$4");
});

describe("long formulas are read in linear time", () => {
  const LIMIT = 5000;
  test.each([
    ["quotes", "'".repeat(400001)],
    ["digits and dots", "1.".repeat(200000)],
    ["quoted runs", "'a'b".repeat(100000)],
  ])("%s", (_name, body) => {
    const start = Date.now();
    expect(
      tokenizeFormula(`=${body}`).reduce((n, t) => n + t.text.length, 0)
    ).toBe(body.length + 1);
    offsetFormula(`=${body}`, 1, 1);
    const ctx = makeContext();
    saveDefinedName(ctx, { name: "x_1", refersTo: "=1" });
    expandFormulaNames(ctx, body, "id_1");
    expect(Date.now() - start).toBeLessThan(LIMIT);
  });
});

test("adjustReferences leaves unknown sheets alone", () => {
  const ctx = makeContext();
  ctx.luckysheetfile[0].data[0][0] = { f: "=Nowhere!A5" };
  adjustReferences(ctx, { ...inserted("row", 0, 1), sheetId: "id_1" });
  expect(ctx.luckysheetfile[0].data[0][0].f).toBe("=Nowhere!A5");
});
