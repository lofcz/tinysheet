import { input, makeContext, value, cell } from "../formula/helpers";
import { createSheetLookup, rewriteFormula } from "../../src/modules/refAdjust";
import { moveCellRange } from "../../src/modules/moveCells";
import { deleteRowCol, insertRowCol } from "../../src/modules/rowcol";
import { deleteSheet, expandRowsAndColumns } from "../../src/modules/sheet";
import { saveDefinedName } from "../../src/modules/names";
import { generateFillSeries } from "../../src/modules/autofill";
import { formulaR1C1 } from "../../src/modules/errorChecking";
import { groupValuesRefresh } from "../../src/modules/formula";

const sheets = [
  { id: "s1", name: "Data" },
  { id: "s2", name: "Other" },
];
const moved = (f, from, to, extra) => {
  const change = {
    type: "move",
    sheetId: "s1",
    toSheetId: "s1",
    range: { row: [from[0], from[1]], column: [from[2], from[3]] },
    toRow: to[0],
    toColumn: to[1],
    ...extra,
  };
  return rewriteFormula(f, change, "s1", createSheetLookup(sheets, change));
};

// Excel tracks the first and the last cell of a range. Published results:
// chandoo.org/forum/threads/2548 (A10 of SUM(A1:A10) cut to A15 gives
// SUM(A1:A15), pasted to the side nothing) and techcommunity.microsoft.com
// discussion 4465923 (A2 of SUM($A$2:$D$2) cut into the range gives
// SUM($B$2:$D$2)).
describe("moving one end of a range", () => {
  test("further out, the range grows to it", () => {
    expect(moved("=SUM(A1:A10)", [9, 9, 0, 0], [14, 0])).toBe("=SUM(A1:A15)");
    expect(moved("=SUM(C$3:C9)", [2, 2, 2, 2], [0, 2])).toBe("=SUM(C$1:C9)");
    expect(moved("=SUM(B2:C4)", [1, 3, 2, 2], [1, 5])).toBe("=SUM(B2:F4)");
  });
  test("into the range, the range ends before it", () => {
    expect(moved("=SUM($A$2:$D$2)", [1, 1, 0, 0], [1, 2])).toBe(
      "=SUM($B$2:$D$2)"
    );
    expect(moved("=SUM(A1:A10)", [8, 11, 0, 3], [2, 0])).toBe("=SUM(A1:A8)");
  });
  test("to the side, from the middle, or only a part of the edge: nothing", () => {
    ["=SUM(A1:A10)", "=SUM(A1:B10)"].forEach((f) => {
      expect(moved(f, [9, 9, 0, 0], [9, 5])).toBe(f);
      expect(moved(f, [4, 5, 0, 1], [20, 0])).toBe(f);
    });
    expect(moved("=SUM(A1:B10)", [9, 9, 0, 0], [14, 0])).toBe("=SUM(A1:B10)");
    expect(
      moved("=SUM(A1:A10)", [9, 9, 0, 0], [14, 0], { toSheetId: "s2" })
    ).toBe("=SUM(A1:A10)");
  });
  test("whole columns and rows go with their references", () => {
    const columns = { wholeColumns: true };
    expect(moved("=SUM(A:A)", [0, 99, 0, 0], [0, 3], columns)).toBe(
      "=SUM(D:D)"
    );
    expect(moved("=SUM(A:C)", [0, 99, 2, 2], [0, 4], columns)).toBe(
      "=SUM(A:E)"
    );
    expect(moved("=SUM(D:D)", [0, 99, 0, 0], [0, 3], columns)).toBe(
      "=SUM(#REF!)"
    );
    expect(moved("=SUM(2:2)", [1, 1, 0, 25], [4, 0], { wholeRows: true })).toBe(
      "=SUM(5:5)"
    );
    expect(moved("=SUM(A:A)", [0, 9, 0, 0], [0, 3])).toBe("=SUM(A:A)");
  });
  test("in a workbook", () => {
    const ctx = makeContext({ rows: 12, cols: 8 });
    ["1", "2", "3"].forEach((v, i) => input(ctx, `A${i + 1}`, v));
    input(ctx, "C1", "=SUM(A1:A3)");
    input(ctx, "C2", "=SUM(B:B)");
    input(ctx, "B1", "5");
    const at = (row, column) => ({ sheetId: "id_1", row, column });
    moveCellRange(
      ctx,
      { sheetId: "id_1", range: { row: [2, 2], column: [0, 0] } },
      at(5, 0)
    );
    moveCellRange(
      ctx,
      { sheetId: "id_1", range: { row: [0, 11], column: [1, 1] } },
      at(0, 4)
    );
    groupValuesRefresh(ctx);
    expect(cell(ctx, "C1").f).toBe("=SUM(A1:A6)");
    expect(value(ctx, "C1")).toBe(6);
    expect(cell(ctx, "C2").f).toBe("=SUM(E:E)");
    expect(value(ctx, "C2")).toBe(5);
  });
});

test("a name of a deleted sheet is #REF!", () => {
  const ctx = makeContext();
  saveDefinedName(ctx, {
    name: "Rate",
    scope: "id_2",
    refersTo: "='My Sheet'!$A$1",
  });
  input(ctx, "A1", "3", "id_2");
  input(ctx, "A1", "='My Sheet'!Rate*2&\"My Sheet!Rate\"");
  saveDefinedName(ctx, { name: "Twice", refersTo: "='My Sheet'!Rate*2" });
  expect(value(ctx, "A1")).toBe("6My Sheet!Rate");
  deleteSheet(ctx, "id_2");
  groupValuesRefresh(ctx);
  expect(cell(ctx, "A1").f).toBe('=#REF!*2&"My Sheet!Rate"');
  expect(value(ctx, "A1")).toBe("#REF!");
  expect(ctx.luckysheetfile[0].definedNames[0].refersTo).toBe("=#REF!*2");
});

describe("the size of a sheet", () => {
  test.each(["row", "column"])("every %s deleted: an empty sheet", (type) => {
    const ctx = makeContext({ rows: 6, cols: 5 });
    input(ctx, "A1", "1");
    input(ctx, "B2", "=A1+1");
    input(ctx, "A1", "=Sheet1!A1", "id_2");
    const end = type === "row" ? 5 : 4;
    deleteRowCol(ctx, { type, start: 0, end, id: "id_1" });
    const { data } = ctx.luckysheetfile[0];
    expect(data).toEqual(Array(6).fill(Array(5).fill(null)));
    expect(cell(ctx, "A1", "id_2").f).toBe("=#REF!");
    insertRowCol(ctx, {
      type,
      index: 0,
      count: 1,
      direction: "lefttop",
      id: "id_1",
    });
    input(ctx, "B2", "4");
    expect(value(ctx, "B2")).toBe(4);
    expect([data.length, data[0].length]).toEqual(
      type === "row" ? [7, 5] : [6, 6]
    );
  });

  test("is limited to Excel's, not to 10,000 rows and 1,000 columns", () => {
    const ctx = makeContext({ rows: 9999, cols: 3 });
    const insert = (type, count) =>
      insertRowCol(ctx, {
        type,
        index: 0,
        count,
        direction: "rightbottom",
        id: "id_1",
      });
    insert("row", 3);
    expect(ctx.luckysheetfile[0].data).toHaveLength(10002);
    expect(() => insert("row", 1048576)).toThrow("maxExceeded");
    expect(() => insert("column", 16382)).toThrow("maxExceeded");
    const small = [[null]];
    expandRowsAndColumns(small, 1, 1100);
    expect([small.length, small[0].length]).toEqual([2, 1101]);
    expect(() => expandRowsAndColumns(small, 1048575, 0)).toThrow();
  });
});

test("filling keeps every digit of a long number in a text", () => {
  const fill = (texts, options) =>
    generateFillSeries(
      texts.map((v) => ({ v, m: v, ct: { fa: "@", t: "s" } })),
      2,
      options
    ).map((c) => c.v);
  expect(fill(["ID12345678901234567890"])).toEqual([
    "ID12345678901234567891",
    "ID12345678901234567892",
  ]);
  expect(fill(["A0099999999999999998", "A0100000000000000000"])).toEqual([
    "A0100000000000000002",
    "A0100000000000000004",
  ]);
  expect(fill(["9007199254740993 pcs"])).toEqual([
    "9007199254740994 pcs",
    "9007199254740995 pcs",
  ]);
  expect(fill(["12345678901234567890th"])).toEqual([
    "12345678901234567891st",
    "12345678901234567892nd",
  ]);
});

test("formulas with other texts are other formulas", () => {
  const key = (f) => formulaR1C1({ f }, 0, 0);
  expect(key('=IF(A1="a b",1,2)')).not.toBe(key('=IF(A1="ab",1,2)'));
  expect(key('=IF(A1="a",1,2)')).not.toBe(key('=IF(A1="A",1,2)'));
  expect(key("=sum( a1 )")).toBe(key("=SUM(A1)"));
  const changed = { f: "=A1" };
  formulaR1C1(changed, 0, 0);
  changed.f = "=A2";
  expect(formulaR1C1(changed, 0, 0)).toBe("=R[1]C[0]");
});

test("a format is found on a sheet written in another case", () => {
  const ctx = makeContext();
  input(ctx, "A1", "2024-05-06", "id_2");
  input(ctx, "A1", "='MY sheet'!A1+7");
  expect(cell(ctx, "A1").ct.fa).toBe(cell(ctx, "A1", "id_2").ct.fa);
  expect(cell(ctx, "A1").ct.t).toBe("d");
});
