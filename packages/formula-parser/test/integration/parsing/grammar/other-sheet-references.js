// References to other sheets. The operands of a reference operator must lie
// on one sheet; sheet names ignore case, and a reference without a sheet is
// on the sheet of the formula.
import Parser from "../../../../src/parser";

const SHEETS = {
  SHEET1: [
    [1, 3],
    [2, 4],
  ],
  "MY SHEET": [
    [10, 30],
    [20, 40],
  ],
  "IT'S": [
    [7, 0],
    [0, 0],
  ],
  "A!B": [
    [8, 0],
    [0, 0],
  ],
  Q1: [
    [9, 0],
    [0, 0],
  ],
  2026: [
    [11, 0],
    [0, 0],
  ],
};

describe(".parse() references to other sheets", () => {
  const parser = new Parser();
  const gridOf = (name) => {
    const grid = SHEETS[(name ?? "Sheet1").toUpperCase()];

    if (!grid) {
      throw Error("REF");
    }

    return grid;
  };

  parser.on("callCellValue", (cell, _options, done) =>
    done(gridOf(cell.sheetName)[cell.row.index]?.[cell.column.index])
  );
  parser.on("callRangeValue", (start, end, _options, done) => {
    const clip = (from, to) =>
      from.index === -1 ? [0, 1] : [from.index, to.index];
    const [r1, r2] = clip(start.row, end.row);
    const [c1, c2] = clip(start.column, end.column);

    done(
      gridOf(start.sheetName)
        .slice(r1, r2 + 1)
        .map((row) => row.slice(c1, c2 + 1))
    );
  });

  const value = (formula, options = { sheetName: "Sheet1" }) => {
    const { error, result } = parser.parse(formula, options);

    return error === null ? result : error;
  };

  it.each([
    ["'My Sheet'!A1", 10],
    ["'my sheet'!a1", 10],
    ["SUM('My Sheet'!A1:B2)", 100],
    ["SUM('My Sheet'!A:A)", 30],
    ["SUM('My Sheet'!$2:$2)", 60],
    ["'It''s'!A1", 7],
    ["'a!b'!A1", 8],
    ["'Q1'!A1", 9],
    ["2026!A1", 11],
    ["'My Sheet'!A1+Sheet1!A2*B1", 16],
    ["Nope!A1", "#REF!"],
    ["IFERROR(SUM(Nope!A1:B2),0)", 0],
  ])("%s", (formula, expected) => {
    expect(value(formula)).toBe(expected);
  });

  it("takes a range whose ends spell the sheet differently", () => {
    expect(value("SUM('My Sheet'!A1:'my sheet'!B2)")).toBe(100);
    expect(value("SUM('My Sheet'!A1:INDEX('MY SHEET'!B:B,2))")).toBe(100);
    expect(value("SUM('My Sheet'!A1:Sheet1!B2)")).toBe("#VALUE!");
  });

  // [MS-XLSX] 2.2.2: both cells of a range may carry the sheet; Excel reads
  // whole columns and rows written that way too.
  it.each([
    ["SUM('My Sheet'!A:'My Sheet'!B)", 100],
    ["SUM('My Sheet'!$B:'my sheet'!$A)", 100],
    ["SUM('It''s'!A:'It''s'!B)", 7],
    ["SUM('My Sheet'!2:'My Sheet'!2)", 60],
    ["SUM('My Sheet'!$1:'My Sheet'!$2)", 100],
    ["ROWS('My Sheet'!A:'My Sheet'!B)", 1048576],
    ["SUM(A:Sheet1!B)", 10],
    ["SUM(1:Sheet1!2)", 10],
    ["SUM('My Sheet'!A:Sheet1!B)", "#VALUE!"],
    ["SUM(A:'My Sheet'!B)", "#VALUE!"],
    ["SUM('My Sheet'!1:Sheet1!2)", "#VALUE!"],
    ["ROWS('My Sheet'!A1:Sheet1!B2)", "#VALUE!"],
    ["SUM('My Sheet'!A:'My Sheet'!A1)", "#NAME?"],
  ])("%s", (formula, expected) => {
    expect(value(formula)).toBe(expected);
  });

  it("lists a range with the sheet on both ends once", () => {
    expect(parser.getReferences("'My Sheet'!A:'My Sheet'!B")).toEqual([
      {
        sheetName: "My Sheet",
        startRow: -1,
        startColumn: 0,
        endRow: -1,
        endColumn: 1,
      },
    ]);
  });

  it("knows the sheet of the formula in reference operators", () => {
    expect(value("SUM((Sheet1!A1,A2))")).toBe(3);
    expect(value("SUM((A1,sheet1!A2))")).toBe(3);
    expect(value("SUM(Sheet1!A1:A2 A2:B2)")).toBe(2);
    expect(value("SUM(Sheet1!A1:INDEX(B:B,2))")).toBe(10);
    expect(value("SUM(A1:Sheet1!B2)")).toBe(10);

    ["SUM((A1,'My Sheet'!A2))", "SUM(A1:'My Sheet'!B2)"].forEach((formula) => {
      expect(value(formula)).toBe("#VALUE!");
      expect(value(formula, undefined)).toBe("#VALUE!");
    });
    // Without the option only references without a sheet are on one sheet.
    expect(value("SUM((Sheet1!A1,A2))", {})).toBe("#VALUE!");
    expect(value("SUM((A1,A2))", {})).toBe(3);
  });

  it("lists the whole range between operands with and without a sheet", () => {
    const box = { startRow: 0, startColumn: 0, endRow: 4, endColumn: 2 };

    expect(parser.getReferences("Sheet1!A1:OFFSET(C5,0,0)")).toContainEqual({
      sheetName: "Sheet1",
      ...box,
    });
    expect(parser.getReferences("IF(1,A1):Sheet1!C5")).toContainEqual({
      sheetName: "Sheet1",
      ...box,
    });
  });
});
