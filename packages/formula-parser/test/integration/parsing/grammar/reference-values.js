// Functions that give references, unions and arrays of references. The
// expected values were recorded in Excel 16 by XLibur
// (github.com/XLibur/XLibur, FormulaConformance/text.tsv, lookup.tsv,
// statistical.tsv and formula-array.tsv).
import Parser from "../../../../src/parser";
import { plain } from "./sheet-fixture.mjs";

//     A   B    C
// 1   1   10   TRUE
// 2   2   20   -5
// 3   3   30   "x"
const SHEET = [
  [1, 10, true],
  [2, 20, -5],
  [3, 30, "x"],
];

describe(".parse() reference values", () => {
  const parser = new Parser();

  parser.on("callCellValue", (cell, _options, done) =>
    done(SHEET[cell.row.index]?.[cell.column.index])
  );
  parser.on("callRangeValue", (start, end, _options, done) => {
    const last = (from, to) => (from.index === -1 ? 9 : Math.min(to.index, 9));
    const rows = [];

    for (
      let r = Math.max(start.row.index, 0);
      r <= last(start.row, end.row);
      r += 1
    ) {
      const line = [];

      for (
        let col = Math.max(start.column.index, 0);
        col <= last(start.column, end.column);
        col += 1
      ) {
        line.push(SHEET[r]?.[col]);
      }
      rows.push(line);
    }
    done(rows);
  });

  const value = (formula) => {
    const { error, result } = parser.parse(formula);

    return error === null ? plain(result) : error;
  };
  const check = (cases) =>
    Object.keys(cases).forEach((formula) => {
      expect([formula, value(formula)]).toEqual([formula, cases[formula]]);
    });

  it("gives references from TAKE and DROP of a range (issue 1306)", () => {
    check({
      "ISREF(TAKE(A1:A3,1))": true,
      "ISREF(TAKE({1;2;3},1))": false,
      "ROW(TAKE(A1:B3,-2,-1))": [[2], [3]],
      "COLUMN(TAKE(A1:B3,-2,-1))": 2,
      'SUMIF(DROP(A1:B3,1),">1")': 55,
      "ROWS(DROP(A:A,2))": 1048574,
      "SUM(TAKE(A1:B3,2):A3)": 66,
      "TAKE(A1:B3,5,1)": [[1], [2], [3]],
      "TAKE(A1:B3,,-1)": [[10], [20], [30]],
      "TAKE(A1:A3,D9)": "#CALC!",
      "DROP(A1:A3,3)": "#CALC!",
      "DROP(A1:B3,-2,1)": 10,
      'TAKE(A1:A3,"x")': "#VALUE!",
    });
  });

  it("gives references from XLOOKUP into a range (issue 1306)", () => {
    check({
      "ISREF(XLOOKUP(2,A1:A3,B1:B3))": true,
      "ROW(XLOOKUP(2,A1:A3,B1:B3))": 2,
      "COLUMN(XLOOKUP(10,A1:B1,A1:B3))": 2,
      "SUM(XLOOKUP(1,A1:A3,B1:B3):XLOOKUP(3,A1:A3,B1:B3))": 60,
      "SUM(XLOOKUP(2,A:A,B:B):B3)": 50,
      'AVERAGEIF(XLOOKUP(2,A1:A3,A1:B3),">1")': 11,
      "ISREF(XLOOKUP(9,A1:A3,B1:B3,B1))": true,
      "XLOOKUP(9,A1:A3,B1:B3)": "#N/A",
      "XLOOKUP(9,A1:A3,B1:B3,IF(TRUE,,1))": "#N/A",
      "XLOOKUP(2,A1:A3,D1:D3)": 0,
      "ISBLANK(XLOOKUP(2,A1:A3,D1:D3))": true,
      "XLOOKUP(2,A1:A3,B1:B2)": "#VALUE!",
      "XLOOKUP({2;3},A1:A3,B1:B3)": [[20], [30]],
    });
  });

  it("takes unions (issue 1335)", () => {
    check({
      "VSTACK((A1,B1))": [[1], [10]],
      "VSTACK((A1:B1,C2:C3))": [
        [1, 10],
        [-5, "#N/A"],
        ["x", "#N/A"],
      ],
      "HSTACK((A1,B1),5)": [[1, 10, 5]],
      "TOCOL((A1:B2,A3))": [[1], [10], [2], [20], [3]],
      "TOCOL((A1:B2,A3),,TRUE)": [[1], [2], [10], [20], [3]],
      "TOROW((A1:B2,A3),,TRUE)": [[1, 2, 10, 20, 3]],
      "TOCOL((A1,D1,B1),1)": [[1], [10]],
      "CHOOSECOLS((A1,B1),1)": "#REF!",
      "FILTER(A1,(A1,B1))": "#REF!",
      "XLOOKUP(1,(A1,B1),(A1,B1))": "#N/A",
      "SUM(INDEX((A1:A3,B1:B3),1,1,{1,2}))": 11,
    });
  });

  it("calls functions for each reference of an array of them", () => {
    // issues 1267, 1281, 1363 and 1376
    check({
      'COUNTIF(OFFSET(A1,{0;1;2},0,1,2),">2")': [[1], [1], [2]],
      'SUM(SUMIF(INDIRECT({"A1:A3";"B1:B3"}),">1"))': 65,
      'SUM(SUMIF(INDIRECT({"A1:A3";"B1:B3"}),{">1";">20"}))': 35,
      'SUM(SUMIF(A1:A3,">1",INDIRECT({"B1:B3";"A1:A3"})))': 55,
      "SUM(SUBTOTAL(9,OFFSET(A1,{0;1;2},0,1,2)))": 66,
      'SUM(SUBTOTAL({9;2},INDIRECT({"A1:A3";"B1:B3"})))': 9,
      'SUM(SUBTOTAL(9,OFFSET(INDIRECT({"A1","B1"}),1,0)))': 22,
      "ROWS(SUBTOTAL(9,LET(r,{1;2},r)))": 2,
      "SUM(TAKE(A1:B3,{1;2}))": 2,
      "ISREF(OFFSET(A1,{0;1},0))": false,
    });
  });

  it("reads one cell of each reference in other functions", () => {
    // issues 1357, 1374, 1409 and 1480
    check({
      "SUM(TAKE(A2:B3,{1;2}))": 4,
      "MAX(DROP(A1:B3,{1;2}))": 3,
      "ABS(TAKE(A1:B3,{1;2}))": [["#VALUE!"], ["#VALUE!"]],
      "TAKE(A1:B3,{1;2})+0": [["#VALUE!"], ["#VALUE!"]],
      "LARGE(TAKE(A1:B3,{1;2}),1)": "#VALUE!",
      "SUM(BYROW(TAKE(A2:B3,{1;2}),LAMBDA(x,SUM(x))))": 4,
      "SUM(MAP(TAKE(A2:B3,{1;2}),LAMBDA(x,SUM(x))))": 77,
      "INDEX(TAKE(A1:B3,{1;2}),2,1)": [
        [1, 10],
        [2, 20],
      ],
      "SUM(INDEX(TAKE(A1:B3,{1;2}),2))": 1,
      "INDEX(TAKE(A1:B3,{1;2}),3,1)": "#REF!",
      "ROWS(TAKE(A1:B3,{1;2}))": 2,
      "SUM(SORT(DROP(B1:B3,{1;0})))": 30,
    });
  });

  it("reads a cell as MATCH, N and IFERROR do", () => {
    check({
      "N(A2:A3)": 2,
      "T(C3:D3)": "x",
      "MATCH(2,A1:A3,C3)": "#REF!",
      "MATCH(2,A1:A3,A1:B1)": "#REF!",
      "MATCH(2,A1:A3,{1,0})": [[2, 2]],
      "MATCH({3;1},A1:A3,{0})": [[3], [1]],
      "ISREF(IFERROR(1/0,A1))": false,
      'SUM(LEFT(INDEX({"5";"6"},1)))': 0,
      "COUNT(IF({1;1},D1:D2))": 2,
      "LEN(IF({1},D1))": 1,
    });
  });

  it("asks the host for the size of a spill (A1#)", () => {
    const asked = [];

    parser.on("resolveSpill", (cell, _options, done) => {
      asked.push([cell.sheetName, cell.startRow, cell.startColumn]);
      done(
        cell.startRow === 0 && cell.startColumn === 0
          ? { rows: 3, columns: 2 }
          : null
      );
    });
    check({
      "SUM(A1#)": 66,
      "SUM($A$1#)": 66,
      "SUM(A1#/2)": 33,
      "SUM(A1#/A1)": 66,
      "SUM(A1#%)": 0.66,
      "SUM(A1# A1:A9)": 6,
      "SUM(A1#:C1)": 61,
      "SUM(A1:A1#)": 66,
      "SUM(INDEX(A1:B1,1)#)": 66,
      "SUM((A1)#)": 66,
      "ROWS(A1#)": 3,
      "ISREF(A1#)": true,
      "LET(r,A1,SUM(r#))": 66,
      "A2#": "#REF!",
      "(A1:A2)#": "#REF!",
      "SUM(A1 #)": "#ERROR!",
      "1#": "#ERROR!",
    });
    expect(asked[0]).toEqual([null, 0, 0]);
    expect(parser.getReferences("SUM(Sheet2!A1#)")).toMatchObject([
      { sheetName: "Sheet2", startRow: 0, startColumn: 0, endRow: 0 },
    ]);
  });

  it("decides on an array of one element without reading both branches", () => {
    check({
      "LET(f,LAMBDA(n,s,IF(TAKE(n,1)>3,TAKE(n,1),s(TAKE(n,1)+1,s))),f({1},f))":
        [[4]],
      "IF({TRUE},A1:A2,1)": [[1], [2]],
      "SWITCH({2},1,5,2,6)": [[6]],
      "CHOOSE({3},1,2)": "#VALUE!",
    });
  });
});
