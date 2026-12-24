// 3-D references: Jan:Mar!A1, 'Jan 2026:Dec 2026'!B2:B5.
//
// Which functions take them: Microsoft, "Create a reference to the same cell
// range on multiple worksheets" and "Overview of formulas in Excel",
// [MS-OI29500] 18.17.2.3 (d). SUBTOTAL and AGGREGATE are documented as
// #VALUE! for them, COUNTIF and SUMIF answer the same; SUM(Jan:Mar!A1*2) is
// #REF! (exceljet.net/glossary/3d-reference).
import Parser from "../../../../src/parser";
import { createReference } from "../../../../src/index";
import { plain } from "./sheet-fixture.mjs";

const TABS = ["Start", "Jan 2026", "It's", "Mar", "End"];
const CELLS = {
  Start: [
    [1, 10],
    [2, 20],
  ],
  "Jan 2026": [
    [3, 30],
    [null, "x"],
  ],
  "It's": [
    [5, 50],
    [true, 60],
  ],
  Mar: [
    [7, 70],
    ["#N/A", 80],
  ],
  End: [
    [9, 90],
    [4, 100],
  ],
};

describe(".parse() 3-D references", () => {
  let parser;
  let log;

  beforeEach(() => {
    parser = new Parser();
    log = [];
    const sheetOf = (name) => TABS.find((tab) => tab === name);

    parser.on("resolveSheetSpan", (first, last, options, done) => {
      log.push([first, last, options]);
      const find = (name) =>
        TABS.findIndex((tab) => tab.toUpperCase() === name.toUpperCase());
      const [from, to] = [find(first), find(last)].sort((a, b) => a - b);

      done(from < 0 ? null : TABS.slice(from, to + 1));
    });
    parser.on("callCellValue", (cell, _options, done) =>
      done(CELLS[sheetOf(cell.sheetName)][cell.row.index]?.[cell.column.index])
    );
    parser.on("callRangeValue", (start, end, _options, done) => {
      const grid = CELLS[sheetOf(start.sheetName)];
      const clip = (from, to, size) =>
        from.index === -1 ? [0, size - 1] : [from.index, to.index];
      const [r1, r2] = clip(start.row, end.row, 2);
      const [c1, c2] = clip(start.column, end.column, 2);

      done(grid.slice(r1, r2 + 1).map((row) => row.slice(c1, c2 + 1)));
    });
  });

  const value = (formula) => {
    const { error, result } = parser.parse(formula);

    return error === null ? plain(result) : error;
  };
  const check = (cases) =>
    Object.keys(cases).forEach((formula) => {
      expect([formula, value(formula)]).toEqual([formula, cases[formula]]);
    });

  it("reads the cells of every sheet from the first to the second", () => {
    check({
      "SUM(Start:End!A1)": 25,
      "SUM(Start:Mar!A1:B1)": 176,
      "SUM('Start:Jan 2026'!A1)": 4,
      "SUM('It''s:End'!B2)": 240,
      "SUM('Jan 2026:It''s'!$A$1,1)": 9,
      "SUM(Start:End!B:B)": 510,
      "SUM(Start:End!$1:$1)": 275,
      "SUM(start:END!a1)": 25,
      "SUM(End:Start!A1)": 25,
      "SUM( Start:End!A1 , 100 )": 125,
      "SUM(Start:End!A2)": "#N/A",
      "IFERROR(SUM(Start:End!A2),-1)": -1,
      "SUM(Start:End!A1)/COUNT(Start:End!A1)": 5,
    });
  });

  it("passes the names as written and the options of the formula", () => {
    const options = { sheetId: "s1", row: 1, column: 2 };

    parser.parse("SUM('Jan 2026:It''s'!A1)", options);
    parser.parse("SUM(End:start!A1)", options);

    expect(log).toEqual([
      ["Jan 2026", "It's", options],
      ["End", "start", options],
    ]);
  });

  it("feeds the functions that Microsoft lists", () => {
    check({
      "AVERAGE(Start:End!A1)": 5,
      "AVERAGEA(Start:End!A1)": 5,
      "COUNT('Start:It''s'!A2)": 1,
      "COUNTA('Start:It''s'!A2)": 2,
      "COUNT(Start:End!A1:B2)": 16,
      "MAX(Start:End!A1)": 9,
      "MAXA('Start:It''s'!A2)": 2,
      "MIN(Start:End!A1)": 1,
      "MINA('Start:It''s'!A1:A2)": 1,
      "PRODUCT(Start:End!A1)": 945,
      "STDEV(Start:End!A1)": Math.sqrt(10),
      "STDEV.S(Start:End!A1)": Math.sqrt(10),
      "STDEVA(Start:End!A1)": Math.sqrt(10),
      "STDEVP(Start:End!A1)": Math.sqrt(8),
      "STDEV.P(Start:End!A1)": Math.sqrt(8),
      "STDEVPA(Start:End!A1)": Math.sqrt(8),
      "VAR(Start:End!A1)": 10,
      "VAR.S(Start:End!A1)": 10,
      "VARA(Start:End!A1)": 10,
      "VARP(Start:End!A1)": 8,
      "VAR.P(Start:End!A1)": 8,
      "VARPA(Start:End!A1)": 8,
      "MEDIAN(Start:End!A1)": 5,
      "SUMSQ(Start:End!A1)": 165,
      "AVEDEV(Start:End!A1)": 2.4,
      "DEVSQ(Start:End!A1)": 40,
      "SKEW(Start:End!A1)": 0,
      "AND(Start:End!A1)": true,
      "OR(Start:End!A1)": true,
      "TRIMMEAN(Start:End!A1,0.4)": 5,
      "NPV(0,Start:End!A1)": 25,
    });
  });

  it("feeds the order statistics and the stacking functions", () => {
    check({
      "LARGE(Start:End!A1,2)": 7,
      "SMALL(Start:End!A1,2)": 3,
      "PERCENTILE(Start:End!A1,0.5)": 5,
      "PERCENTILE.INC(Start:End!A1,1)": 9,
      "PERCENTILE.EXC(Start:End!A1,0.5)": 5,
      "QUARTILE(Start:End!A1,1)": 3,
      "RANK(7,Start:End!A1)": 2,
      "RANK.EQ(7,Start:End!A1,1)": 4,
      "VSTACK(Start:Mar!A1)": [[1], [3], [5], [7]],
      "VSTACK('Start:Jan 2026'!A1:B1)": [
        [1, 10],
        [3, 30],
      ],
      "HSTACK(Start:End!A1)": [[1, 3, 5, 7, 9]],
      "TOCOL('Start:Jan 2026'!A1:B1)": [[1], [10], [3], [30]],
      "TOROW(Start:End!A1)": [[1, 3, 5, 7, 9]],
      'TEXTJOIN("-",TRUE,Start:End!A1)': "1-3-5-7-9",
      "CONCAT(Start:End!A1)": "13579",
    });
  });

  it("is #VALUE! in every other function and parameter", () => {
    [
      'COUNTIF(Start:End!A1,">1")',
      'SUMIF(Start:End!A1,">1")',
      "SUMIFS(Mar!A1:A2,Start:End!A1:A2,1)",
      "SUBTOTAL(9,Start:End!A1)",
      "AGGREGATE(9,0,Start:End!A1)",
      "COUNTBLANK(Start:End!A1)",
      "SUMPRODUCT(Start:End!A1)",
      "INDEX(Start:End!A1:B2,1,1)",
      "MATCH(1,Start:End!A1:A2,0)",
      "VLOOKUP(1,Start:End!A1:B2,2,0)",
      "ROW(Start:End!A1)",
      "ROWS(Start:End!A1)",
      "COLUMN(Start:End!A1)",
      "AREAS(Start:End!A1)",
      "ABS(Start:End!A1)",
      "SORT(Start:End!A1)",
      "TRANSPOSE(Start:End!A1)",
      "MODE(Start:End!A1)",
      "RANK(Start:End!A1,Start:End!A1)",
      "LARGE(Start:End!A1,Start:End!A1)",
      "NPV(Start:End!A1,1)",
      "TEXTJOIN(Start:End!A1,TRUE,1)",
      "TOCOL(Start:End!A1,Start:End!A1)",
      'CELL("row",Start:End!A1)',
      "MAP(Start:End!A1,LAMBDA(x,x))",
      "_xlfn.SINGLE(Start:End!A1)",
      "@Start:End!A1",
    ].forEach((formula) => {
      expect([formula, value(formula)]).toEqual([formula, "#VALUE!"]);
    });
    expect(value("ISERROR(Start:End!A1)")).toBe(true);
  });

  it("is #VALUE! with the range, intersection and union operators", () => {
    check({
      "SUM(Start:End!A1:B2 A1:A2)": "#VALUE!",
      "SUM(A1:A2 Start:End!A1:B2)": "#VALUE!",
      "SUM((Start:End!A1,Mar!A1))": "#VALUE!",
      "SUM(Start:End!A1:INDEX(B1:B2,1))": "#VALUE!",
    });
  });

  it("is #REF! as a value, never the cell of one sheet", () => {
    check({
      "Start:End!A1": "#REF!",
      "+Start:End!A1": "#REF!",
      "-Start:End!A1": "#REF!",
      "Start:End!A1%": "#REF!",
      "Start:End!A1+1": "#REF!",
      "SUM(Start:End!A1*2)": "#REF!",
      'Start:End!A1&""': "#REF!",
      "Start:End!A1=1": "#REF!",
      "IF(TRUE,Start:End!A1)": "#REF!",
    });
  });

  it("is #REF! when a sheet does not exist or the cells are deleted", () => {
    check({
      "SUM(Start:Nope!A1)": "#REF!",
      "SUM(Nope:End!A1)": "#REF!",
      "SUM(Start:End!#REF!)": "#REF!",
      "SUM('Jan 2026:Mar'!#REF!)": "#REF!",
      "SUM(Start:End!XFE1)": "#REF!",
      "SUM([1]Start:End!A1)": "#REF!",
      "IFERROR(SUM(Start:Nope!A1),0)": 0,
    });
    // A host that knows no 3-D references.
    expect(new Parser().parse("SUM(Start:End!A1)").error).toBe("#REF!");
  });

  it("passes through LET, LAMBDA, IF and CHOOSE", () => {
    check({
      "LET(x,Start:End!A1,SUM(x)+MAX(x))": 34,
      "LAMBDA(r,SUM(r))(Start:End!A1)": 25,
      "SUM(IF(TRUE,Start:End!A1,0))": 25,
      "SUM(CHOOSE(1,Start:End!A1))": 25,
      "LET(x,Start:End!A1,x+1)": "#REF!",
    });
  });

  it("reads a span of one sheet as an ordinary reference", () => {
    check({ "Mar:mar!A1*2": 14, "ROWS('It''s:It''s'!A1:A2)": 2 });
    expect(log).toEqual([]);
    expect(parser.getReferences("'It''s:It''s'!A1:A2")).toEqual(
      parser.getReferences("'It''s'!A1:A2")
    );
  });

  it("does not take a cell and a range operator for a span", () => {
    expect(parser.parse("A1:Mar!B2").error).toBe("#VALUE!");
    expect(value("SUM(Mar!A1:Mar!B1)")).toBe(77);
    expect(value("'Start':'End'!A1")).toBe("#VALUE!");
    expect(log).toEqual([]);
  });

  it("describes one sheet per argument in refs", () => {
    const calls = [];

    parser.on("callFunction", (name, params, _done, refs) =>
      calls.push([name, params, refs])
    );
    value("SUM('Start:Jan 2026'!A1:B1)");

    const ref = { startRow: 0, startColumn: 0, endRow: 0, endColumn: 1 };

    expect(calls).toEqual([
      [
        "SUM",
        [[[1, 10]], [[3, 30]]],
        [
          { sheetName: "Start", ...ref },
          { sheetName: "Jan 2026", ...ref },
        ],
      ],
    ]);
  });

  it("gives a host function the span only when it asks for it", () => {
    const seen = [];
    const sheets = ([ref]) => {
      seen.push(ref);

      return 5;
    };

    sheets.referenceParams = true;
    parser.setFunction("SHEETS", sheets);
    expect(value("SHEETS(Start:End!B2)")).toBe("#VALUE!");
    expect(seen).toEqual([]);

    sheets.takesSheetSpan = true;
    expect(value("SHEETS(Start:End!B2)")).toBe(5);
    expect(seen[0]).toMatchObject({
      sheetName: "Start",
      endSheetName: "End",
      startRow: 1,
      startColumn: 1,
    });
    parser.setFunction("MINE", () => 1);
    expect(value("MINE(Start:End!B2)")).toBe("#VALUE!");
  });

  it("accepts a span made by the host", () => {
    parser.setVariable(
      "TOTALS",
      createReference({
        sheetName: "Start",
        endSheetName: "End",
        startRow: 0,
        startColumn: 0,
      })
    );

    expect(value("SUM(TOTALS)")).toBe(25);
    expect(value("TOTALS+1")).toBe("#REF!");
  });

  it("lists a 3-D reference once, with both ends", () => {
    const refs = parser.getReferences(
      "SUM('Jan 2026:It''s'!B2:B5)+Mar!A1+SUM(Mar:Start!C:C)"
    );

    expect(refs).toEqual([
      {
        sheetName: "Jan 2026",
        endSheetName: "It's",
        startRow: 1,
        startColumn: 1,
        endRow: 4,
        endColumn: 1,
      },
      {
        sheetName: "Mar",
        startRow: 0,
        startColumn: 0,
        endRow: 0,
        endColumn: 0,
      },
      {
        sheetName: "Mar",
        endSheetName: "Start",
        startRow: -1,
        startColumn: 2,
        endRow: -1,
        endColumn: 2,
      },
    ]);
    expect("endSheetName" in refs[1]).toBe(false);
  });
});
