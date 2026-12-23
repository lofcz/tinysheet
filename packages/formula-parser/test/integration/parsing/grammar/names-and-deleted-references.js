// Names and sheet names of any script, sheet-scoped names, deleted references
// and error literals, as Excel writes them ([MS-XLSX] 2.2.2 Formulas:
// name-base-character, sheet-name-character, single-sheet-reference,
// ref-constant).
import Parser from "../../../../src/parser";
import { extractLabel } from "../../../../src/helper/cell";
import { attachSheet, plain } from "./sheet-fixture.mjs";

describe(".parse() names, sheet names and deleted references", () => {
  let parser;
  let log;

  beforeEach(() => {
    parser = new Parser();
    log = attachSheet(parser);
  });

  const value = (formula) => {
    const { error, result } = parser.parse(formula);

    return error === null ? plain(result) : error;
  };

  it("reads unquoted sheet names of any script", () => {
    ["Лист1", "Φύλλο1", "シート1", "工作表1", "גיליון1"].forEach((sheet) => {
      log.length = 0;
      expect(value(`${sheet}!B2`)).toBe(400);
      expect(log).toEqual([["cell", "B2", sheet]]);
      expect(value(`SUM(${sheet}!A1:B2)`)).toBe(1000);
      expect(value(`SUM(${sheet}!A:A)`)).toBe(400);
    });
  });

  it("reads names of any script", () => {
    parser.setVariable("ставка", 5);

    expect(value("ставка*2")).toBe(10);
    expect(value("LET(π,3,税,π+1,税*2)")).toBe(8);
    expect(value("LET(is_ok?,1,is_ok?+1)")).toBe(2);
    expect(value("нет")).toBe("#NAME?");
  });

  it("still skips non-breaking spaces between tokens", () => {
    expect(value("1\u00a0+\u00a02")).toBe(3);
  });

  it("keeps sheet names whose upper case is longer", () => {
    expect(value("'Straße'!B2")).toBe(400);
    expect(value("SUM(Straße!A1:B2)")).toBe(1000);
    expect(log.map((entry) => entry[2] && entry[1].sheetName)).toEqual([
      undefined,
      "Straße",
    ]);
    expect(log[0]).toEqual(["cell", "B2", "Straße"]);
    expect(extractLabel("'Straße ''a'''!$b7")).toEqual([
      { index: 6, label: "7", isAbsolute: false },
      { index: 1, label: "B", isAbsolute: true },
      "Straße 'a'",
    ]);
  });

  it("asks the host for sheet-scoped names", () => {
    const asked = [];

    parser.on("callVariable", (name, done) => {
      asked.push(name);
      if (name === "Sheet2!Rate") {
        done(7);
      }
    });

    expect(value("Sheet2!Rate+1")).toBe(8);
    expect(value("IFERROR('My Sheet'!Rate,0)")).toBe(0);
    expect(asked).toEqual(["Sheet2!Rate", "'My Sheet'!Rate"]);
    expect(value("LET(Sheet2!Rate,1,2)")).toBe("#VALUE!");
  });

  it("evaluates references to deleted cells and sheets to #REF!", () => {
    [
      "Sheet1!#REF!",
      "'My Sheet'!#REF!",
      "#REF!A1",
      "#REF!$A$1:$B$2",
      "SUM(#REF!A:A,1)",
      "SUM(#REF!$1:$3)",
      "SUM(Sheet1!A1:#REF!)",
      "SUM(Sheet1!#REF!:A1)",
    ].forEach((formula) => expect(value(formula)).toBe("#REF!"));

    expect(value("IFERROR(Sheet1!#REF!,0)")).toBe(0);
    expect(value("IFERROR(SUM(#REF!A1:B2),0)")).toBe(0);
    expect(value("ISERROR(#REF!A1)")).toBe(true);
    expect(parser.getReferences("Sheet1!#REF!+A1")).toHaveLength(1);
  });

  it("ends an error literal where the name of the error ends", () => {
    expect(value("#N/A/2")).toBe("#N/A");
    expect(value("IFERROR(1/#N/A/2,5)")).toBe(5);
    expect(value("ISNA(#N/A/2)")).toBe(true);
    expect(value("#N/A!")).toBe("#ERROR!");
  });

  it("intersects names", () => {
    expect(value("LET(a,A1:A5,b,A2:C2,SUM(a b))")).toBe(2);
    expect(value("LET(a,A1:A5,SUM(a A2:C3))")).toBe(5);
    expect(value("LET(a,A1:A5,SUM(A2:C3 a))")).toBe(5);
    expect(value("LET(a,A1:A2,b,A4:A5,a b)")).toBe("#NULL!");
    expect(value("SUM (1,2)")).toBe(3);
  });

  it("strips both prefixes of functions stored as _xlfn._xlws.", () => {
    expect(value("SUM(_xlfn._xlws.SORT({3;1}))")).toBe(4);
    expect(value("_xlfn._xlws.FILTER({1;2;3},{0;1;0})")).toBe(2);
  });

  it("scans long runs of quotes and brackets in linear time", () => {
    const start = performance.now();

    expect(value("''".repeat(100000))).toBe("'".repeat(99999));
    expect(value("[".repeat(200000))).toBe("#ERROR!");
    expect(value(`${"'' ".repeat(100000)}`)).toBe("#ERROR!");
    expect(performance.now() - start).toBeLessThan(5000);
  });
});
