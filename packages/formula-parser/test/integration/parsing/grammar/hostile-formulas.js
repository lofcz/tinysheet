// Formulas made to exhaust time, memory or the stack end in an error.
import Parser from "../../../../src/parser";
import { parseToAst } from "../../../../src/grammar-parser/grammar-parser";
import { attachSheet, plain } from "./sheet-fixture.mjs";

const LIMIT = 5000;

describe(".parse() hostile formulas", () => {
  let parser;

  beforeEach(() => {
    parser = new Parser();
    attachSheet(parser);
  });

  const value = (formula) => {
    const { error, result } = parser.parse(formula);

    return error === null ? plain(result) : error;
  };
  const quickly = (fn) => {
    const start = performance.now();

    fn();
    expect(performance.now() - start).toBeLessThan(LIMIT);
  };

  it("limits the areas of intersected unions", () => {
    const chain = (length) => new Array(length).fill("(A1,A1)").join(" ");

    quickly(() => {
      expect(value(`SUM(${chain(4)})`)).toBe(16);
      expect(value(`SUM(${chain(26)})`)).toBe("#NUM!");
      expect(value(`AREAS(${chain(40)})`)).toBe("#NUM!");
    });
  });

  it("limits the size of broadcast arrays", () => {
    quickly(() => {
      expect(value("ROWS(SEQUENCE(1000)*SEQUENCE(1,100))")).toBe(1000);
      expect(value("ROWS(SEQUENCE(100000)*SEQUENCE(1,16000))")).toBe("#NUM!");
      expect(
        value("ROWS(IF(SEQUENCE(100000)>0,SEQUENCE(1,16000),SEQUENCE(1,2)))")
      ).toBe("#NUM!");
      expect(value("ROWS(ROUND(SEQUENCE(100000),SEQUENCE(1,16000)))")).toBe(
        "#NUM!"
      );
    });
  });

  it("limits the calls of a LAMBDA that calls itself twice", () => {
    const { evaluator } = parser.parser;
    const f = "LET(f,LAMBDA(f,n,IF(n=0,1,f(f,n-1)+f(f,n-1))),f(f,DEPTH))";

    // Close to the limit, so that the test does not have to count up to it.
    parser.setFunction("NEAR_LIMIT", () => {
      evaluator.lambdaCalls += 2 ** 24 - 5000;

      return 0;
    });

    expect(value(f.replace("DEPTH", "10"))).toBe(1024);
    quickly(() => {
      expect(value(`NEAR_LIMIT()+${f.replace("DEPTH", "100")}`)).toBe("#NUM!");
    });
    expect(value(f.replace("DEPTH", "10"))).toBe(1024);
  });

  it("lists the references of a long range chain in linear time", () => {
    const chain = `A1${" : B2".repeat(30000)}`;

    quickly(() => {
      const refs = parser.getReferences(chain);

      expect(refs).toHaveLength(30001);
      expect(refs[30000]).toMatchObject({ startRow: 0, endRow: 1 });
    });
  });

  it("does not remember a formula as broken when the stack ran out", () => {
    const formula = "IF(TRUE,IF(TRUE,IF(TRUE,IF(TRUE,((((((((417))))))))))))";
    let failed = 0;
    let parsed = false;
    let frames = 0;
    // Parses at the bottom of the stack first, then on the way up.
    const dive = () => {
      try {
        dive();
      } catch {
        // out of stack
      }
      frames += 1;
      if (!parsed && frames % 10 === 0) {
        try {
          parseToAst(formula);
          parsed = true;
        } catch {
          failed += 1;
        }
      }
    };

    dive();
    expect(failed).toBeGreaterThan(0);
    expect(value(formula)).toBe(417);
  });
});

describe("Parser#parse() called by a host function", () => {
  it("keeps the options and the recursion depth of the outer formula", () => {
    const parser = new Parser();
    const sheets = [];

    parser.on("callCellValue", (cell, options, done) => {
      sheets.push(options.sheetId);
      done(1);
    });
    parser.setFunction(
      "OTHER",
      () => parser.parse("A1+1", { sheetId: "inner" }).result
    );

    expect(parser.parse("A1+OTHER()+A2", { sheetId: "outer" }).result).toBe(4);
    expect(sheets).toEqual(["outer", "inner", "outer"]);

    // A nested parse does not reset the guard against endless recursion.
    expect(
      parser.parse("LET(f,LAMBDA(f,n,OTHER()+f(f,n+1)),f(f,1))", {}).error
    ).toBe("#NUM!");
    expect(parser.parser.evaluator.depth).toBe(0);
  });
});
