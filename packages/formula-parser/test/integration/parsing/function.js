import Parser from "../../../src/parser";

describe(".parse() custom function", () => {
  let parser;

  beforeEach(() => {
    parser = new Parser();
  });
  afterEach(() => {
    parser = null;
  });

  it("should evaluate custom functions", () => {
    expect(parser.parse("foo()")).toMatchObject({
      error: "#NAME?",
      result: null,
    });

    parser.setFunction("ADD_5", (params) => params[0] + 5);
    parser.setFunction("GET_LETTER", (params) => {
      const string = params[0];
      const index = params[1] - 1;

      return string.charAt(index);
    });

    expect(parser.parse("SUM(4, ADD_5(1))")).toMatchObject({
      error: null,
      result: 10,
    });
    expect(parser.parse('GET_LETTER("Some string", 3)')).toMatchObject({
      error: null,
      result: "m",
    });
  });

  it("should evaluate function with arguments passed as an stringified array", () => {
    expect(parser.parse("SUM([])")).toMatchObject({ error: null, result: 0 });
    expect(parser.parse("SUM([1])")).toMatchObject({ error: null, result: 1 });
    expect(parser.parse("SUM([1,2,3])")).toMatchObject({
      error: null,
      result: 6,
    });
  });

  // JIS(#N/A) in English Excel (XLibur, FormulaConformance)
  it("does not know a function before an error among its arguments", () => {
    expect(parser.parse("NOSUCH(#N/A)").error).toBe("#NAME?");
    expect(parser.parse("SUM(1,NOSUCH(1/0,2))").error).toBe("#NAME?");

    parser.on("callFunction", (name, params, done) => {
      if (name === "NOSUCH") {
        done(params[0]);
      }
    });
    expect(parser.parse("NOSUCH(#N/A)").error).toBe("#N/A");
    expect(parser.parse("NOSUCH(3)").result).toBe(3);
  });
});
