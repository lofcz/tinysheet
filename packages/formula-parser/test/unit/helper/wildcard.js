import Parser from "../../../src/parser";

describe("wildcards", () => {
  it("answers in linear time", () => {
    const parser = new Parser();
    const many = "*a".repeat(12);
    const start = performance.now();
    expect(parser.parse(`SEARCH("${many}b",REPT("a",30000))`).error).toBe(
      "#VALUE!"
    );
    parser.setVariable("cells", [["a".repeat(30000)]]);
    expect(parser.parse(`COUNTIF(cells,"${many}b")`).result).toBe(0);
    expect(performance.now() - start).toBeLessThan(5000);
  });

  it("does not start a SEARCH match before start_num", () => {
    const parser = new Parser();
    expect(parser.parse('SEARCH("?",UNICHAR(128512)&"a",2)').result).toBe(2);
  });
});
