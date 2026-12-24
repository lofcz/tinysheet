import Parser from "../../src/parser";

const reads = (text) => {
  const value = Number(text.replace(/\s/g, "").replace(",", "."));

  return Number.isNaN(value) ? undefined : { type: "number", value };
};
const CZECH = {
  separators: { decimal: ",", group: " " },
  locale: "cs-CZ",
  readText: reads,
};
const parserWith = (locale) => {
  const parser = new Parser();

  parser.locale = locale;

  return parser;
};
const FORMULA = 'TEXT(1234.5,"#,##0.0")&"|"&1.5&"|"&TEXT(1,"mmmm")';

describe("the regional settings of a parser", () => {
  it("belong to it alone", () => {
    const czech = parserWith(CZECH);
    const english = new Parser();

    for (let i = 0; i < 3; i += 1) {
      expect(czech.parse(FORMULA).result).toBe("1 234,5|1,5|leden");
      expect(english.parse(FORMULA).result).toBe("1,234.5|1.5|January");
    }
    expect(czech.parse('"1,5"*2').result).toBe(3);
    expect(english.parse('"1.5"*2').result).toBe(3);
  });

  it("come back after a formula or a function that fails", () => {
    const czech = parserWith(CZECH);
    const english = new Parser();

    czech.setFunction("FAIL", () => {
      throw new Error("VALUE");
    });
    expect(czech.parse("FAIL()").error).toBe("#VALUE!");
    expect(czech.parse("1+").error).toBe("#ERROR!");
    expect(english.parse('1.5&""').result).toBe("1.5");
  });

  it("hold around a formula another one evaluates", () => {
    const czech = parserWith(CZECH);
    const english = new Parser();

    czech.setFunction("ENGLISH", () => english.parse('1.5&""').result);
    czech.setFunction("AGAIN", () => czech.parse('1.5&""').result);
    expect(czech.parse('1.5&"|"&ENGLISH()&"|"&AGAIN()&"|"&1.5').result).toBe(
      "1,5|1.5|1,5|1,5"
    );
  });

  it("can be replaced", () => {
    const parser = parserWith(CZECH);

    expect(parser.parse('1.5&""').result).toBe("1,5");
    parser.locale = null;
    expect(parser.parse('1.5&""').result).toBe("1.5");
  });
});
