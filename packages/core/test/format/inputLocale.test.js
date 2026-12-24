import {
  formatValue,
  genarate,
  numberSeparatorsForLocale,
  parseInput,
  resolveTypedInput,
  setNumberSeparators,
} from "../../src/modules/format";

const now = new Date(2026, 11, 24);
const shown = (s) => {
  const p = parseInput(s, { now });
  return p.fa ? [p.type, p.v, formatValue(p.fa, p.v)] : [p.type, p.v];
};

describe("typing in a decimal-comma locale (cs, sk, pl)", () => {
  beforeEach(() => setNumberSeparators({ decimal: ",", group: " " }));
  afterEach(() => setNumberSeparators());

  test.each([
    ["24.12.2026", ["date", 46380, "24.12.2026"]],
    ["24. 12. 2026", ["date", 46380, "24.12.2026"]],
    ["24.12.26", ["date", 46380, "24.12.2026"]],
    ["24.12.", ["date", 46380, "24.12."]],
    ["24.12", ["date", 46380, "24.12."]], // and not 24.12 as a number
    ["1.5", ["date", 46143, "1.5."]],
    ["12.2024", ["date", 45627, "Dec-24"]],
    [
      "24. 12. 2026 9:30 odp.",
      ["date", 46380.895833333336, "24.12.2026 9:30 PM"],
    ],
    ["prosinec 2026", ["date", 46357, "Dec-26"]],
    ["1.234", ["text", "1.234"]],
    ["32.12", ["text", "32.12"]],
    ["0.5", ["text", "0.5"]],
    ["24. 12. 2026 18:00", ["date", 46380.75, "24.12.2026 18:00"]],
    ["3/4/2026", ["date", 46115, "3/4/2026"]], // 3 April
    ["2026-12-24", ["date", 46380, "2026-12-24"]],
    ["24. prosince 2026", ["date", 46380, "24-Dec-26"]],
    ["24. decembra 2026", ["date", 46380, "24-Dec-26"]],
    ["24 grudnia 2026", ["date", 46380, "24-Dec-26"]],
    ["31.2.2026", ["text", "31.2.2026"]],
  ])("date %p", (input, expected) => {
    expect(shown(input)).toEqual(expected);
  });

  test.each([
    ["5,50 €", ["number", 5.5, "5,50 €"]],
    ["€5,50", ["number", 5.5, "€5,50"]],
    ["-5 €", ["number", -5, "-5 €"]],
    ["1 234,50 zł", ["number", 1234.5, "1 234,50 zł"]],
    ["12 PLN", ["number", 12, "12 PLN"]],
    ["-1,5 %", ["number", -0.015, "-1,50%"]],
    ["1,5E3", ["number", 1500, "1,50E+03"]],
    ["5,5-", ["number", -5.5, "-5,5"]],
    ["1 234", ["number", 1234, "1 234"]],
    ["1.234,5", ["number", 1234.5, "1 234,50"]],
    ["5\u00a0%", ["number", 0.05, "5%"]],
    ["12\u00a0000\u00a0Kč", ["number", 12000, "12 000 Kč"]],
    ["1,2,3", ["text", "1,2,3"]],
  ])("number %p", (input, expected) => {
    expect(shown(input)).toEqual(expected);
  });

  test("fractions of a second", () => {
    expect(parseInput("1:02:03,5").v).toBeCloseTo(3723.5 / 86400, 12);
  });

  test("a decimal keeps the places it was written with", () => {
    expect(genarate("1,50")).toEqual(["1,50", { fa: "0.00", t: "n" }, 1.5]);
  });

  test("a month-first cell is read as it is shown", () => {
    expect(resolveTypedInput("3/4/2026", "mm/dd/yyyy", { now }).v).toBe(46085);
  });
});

test("an en-US cell with a day-first format is read as it is shown", () => {
  expect(resolveTypedInput("3/4/2026", "d/m/yyyy", { now }).v).toBe(46115);
  expect(resolveTypedInput("24.12.2026", "d.m.yyyy", { now })).toEqual({
    v: 46380,
    fa: "d.m.yyyy",
    t: "d",
  });
  expect(parseInput("24.12.2026", { now }).type).toBe("text");
  expect(parseInput("3/4/2026", { now }).v).toBe(46085);
});

test("long runs of spaces are read in linear time", () => {
  const started = performance.now();
  parseInput("1" + " ".repeat(200000) + "x", { now });
  parseInput("1 a" + " ".repeat(200000) + "x", { now });
  parseInput("1 2".repeat(60000), { now });
  parseInput("1,000".repeat(40000), { now });
  expect(performance.now() - started).toBeLessThan(5000);
});

describe("separators of a locale", () => {
  afterEach(() => setNumberSeparators());

  test.each([
    ["cs-CZ", { decimal: ",", group: "\u00a0" }],
    ["en-US", { decimal: ".", group: "," }],
    ["en-GB", { decimal: ".", group: ",", dayFirst: true }],
    ["nl-NL", { decimal: ",", group: ".", date: "-" }],
    ["de-CH", { decimal: ".", date: ".", dayFirst: true }],
  ])("%s", (lang, expected) => {
    // the apostrophe of de-CH is not the same in all versions of the CLDR
    const { group = expect.any(String) } = expected;
    expect(numberSeparatorsForLocale(lang)).toEqual({ ...expected, group });
  });

  test("decide how dates are typed", () => {
    setNumberSeparators(numberSeparatorsForLocale("en-GB"));
    expect(parseInput("3/4/2026", { now }).v).toBe(46115);
    setNumberSeparators(numberSeparatorsForLocale("fr-FR"));
    expect(parseInput("24.12", { now }).type).toBe("text");
    expect(parseInput("24/12", { now }).type).toBe("date");
    setNumberSeparators(numberSeparatorsForLocale("de-CH"));
    expect(parseInput("24.12.2026", { now }).v).toBe(46380);
  });
});
