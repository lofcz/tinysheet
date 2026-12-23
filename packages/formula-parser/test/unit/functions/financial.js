import { Parser } from "../../../src";

const parser = new Parser();

function valueOf(formula) {
  const { error, result } = parser.parse(formula);
  return error || result;
}

function expectValue(formula, expected) {
  const value = valueOf(formula);
  if (typeof expected === "string" || expected === 0) {
    expect(value).toBe(expected);
  } else {
    expect(Math.abs(value / expected - 1)).toBeLessThan(1e-9);
  }
}

describe("depreciation", () => {
  it("does not count through the periods of an absurd life", () => {
    const started = Date.now();
    expect(valueOf("VDB(1E9,1,1E12,0,1E11)")).toBe("#NUM!");
    expect(valueOf("VDB(1E9,1,1E12,5E10,1E11,2,TRUE)")).toBe("#NUM!");
    expect(valueOf("DB(1E9,1,1E12,1E12)")).toBe(0);
    expect(valueOf("AMORDEGRC(1E9,39679,39813,0,1E12,0.0000001,1)")).toBe(0);
    expect(Date.now() - started).toBeLessThan(5000);
  });

  it("DB keeps a cost close to the largest number", () => {
    expectValue("DB(9E307,100,10,1)", 9e307);
  });

  // Results of Excel 16.
  it.each([
    // Bought on the last day of the first period: a whole period.
    ["AMORLINC(2400,39813,39813,300,0,0.15)", 360],
    ["AMORDEGRC(2400,39813,39813,300,0,0.15)", 900],
    // No more than cost less salvage.
    ["AMORLINC(2400,39679,39813,2400,0,0.15)", 0],
    ["AMORDEGRC(2400,39679,39813,2399.5,0,0.15)", 1],
    // Bought on 29 February.
    [
      "AMORLINC(5000,DATE(2020,2,29),DATE(2020,12,31),500,0,0.2,3)",
      307000 / 365,
    ],
    // Coefficients 1.5 up to a life of 4 years, 2 up to 6, then 2.5.
    ["AMORDEGRC(1000000,40000,40000,0,0,1/2)", "#NUM!"],
    ["AMORDEGRC(1000000,40000,40000,0,0,1/2.5)", 600000],
    ["AMORDEGRC(1000000,40000,40000,0,0,1/4)", 375000],
    ["AMORDEGRC(1000000,40000,40000,0,0,1/6)", 333333],
    ["AMORDEGRC(1000000,40000,40000,0,0,1/7)", 357143],
    // Half of the book value in the last but one period, the rest in the last.
    ["AMORDEGRC(10000,40000,40100,500,2,1/4)", 2806],
    ["AMORDEGRC(10000,40000,40100,500,2,1/3)", 4320],
    ["AMORDEGRC(10000,40000,40100,0,3,1/3)", 0],
    ["AMORDEGRC(2400,39679,39813,300,1,0.15,TRUE)", "#VALUE!"],
    ["AMORLINC(2400,39679,39813,300,,0.15)", "#N/A"],
  ])("%s", expectValue);
});

describe("odd first and last periods", () => {
  const last = (basis, more = "2") =>
    `ODDLPRICE(DATE(2008,2,7),DATE(2008,6,15),DATE(2007,10,15),0.0375,0.0405,100,${more},${basis})`;

  it("bases 1 to 3 count actual days in an odd last period", () => {
    const actual = valueOf(last(1));
    // DC = 183 / 183 + 61 / 183, A = 115 / 183, DSC = 68 / 183 + 61 / 183.
    const c = 1.875;
    const expected =
      (100 + c * (1 + 61 / 183)) / (1 + (0.0405 / 2) * (129 / 183)) -
      (c * 115) / 183;
    expect(actual).toBeCloseTo(expected, 10);
    expect(valueOf(last(2))).toBe(actual);
    expect(valueOf(last(3))).toBe(actual);
  });

  it("the first coupon has to be a coupon date of the maturity", () => {
    const price = (maturity, first) =>
      valueOf(
        `ODDFPRICE(DATE(2008,11,11),${maturity},DATE(2008,10,15),${first},0.0785,0.0625,100,2,1)`
      );
    expect(price("DATE(2021,3,1)", "DATE(2009,3,1)")).toBeCloseTo(
      113.597717,
      6
    );
    expect(price("DATE(2021,3,1)", "DATE(2009,3,2)")).toBe("#NUM!");
    expect(price("DATE(2021,3,1)", "DATE(2009,4,1)")).toBe("#NUM!");
    expect(price("DATE(2021,6,30)", "DATE(2009,12,30)")).toBe("#NUM!");
    expect(price("DATE(2020,8,31)", "DATE(2009,2,28)")).toBeGreaterThan(100);
  });

  it("refuses logical values and empty arguments", () => {
    expect(
      valueOf("ODDLPRICE(39485,39614,39370,0.0375,0.0405,100,2,FALSE)")
    ).toBe("#VALUE!");
    expect(valueOf("ODDLPRICE(39485,39614,,0.0375,0.0405,100,2,0)")).toBe(
      "#N/A"
    );
  });
});
