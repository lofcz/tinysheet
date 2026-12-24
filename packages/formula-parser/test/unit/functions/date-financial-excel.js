import Parser from "../../../src/parser";

const evaluate = (formula) => {
  const { error, result } = new Parser().parse(formula);
  return error || result;
};

// Results recorded from Excel 16.
describe("date functions at the edges", () => {
  it.each([
    // February 1900 ends on the 28th unless the date is serial 60 itself.
    ["EOMONTH(1,1)", 59],
    ["EDATE(31,1)", 59],
    ["EDATE(60,12)", 425],
    ["ISOWEEKNUM(1)", 52],
    // The day is read after rounding to the second.
    ["YEAR(42369.999995)", 2016],
    ["DAY(42369.999995)", 1],
    ["WEEKDAY(42369.999995)", 6],
    ["DAY(2958465.999995)", "#NUM!"],
    ["SECOND(65672.5/86400)", 32],
    ["DAYS360(DATE(2015,2,27)+0.999995,DATE(2015,3,31))", 30],
    ['MONTH("")', "#VALUE!"],
    ["DATE(1900,0,31)", "#NUM!"],
    ["DATE(1900,1,0)", 0],
    // These take no logical values and answer an empty argument with #N/A.
    ["EDATE(TRUE,1)", "#VALUE!"],
    ["EDATE(,1)", "#N/A"],
    ["WEEKNUM(43831,TRUE)", "#VALUE!"],
    ["WORKDAY(TRUE,10)", "#VALUE!"],
    ["YEARFRAC(43831,TRUE)", "#VALUE!"],
    ["WORKDAY.INTL(2958465,5,1)", "#NUM!"],
    ["WORKDAY(43831,-0.5)", 43830],
  ])("%s", (formula, expected) => {
    expect(evaluate(formula)).toBe(expected);
  });

  it("WORKDAY jumps whole weeks, less the holidays", () => {
    const start = performance.now();
    const parser = new Parser();
    for (let i = 0; i < 500; i++) {
      expect(parser.parse(`WORKDAY(${i + 2},2000000)`).error).toBe(null);
    }
    expect(evaluate("WORKDAY(1,2000000)")).toBe(2799999);
    expect(evaluate("WORKDAY(39722,151,{39778,39786,39834})")).toBe(39938);
    expect(performance.now() - start).toBeLessThan(5000);
  });
});

describe("securities", () => {
  it.each([
    // The period of basis 2 and 3 is 360 / f or 365 / f days, not its length.
    [
      "PRICE(DATE(2008,2,15),DATE(2017,11,15),0.0575,0.065,100,1,2)",
      94.673836367238,
    ],
    [
      "YIELD(DATE(2008,2,15),DATE(2017,11,15),0.0575,95.04287,100,1,2)",
      0.06446011319593671,
    ],
    [
      "DURATION(DATE(2008,2,15),DATE(2017,11,15),0.08,0.09,1,2)",
      6.890389305479629,
    ],
    [
      "YIELD(DATE(2024,12,30),DATE(2024,12,31),0.0575,95,100,1,2)",
      18.2236853704018,
    ],
    ["COUPDAYS(DATE(2020,1,15),DATE(2025,8,31),2,1)", 184],
    ["COUPDAYS(DATE(2028,2,28),DATE(2032,2,29),4,1)", 90],
    ["COUPDAYBS(DATE(2024,2,29),DATE(2026,8,31),2)", 0],
    ["COUPDAYSNC(DATE(2020,1,15),DATE(2025,8,31),2,4)", 44],
    ["COUPPCD(DATE(1900,3,15),DATE(1901,2,28),2,1)", 59],
    [
      "ACCRINT(DATE(2019,5,17),DATE(2021,3,15),DATE(2020,11,2),0.0625,1000,1,1,TRUE)",
      91.4678306759488,
    ],
    [
      "ACCRINT(DATE(2019,5,17),DATE(2021,3,15),DATE(2020,11,2),0.0625,1000,2,0,FALSE)",
      28.645833333333336,
    ],
    [
      "PRICEMAT(DATE(2008,2,16),DATE(2008,3,1),DATE(2007,11,11),0.061,0.061,1)",
      99.99621593343134,
    ],
    [
      "YIELDMAT(DATE(2008,2,16),DATE(2008,3,1),DATE(2007,11,11),0.0625,100.0123,1)",
      0.05831741298037647,
    ],
    ["TBILLEQ(DATE(2007,6,1),DATE(2008,6,1),0.05)", 0.05285727770682813],
  ])("%s", (formula, expected) => {
    expect(evaluate(formula)).toBeCloseTo(expected, 9);
  });
});
