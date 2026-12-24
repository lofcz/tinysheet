import {
  formatValue,
  getFormatColor,
  isValidFormatCode,
  is_date,
  setNumberSeparators,
} from "../../src/modules/format";
import {
  formatHasDate,
  formatHasTime,
  isPercentFormat,
  resolveTypedInput,
} from "../../src/modules/inputParse";
import { getFormatCategory } from "../../src/modules/numberFormat";
import SSF from "../../src/modules/ssf";

// Expected texts are Excel's, from the reference tables of SheetJS (ssf, frac)
// and ExcelNumberFormat, or follow ECMA-376 Part 1, 18.8.31.
const shows = (rows) =>
  test.each(rows)("%p with %p → %p", (fmt, v, expected) => {
    expect(formatValue(fmt, v)).toBe(expected);
  });

describe("digit placeholders", () => {
  shows([
    ["#,##0.0#", 1234.567, "1,234.57"],
    ["#,##0.##", 0.5, "0.5"],
    ["0,000", 5, "0,005"],
    ["0,000,000.00", 1469.07, "0,001,469.07"],
    ["000,000", 1.5, "000,002"],
    ["?.??", 0.5, " .5 "],
    ["???.???", 2.8, "  2.8  "],
    ["???.?0?", 1, "  1. 0 "],
    ["0.??", 1.5, "1.5 "],
    ["\\a#.##", -0.25, "-a.25"],
    ["#0#######", 12345, "012345"],
    ["0#######0.##0##0######00######0", 12.3456789, "012.3456789000"],
    ["###\\###\\##0.00", 101, "#1#01.00"],
    ['"This is a ".00"test"000', -3.14159, "-This is a 3.14test159"],
    ["0.00", 1e22, "10000000000000000000000.00"],
    ['0 "Kč"', 5, "5 Kč"],
    ["0*x", 3, "3"],
    ["*-0", 5, "5"],
  ]);

  test("a number that rounds to zero has no sign", () => {
    ["0", "0.0", "#,##0", "$0.0", "00"].forEach((fmt) => {
      expect(formatValue(fmt, -0.04)).not.toContain("-");
    });
  });
});

describe("percent, thousands and scientific", () => {
  shows([
    ["0%", 0.285, "29%"],
    ["0.0%", 0.0125, "1.3%"],
    ["0 %", 0.5, "50 %"],
    ["#.0000,,", 1234567, "1.2346"],
    ["00,000.00,", 12345, "00,012.35"],
    ["##0.0E+0", 999.99, "1.0E+3"],
    ["##0.0E+0", 0.00012345, "123.5E-6"],
    ["##0.00E+00", 1234567, "1.23E+06"],
    ["##0.00E+00", 12345, "12.35E+03"],
    ["####0.0E+0", 1234567.89, "12.3E+5"],
    // as recorded in a workbook of Apache POI: "#,##0.00e+00" of 3.14159 is 3.14e+00
    ["0.00e+00", 12345, "1.23e+04"],
    ["0.00E+000", 12345, "1.23E+004"],
    ["0.0E+00;0.0E+00", -5, "5.0E+00"],
  ]);
});

describe("fractions", () => {
  // rows of the worksheets in https://github.com/SheetJS/frac (test_files)
  shows([
    ["# ?/?", 1.3, "1 1/3"],
    ["# ?/?", 2.3, "2 2/7"],
    ["# ?/?", 0.91, "1    "],
    ["# ??/??", 3.1416, "3  1/7 "],
    ["# ???/???", 3.1416, "3  16/113"],
    ["# ??/??", 0.0078, "0      "],
    ["# ???/???", 1234.567, "1234  55/97 "],
    ["??/??", 1234.567, "119753/97"],
    ["#0#00??/??", 12.3456789, "01000/81"],
    ["?/4", -0.25, "-1/4"],
    ["# ?/8", 0, "0    "],
    ["# #/#", 1.5, "1 1/2"],
    ["00/00", 1.5, "03/02"],
  ]);
});

describe("sections", () => {
  shows([
    ['[>=1000000]0.0,,"M";[>=1000]0.0,"K";0', -1500, "-1500"],
    ['[>=1000]0.0,"K";0.0', -5, "-5.0"],
    ["[<100]0;[>=100]0.00", -50, "-50"],
    ["[Red][<-25]General;[Blue][>25]General;[Green]General", -26, "26"],
    ['"p"0;[>0]"m"0;"z"0;"t"@', -1, "-z1"],
    ['"p"0;[>0]"m"0;"z"0;"t"@', 1, "p1"],
    ['[<0]"p"0;"m"0;"z"0', 0, "z0"],
    ['[=1]"one";[=2]"two"', 3, "#####"],
    ["[>1E3]0.0;0", 1500, "1500.0"],
    ['0" a@b"', 5, "5 a@b"],
    ['0" a; b";"-;-"0', 5, "5 a; b"],
    ['"C:\\"0', 5, "C:\\5"],
    ['General" kg"', 1.5, "1.5 kg"],
    ["General;-General", -5, "-5"],
    ["0.00", "5 apples", "5 apples"],
  ]);

  test("the colour is the shown section's", () => {
    expect(getFormatColor("[Red][>=1000]0;[Blue]0;[Green]0", 5)).toBe(
      "#00FF00"
    );
    expect(getFormatColor('[Red]0" @";[Blue]0', -5)).toBe("#0000FF");
  });
});

describe("dates and times", () => {
  shows([
    ["d.m.yyyy", 45000, "15.3.2023"],
    ["d. m. yyyy h:mm", 45000.55, "15. 3. 2023 13:12"],
    ["h.mm", 0.55, "13.12"],
    // seconds are rounded and carried
    ["h:mm:ss", 0.00555, "0:08:00"],
    ["h:mm:ss", 0.999995, "0:00:00"],
    ["yyyy-mm-dd h:mm:ss", 0.999995, "1900-01-01 0:00:00"],
    ["h:mm:ss", 0.4993113425925926, "11:59:00"],
    ["h:mm:ss", 0.5006886574074074, "12:00:59"],
    ["mm:ss.0", 3661.25 / 86400, "01:01.2"],
    ["mm:ss.0", 3599.96 / 86400, "00:00.0"],
    ["mm/dd/yyyy hh:mm", 4018.99999998843, "01/01/1911 00:00"],
    ["[hh]:mm:ss.00", 4018.99999998843, "96456:00:00.00"],
    ["[mm]:ss.000", 4018.99999998843, "5787359:59.999"],
    ["[ss].00", 0.00001, "00.86"],
    ["hh .00 .000", 0.70707, "16 .84 .848"],
    ["h:mm a/p", 0.6, "2:24 p"],
    ["yyyy-mm-dd h:mm", 2958465.5, "9999-12-31 12:00"],
  ]);

  test("the 1904 date system", () => {
    expect(SSF.format("yyyy-mm-dd", 0, { date1904: true })).toBe("1904-01-01");
    expect(SSF.format("[h]:mm", 1.5, { date1904: true })).toBe("36:00");
  });
});

test("separators of the locale replace those of the code only", () => {
  setNumberSeparators({ decimal: ",", group: "\u00a0" });
  try {
    expect(formatValue('#,##0.00" (v1.2)"', 1234.5)).toBe(
      "1\u00a0234,50 (v1.2)"
    );
  } finally {
    setNumberSeparators();
  }
});

test("which codes are dates and which are valid", () => {
  expect(is_date('0"d"')).toBe(false);
  expect(is_date("[$-405]d. mmmm yyyy")).toBe(true);
  expect(isValidFormatCode("d. mmmm yyyy")).toBe(true);
  expect(isValidFormatCode("0.00.")).toBe(true);
  expect(isValidFormatCode("0 Kč")).toBe(false); // needs quotes
  expect(isValidFormatCode("0 zł")).toBe(true);
  expect(isValidFormatCode("[h")).toBe(false);
  expect(isValidFormatCode("hhh:mm")).toBe(true); // read as hh:mm
});

test("many fractions and long codes are formatted in linear time", () => {
  const started = performance.now();
  for (let i = 0; i < 20000; i += 1) {
    formatValue("# ?????/?????", Math.PI * i);
  }
  formatValue("#,".repeat(200000) + "0", 5);
  formatValue(",".repeat(200000) + "0", 5);
  formatValue('" '.repeat(200000), 5);
  expect(performance.now() - started).toBeLessThan(5000);
});

test("date, time and percent codes", () => {
  const kind = (fa) => [formatHasDate(fa), formatHasTime(fa)];
  expect(kind("0.00E+00")).toEqual([false, false]);
  expect(kind("h:mm AM/PM")).toEqual([false, true]);
  expect(kind("[h]:mm")).toEqual([false, true]);
  expect(kind('"a;b"d.m.yyyy h:mm')).toEqual([true, true]);
  expect(getFormatCategory("[h]:mm")).toBe("time");
  expect(isPercentFormat('"a;b"0%')).toBe(true);
  expect(resolveTypedInput("5", "0.00E+00")).toMatchObject({ t: "n" });
  expect(resolveTypedInput("9:30 PM", "h:mm")).toMatchObject({ fa: "h:mm" });
});

test("long codes are classified in linear time", () => {
  const started = performance.now();
  ["h", "m", "[", "e", '"', "h "].forEach((x) => {
    const fa = x.repeat(100000);
    formatHasDate(fa);
    formatHasTime(fa);
    isPercentFormat(fa);
  });
  expect(performance.now() - started).toBeLessThan(5000);
});

test("General rounds to 11 characters before it uses an exponent", () => {
  expect(formatValue("General", 9999999999.9)).toBe("10000000000");
  expect(formatValue("General", 99999999999.5)).toBe("1E+11");
});
