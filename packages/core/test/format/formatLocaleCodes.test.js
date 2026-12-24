import {
  formatValue,
  getFormatColor,
  isValidFormatCode,
  normalizeFormatCode,
  setFormatLocale,
} from "../../src/modules/format";
import { Parser } from "@lofcz/tinysheet-formula-parser";

const ENGLISH = {
  months:
    "January February March April May June July August September October November December"
      .split(" ")
      .map((name) => [name.slice(0, 3), name]),
  days: "Sunday Monday Tuesday Wednesday Thursday Friday Saturday"
    .split(" ")
    .map((name) => [name.slice(0, 3), name]),
};

// names of Windows, as recorded from Excel in the locale data of numfmt
test.each([
  ["[$-405]d. mmmm yyyy", "24. prosinec 2026"],
  ["[$-405]dddd", "čtvrtek"],
  ["[$-41B]mmmm", "december"],
  ["[$-415]mmmm", "grudzień"],
  ["[$-407]dddd, d. mmmm", "Donnerstag, 24. Dezember"],
  ["[$-F800]dddd, mmmm dd, yyyy", "Thursday, December 24, 2026"],
])("%s", (code, expected) => {
  expect(formatValue(code, 46380)).toBe(expected);
});

// from the calendar table of numfmt, recorded from Excel
test.each([
  [1, "1317-08-29"],
  [36526, "1420-09-25"],
  [46380, "1448-07-15"],
])("the Hijri date of %d", (serial, expected) => {
  expect(formatValue("B2yyyy-mm-dd", serial)).toBe(expected);
});

test("a date that does not exist", () => {
  expect(formatValue("yyyy-mm-dd", -1)).toBe("#####");
  expect(formatValue("yyyy-mm-dd", 2958466)).toBe("#####");
  expect(new Parser().parse('TEXT(-1,"yyyy")').error).toBe("#VALUE!");
});

test("the system date format follows the locale of the workbook", () => {
  setFormatLocale({ locale: "cs-CZ" });
  try {
    expect(formatValue("[$-F800]x", 46380)).toMatch(/^\D*24\. prosin/);
  } finally {
    setFormatLocale({ ...ENGLISH, locale: "" });
  }
});

test("one condition: the rest is General, with the sign", () => {
  expect(formatValue('[<=0]"B"0', -6.3)).toBe("-B6");
  expect(formatValue("[>5]0.0", 3)).toBe("3");
  expect(getFormatColor("[Color12]0", 1)).toBe("#808000");
});

test("typed codes are quoted as Excel quotes them", () => {
  expect(normalizeFormatCode("#,##0.00 Kč")).toBe('#,##0.00 "Kč"');
  expect(normalizeFormatCode("0 Kč;[Red]-0 Kč")).toBe('0 "Kč";[Red]-0 "Kč"');
  expect(normalizeFormatCode("0 zł")).toBe("0 zł");
  expect(normalizeFormatCode("0 [h")).toBe("0 [h");
  expect(isValidFormatCode("0 Kč")).toBe(false);
});

test("Chinese groups of four digits", () => {
  expect(formatValue("w", 300101886.436)).toBe("3亿0010万1886.436");
  expect(formatValue("w0", 1230000000)).toBe("12亿3000万");
  expect(formatValue("w0.00", -10005)).toBe("-1万0005.00");
});
