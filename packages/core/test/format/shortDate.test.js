import { cell, input, makeContext, value } from "../formula/helpers";
import {
  formatValue,
  numberSeparatorsForLocale,
  resolveTypedInput,
  setFormatLocale,
  setNumberSeparators,
} from "../../src/modules/format";

const settings = (locale) => {
  setNumberSeparators(numberSeparatorsForLocale(locale));
  setFormatLocale({ locale });
};
afterEach(() => {
  setFormatLocale({ locale: "" });
  setNumberSeparators();
});

// formats 14 and 22 of a workbook, "*3/14/2012" in Format Cells
test.each([
  ["cs-CZ", "24.12.2026", "24.12.2026 13:30"],
  ["pl-PL", "24.12.2026", "24.12.2026 13:30"],
  ["en-GB", "24/12/2026", "24/12/2026 13:30"],
  ["nl-NL", "24-12-2026", "24-12-2026 13:30"],
  ["sv-SE", "2026-12-24", "2026-12-24 13:30"],
  ["en-US", "12/24/2026", "12/24/2026 13:30"],
])("the short date of %s", (locale, date, dateTime) => {
  settings(locale);
  expect(formatValue("m/d/yyyy", 46380)).toBe(date);
  expect(formatValue("m/d/yyyy h:mm", 46380.5625)).toBe(dateTime);
  expect(formatValue("mm/dd/yy", 46380)).toBe("12/24/26");
});

test("formulas that give a date show it", () => {
  settings("cs-CZ");
  const ctx = makeContext();
  input(ctx, "A1", "=DATE(2026,12,24)");
  input(ctx, "A2", '=TEXT(A1,"m/d/yyyy")');
  expect(cell(ctx, "A1").m).toBe("24.12.2026");
  expect(value(ctx, "A2")).toBe("12/24/2026");
});

test("a date is typed over it as it is shown", () => {
  settings("cs-CZ");
  expect(resolveTypedInput("3.4.2026", "m/d/yyyy")).toEqual({
    v: 46115,
    fa: "m/d/yyyy",
    t: "d",
  });
});
