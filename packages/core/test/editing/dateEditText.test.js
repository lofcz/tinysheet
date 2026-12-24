import { cell, makeContext, value } from "../formula/helpers";
import { select } from "../clipboard/helpers";
import { getCellEditText, updateCell } from "../../src/modules/cell";
import {
  formatValue,
  numberSeparatorsForLocale,
  resolveTypedInput,
  setFormatLocale,
  setNumberSeparators,
} from "../../src/modules/format";
import { replaceAllMatches } from "../../src/modules/searchReplace";

afterEach(() => {
  setFormatLocale({ locale: "" });
  setNumberSeparators();
});

function dated(fa, v) {
  const ctx = makeContext();
  ctx.luckysheetfile[0].data[0][0] = {
    v,
    m: formatValue(fa, v),
    ct: { fa, t: "d" },
  };
  return ctx;
}
const editText = (fa, v) =>
  getCellEditText(0, 0, dated(fa, v).luckysheetfile[0].data);

test("a date is edited whole when its format leaves parts out", () => {
  expect(editText("yyyy-MM-dd", 43831)).toBe("2020-01-01");
  expect(editText("d-mmm", 43831)).toBe("1/1/2020");
  expect(editText("mmm-yy", 43905)).toBe("3/15/2020");
  expect(editText("h:mm", 0.75)).toBe("18:00");
  expect(editText("h:mm", 0.75 + 9 / 86400)).toBe("18:00:09");
  expect(editText("h:mm", 44000.75)).toBe("6/18/2020 18:00");
  expect(editText("yyyy-MM-dd", 44000.5)).toBe("6/18/2020 12:00");
});

test("in the order of the locale, and is read back as the same date", () => {
  setNumberSeparators(numberSeparatorsForLocale("cs-CZ"));
  setFormatLocale({ locale: "cs-CZ" });
  [44000, 44000.75, 44000.75 + 5 / 86400].forEach((v) => {
    const text = editText("dddd d. mmmm", v);
    expect(text).toMatch(/^18\.6\.2020/);
    expect(resolveTypedInput(text, "d-mmm").v).toBeCloseTo(v, 6);
  });
});

test("the time is not left out where the format has the day first", () => {
  expect(editText("d.m.yyyy", 44000.5)).toBe("2020-06-18 12:00");
  expect(resolveTypedInput("2020-06-18 12:00", "d.m.yyyy").v).toBe(44000.5);
});

test("a number that is no date is edited as the number", () => {
  expect(editText("d.m.yyyy", -1)).toBe("-1");
  expect(resolveTypedInput("-1", "d.m.yyyy").v).toBe(-1);
});

test("Replace does not change the year of a date shown without it", () => {
  const ctx = dated("d-mmm", 43831);
  select(ctx, "C3");
  replaceAllMatches(ctx, "Jan", "Feb");
  expect(value(ctx, "A1")).toBe(43831);
  replaceAllMatches(ctx, "2020", "2021");
  expect(value(ctx, "A1")).toBe(44197);
  expect(cell(ctx, "A1").ct.fa).toBe("d-mmm");
});

describe("an entry of several lines", () => {
  const type = (ctx, text) => {
    const editor = document.createElement("div");
    editor.textContent = text;
    Object.defineProperty(editor, "innerText", { value: text });
    updateCell(ctx, 0, 0, editor);
    return cell(ctx, "A1");
  };
  test("has the font size of the workbook", () => {
    const ctx = makeContext();
    ctx.defaultFontSize = 11;
    const entered = type(ctx, "a\nb");
    expect(entered.fs).toBe(11);
    expect(entered.ct.s).toEqual([{ v: "a\r\nb", fs: 11 }]);
  });
  test("does not show the apostrophe that makes it a text", () => {
    expect(type(makeContext(), "'01\n02").ct.s[0].v).toBe("01\r\n02");
  });
});
