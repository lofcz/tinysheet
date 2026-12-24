import { input, makeContext, value } from "../formula/helpers";
import {
  autoCloseFormula,
  cycleReferenceAtCaret,
  formulaTextToHTML,
  getCallContext,
  normalizeFormulaCase,
  tokenizeFormula,
} from "../../src/modules/formulaEditor";
import { functionCopy, functionStrChange } from "../../src/modules/formula";
import { expandRowsAndColumns } from "../../src/modules/sheet";

const references = (text) =>
  tokenizeFormula(text)
    .filter((t) => t.type === "reference")
    .map((t) => t.text);

describe("brackets in the formula editor", () => {
  test("a column name is no reference, function or argument separator", () => {
    const f = "=SUM(Table1[Q1],Table1[[#All],[a1:b2]],C1)";
    expect(references(f)).toEqual(["C1"]);
    expect(formulaTextToHTML(f).refCount).toBe(1);
    expect(getCallContext(f, f.length - 1).argIndex).toBe(2);
    expect(normalizeFormulaCase("=sum(t[a1],t[true],b1)", () => true)).toBe(
      "=SUM(t[a1],t[true],B1)"
    );
    expect(cycleReferenceAtCaret("=SUM(T[A1])", 9)).toBeNull();
    expect(autoCloseFormula("=SUM(T[a (b]")).toBe("=SUM(T[a (b])");
    expect(references("=T[a']]+T[a'[]+A1")).toEqual(["A1"]);
  });
  test("a reference to another workbook is not to this one's sheet", () => {
    expect(references("=[1]Sheet1!A1+'[Book 2.xlsx]Data'!B2")).toEqual([
      "[1]Sheet1!A1",
      "'[Book 2.xlsx]Data'!B2",
    ]);
  });
  test("every character is in one token, closed or not", () => {
    ["=T[a", "=T[a'", "=[", "=T[[a],[b]", "=[1]Sheet1!", "=T[a]]"].forEach(
      (f) =>
        expect(
          tokenizeFormula(f)
            .map((t) => t.text)
            .join("")
        ).toBe(f)
    );
  });
});

describe("copying a formula by a direction", () => {
  const copy = (f, mode, step) => functionCopy({}, f, mode, step);
  test("moves the references only", () => {
    expect(copy("='A1-B2'!C3+Table1[D4]&\"E5\"", "down", 2)).toBe(
      "'A1-B2'!C5+Table1[D4]&\"E5\""
    );
    expect(copy("=SUM('a,b (c)'!A:A,$B2:C$3)", "right", 1)).toBe(
      "SUM('a,b (c)'!B:B,$B2:D$3)"
    );
    expect(copy("=A2-1", "left", 0)).toBe("A2-1");
  });
  test("past the edge of the sheet is #REF!", () => {
    expect(copy("=A1+B2", "up", 1)).toBe("#REF!+B1");
    expect(copy("=A1+B2", "left", 1)).toBe("#REF!+A2");
  });
  test("functionStrChange follows inserted and deleted lines", () => {
    const change = (f, ...args) => functionStrChange(f, ...args);
    expect(change("=SUM(A1:A5,'x-y'!B3)", "add", "row", "lefttop", 2, 2)).toBe(
      "SUM(A1:A7,'x-y'!B5)"
    );
    expect(change("=A3", "add", "row", "rightbottom", 2, 1)).toBe("A3");
    expect(change("=B1+SUM(A1:C1)", "del", "col", null, 1, 1)).toBe(
      "#REF!+SUM(A1:B1)"
    );
  });
});

test("whole columns are recalculated in rows added by pasting", () => {
  const ctx = makeContext({ rows: 4, cols: 3 });
  input(ctx, "B1", "=SUM(A:A)");
  input(ctx, "A1", "1");
  expandRowsAndColumns(ctx.luckysheetfile[0].data, 5, 0);
  input(ctx, "A8", "10");
  expect(value(ctx, "B1")).toBe(11);
});
