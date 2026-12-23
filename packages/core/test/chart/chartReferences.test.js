import { parseChartRange, readChartRange, stripChartParens } from "../../src";

const LIMIT_MS = 5000;
const book = (data) => ({ luckysheetfile: [{ id: "1", name: "S", data }] });
const parse = (text) => parseChartRange(book(), text, "1");

function timed(run) {
  const start = performance.now();
  const out = run();
  expect(performance.now() - start).toBeLessThan(LIMIT_MS);
  return out;
}

test("parentheses come off only in pairs", () => {
  expect(stripChartParens(" ( (A1) ) ")).toBe("A1");
  expect(stripChartParens("(A1),(B1)")).toBe("(A1),(B1)");
  expect(stripChartParens("('a)b'!A1)")).toBe("'a)b'!A1");
  expect(stripChartParens("((A1)")).toBe("((A1)");
});

test("deeply nested parentheses are read in linear time", () => {
  const n = 60000;
  const range = timed(() => parse(`${"(".repeat(n)}A1${")".repeat(n)}`));
  expect(range).toEqual({ sheetId: "1", row: [0, 0], column: [0, 0] });
});

test("a reference past the last row or column of a sheet is none", () => {
  expect(parse("S!$XFD$1048576").row).toEqual([1048575, 1048575]);
  ["XFE1", "A1:ZZZ5", "A1048577", "A:XFE", "1:1048577", "A0"].forEach((t) =>
    expect(parse(t)).toBeNull()
  );
});

test("a block far wider than its data is not read cell by cell", () => {
  const data = Array.from({ length: 5000 }, () => [null]);
  const range = { sheetId: "1", row: [0, 4999], column: [0, 16383] };
  const cells = timed(() => readChartRange(book(data), range));
  expect(cells.length).toBeLessThan(1100000);
});
