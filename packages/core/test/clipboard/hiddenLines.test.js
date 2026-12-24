import { cell, input, makeContext, values } from "../formula/helpers";
import { copy, mockClipboard, paste, written } from "./helpers";
import { rangeToClipboard } from "../../src/modules/clipboard";
import { handleCopy } from "../../src/events/copy";

beforeEach(mockClipboard);

function list(hidden, filtered = []) {
  const ctx = makeContext();
  [1, 2, 3, 4, 5].forEach((i) => input(ctx, `A${i}`, `v${i}`));
  const rowhidden = {};
  [...hidden, ...filtered].forEach((r) => (rowhidden[r] = 0));
  const [file] = ctx.luckysheetfile;
  ctx.config = { rowhidden };
  file.config = ctx.config;
  if (filtered.length > 0) file.advancedFilter = { hidden: filtered };
  return ctx;
}

test("rows hidden by hand are copied and pasted into", () => {
  const ctx = list([2]);
  copy(ctx, "A1", "A5");
  expect(written.text.split("\r\n")).toEqual(["v1", "v2", "v3", "v4", "v5"]);
  paste(ctx, "C1");
  expect(values(ctx, "C1", "C5").flat()).toEqual([
    "v1",
    "v2",
    "v3",
    "v4",
    "v5",
  ]);
});

test("rows a filter hides are not copied, but pasted into", () => {
  const ctx = list([], [2]);
  copy(ctx, "A1", "A5");
  paste(ctx, "C1");
  expect(values(ctx, "C1", "C5").flat()).toEqual([
    "v1",
    "v2",
    "v4",
    "v5",
    undefined,
  ]);
});

test("hidden columns are copied", () => {
  const ctx = makeContext();
  input(ctx, "A1", "a");
  input(ctx, "B1", "b");
  ctx.config = { colhidden: { 1: 0 } };
  ctx.luckysheetfile[0].config = ctx.config;
  const { text } = rangeToClipboard(ctx, "id_1", [
    { row: [0, 0], column: [0, 1] },
  ]);
  expect(text).toBe("a\tb");
  copy(ctx, "A1", "B1");
  paste(ctx, "A1", "id_2");
  expect(values(ctx, "A1", "B1", "id_2")).toEqual([["a", "b"]]);
});

test("a merged area is as high as its copied rows", () => {
  const ctx = list([], [1]);
  const { data } = ctx.luckysheetfile[0];
  ctx.config.merge = { "0_0": { r: 0, c: 0, rs: 3, cs: 1 } };
  data[0][0].mc = { r: 0, c: 0, rs: 3, cs: 1 };
  data[1][0] = { mc: { r: 0, c: 0 } };
  data[2][0] = { mc: { r: 0, c: 0 } };
  copy(ctx, "A1", "A5");
  paste(ctx, "A1", "id_2");
  expect(ctx.config.merge).toEqual({ "0_0": { r: 0, c: 0, rs: 2, cs: 1 } });
  expect(values(ctx, "A1", "A4", "id_2").flat()).toEqual([
    "v1",
    undefined,
    "v4",
    "v5",
  ]);
  expect(cell(ctx, "A3", "id_2").mc).toBeUndefined();
});

test("conditional formats go with their rows and with several ranges", () => {
  const rule = (row, column) => ({
    type: "default",
    cellrange: [{ row, column }],
    format: { textColor: "#ff0000" },
    conditionName: "greaterThan",
    conditionRange: [],
    conditionValue: [1],
  });
  let ctx = list([], [1]);
  ctx.luckysheetfile[0].luckysheet_conditionformat_save = [
    rule([2, 3], [0, 0]),
  ];
  copy(ctx, "A1", "A5");
  paste(ctx, "A1", "id_2");
  expect(
    ctx.luckysheetfile[1].luckysheet_conditionformat_save[0].cellrange
  ).toEqual([{ row: [1, 2], column: [0, 0] }]);

  ctx = list([]);
  ctx.luckysheetfile[0].luckysheet_conditionformat_save = [
    rule([3, 4], [0, 0]),
  ];
  ctx.luckysheet_select_save = [
    { row: [0, 0], column: [0, 0], row_focus: 0, column_focus: 0 },
    { row: [3, 4], column: [0, 0], row_focus: 3, column_focus: 0 },
  ];
  expect(handleCopy(ctx)).toBe(true);
  paste(ctx, "A1", "id_2");
  expect(values(ctx, "A1", "A3", "id_2").flat()).toEqual(["v1", "v4", "v5"]);
  expect(
    ctx.luckysheetfile[1].luckysheet_conditionformat_save[0].cellrange
  ).toEqual([{ row: [1, 2], column: [0, 0] }]);
});

test("every border of a long table is pasted", () => {
  const n = 3000;
  const ctx = makeContext({ rows: n, cols: 16 });
  const { data } = ctx.luckysheetfile[0];
  for (let r = 0; r < n; r += 1) {
    for (let c = 0; c < 8; c += 1) data[r][c] = { v: r };
  }
  const range = [{ row: [0, n - 1], column: [0, 7] }];
  ctx.config = {
    borderInfo: [
      {
        rangeType: "range",
        borderType: "border-all",
        style: "1",
        color: "#000",
        range,
      },
    ],
  };
  ctx.luckysheetfile[0].config = ctx.config;
  copy(ctx, "A1", `H${n}`);
  paste(ctx, "I1");
  expect(ctx.config.borderInfo.length).toBe(n * 8 + 1);
});

test("whole columns are written down to the last cell in use", () => {
  const ctx = makeContext({ rows: 500, cols: 8 });
  input(ctx, "A2", "a");
  input(ctx, "D3", "d");
  const text = (from, to) => {
    copy(ctx, from, to);
    return written.text.split("\r\n");
  };
  expect(text("A1", "B500")).toEqual(["\t", "a\t", "\t"]);
  expect(text("A1", "H500")).toEqual(["\t\t\t", "a\t\t\t", "\t\t\td"]);
  expect(text("A2", "H2")).toEqual(["a\t\t\t"]);
  // a block keeps its size
  expect(text("A2", "B5")).toEqual(["a\t", "\t", "\t", "\t"]);
});
