import { makeContext, value } from "../formula/helpers";
import { select } from "../clipboard/helpers";
import { fillSelectionFromEdge } from "../../src/modules/dropCell";
import "../../src";

/** Column A of `rows` rows; a filter hides every second one. */
function list(rows, rules) {
  const ctx = makeContext({ rows, cols: 3 });
  const [file] = ctx.luckysheetfile;
  const hidden = [];
  for (let r = 2; r < rows; r += 2) hidden.push(r);
  ctx.config = { rowhidden: Object.fromEntries(hidden.map((r) => [r, 0])) };
  file.config = ctx.config;
  file.advancedFilter = { hidden };
  file.data[0][0] = { v: 1, m: "1", ct: { fa: "General", t: "n" } };
  file.luckysheet_conditionformat_save = rules;
  return ctx;
}
const rule = (...rows) => ({
  type: "default",
  conditionName: "greaterThan",
  conditionRange: [],
  conditionValue: ["0"],
  format: { cellColor: "#ff0000" },
  cellrange: rows.map((row) => ({ row, column: [0, 0] })),
});
const covered = ({ cellrange }) =>
  cellrange
    .flatMap(({ row: [a, b] }) =>
      Array.from({ length: b - a + 1 }, (_, i) => a + i)
    )
    .sort((a, b) => a - b);

test("a long filtered list is filled in linear time, with its formats", () => {
  const rows = 30000;
  const ctx = list(rows, [rule([0, 0]), rule([4, 6])]);
  select(ctx, "A1", `A${rows}`);
  const start = Date.now();
  expect(fillSelectionFromEdge(ctx, "down")).toBe(true);
  expect(Date.now() - start).toBeLessThan(6000);
  expect([value(ctx, "A2"), value(ctx, "A3")]).toEqual([1, undefined]);
  const [first, second] = ctx.luckysheetfile[0].luckysheet_conditionformat_save;
  // shown rows take the format, hidden ones keep theirs
  expect(covered(first).slice(0, 5)).toEqual([0, 1, 3, 5, 7]);
  expect(covered(first)).toHaveLength(1 + rows / 2);
  expect(covered(second)).toEqual([4, 6]);
});

test("a rule of the whole list stays as it is", () => {
  const whole = rule([0, 99]);
  const ctx = list(100, [whole]);
  select(ctx, "A1", "A100");
  fillSelectionFromEdge(ctx, "down");
  expect(ctx.luckysheetfile[0].luckysheet_conditionformat_save[0]).toBe(whole);
});
