import { makeContext, input, values } from "../formula/helpers";
import { mergeCells } from "../../src/api/merge";
import { handleMerge, handleSort } from "../../src/modules/toolbar";

test("Merge Across of one column merges nothing", () => {
  const ctx = makeContext();
  ["3", "1", "2"].forEach((v, i) => input(ctx, `A${i + 1}`, v));
  ctx.luckysheet_select_save = [{ row: [0, 2], column: [0, 0] }];
  handleMerge(ctx, "merge-horizontal");
  expect(ctx.config.merge ?? {}).toEqual({});
  handleSort(ctx, true);
  expect(values(ctx, "A1", "A3")).toEqual([[1], [2], [3]]);
});

test("one cell merged through the API does not stop a sort", () => {
  const ctx = makeContext();
  ["3", "1", "2"].forEach((v, i) => input(ctx, `A${i + 1}`, v));
  const ranges = [{ row: [0, 2], column: [0, 0] }];
  mergeCells(ctx, ranges, "merge-horizontal");
  expect(ctx.config.merge["1_0"]).toBeDefined();
  ctx.luckysheet_select_save = ranges;
  handleSort(ctx, true);
  expect(values(ctx, "A1", "A3")).toEqual([[1], [2], [3]]);
  expect(ctx.config.merge).toEqual({});
  expect(ctx.luckysheetfile[0].data[0][0].mc).toBeUndefined();
});
