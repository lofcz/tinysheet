import { makeContext, input, values } from "../formula/helpers";
import { getBorderInfoCompute } from "../../src/modules/border";
import { handleMerge } from "../../src/modules/toolbar";

const thin = { style: "1", color: "#000" };
const all = { l: thin, r: thin, t: thin, b: thin };

/** "l r t b" of the cells A1:C1. */
const lines = (ctx) => {
  const borders = getBorderInfoCompute(ctx);
  return [0, 1, 2].map((c) =>
    ["l", "r", "t", "b"].filter((side) => borders[`0_${c}`]?.[side]).join("")
  );
};

test("cells of an imported sheet keep their borders when merged and split", () => {
  const ctx = makeContext();
  const sheet = ctx.luckysheetfile[0];
  input(ctx, "B1", "x");
  for (let c = 0; c < 3; c += 1) {
    sheet.data[0][c] = { ...sheet.data[0][c], sourceBorder: all };
  }
  ctx.config = { sourceBorders: true };
  sheet.config = ctx.config;
  ctx.luckysheet_select_save = [{ row: [0, 0], column: [0, 2] }];
  handleMerge(ctx, "merge-all");
  expect(lines(ctx)).toEqual(["ltb", "tb", "rtb"]);
  handleMerge(ctx, "merge-cancel");
  expect(lines(ctx)).toEqual(["lrtb", "lrtb", "lrtb"]);
  expect(values(ctx, "A1", "C1")).toEqual([["x", undefined, undefined]]);
});
