import { makeContext, input } from "../formula/helpers";
import { getPrintUsedRange } from "../../src/modules/pageSetup";
import { handleBorder } from "../../src/modules/toolbar";
import { applyCellStyle } from "../../src/modules/formatCells";

const thin = { style: "1", color: "#000" };
const A1 = { row: [0, 0], column: [0, 0] };

function setup() {
  const ctx = makeContext({ rows: 40, cols: 10 });
  input(ctx, "A1", "5");
  ctx.luckysheet_select_save = [{ row: [0, 39], column: [0, 9] }];
  return ctx;
}
const used = (ctx) => getPrintUsedRange(ctx, ctx.luckysheetfile[0]);

describe("borders and the printed range", () => {
  test("No Border and the Normal style print nothing more", () => {
    let ctx = setup();
    handleBorder(ctx, "border-none");
    expect(used(ctx)).toEqual(A1);
    ctx = setup();
    applyCellStyle(ctx, "normal");
    expect(used(ctx)).toEqual(A1);
  });

  test("removed borders do not print, those left do", () => {
    const ctx = setup();
    ctx.luckysheet_select_save = [{ row: [0, 9], column: [0, 3] }];
    handleBorder(ctx, "border-all");
    expect(used(ctx)).toEqual({ row: [0, 9], column: [0, 3] });
    ctx.luckysheet_select_save = [{ row: [5, 9], column: [0, 3] }];
    handleBorder(ctx, "border-none");
    expect(used(ctx)).toEqual({ row: [0, 4], column: [0, 3] });
  });

  test("borders kept with the cells of an imported sheet print", () => {
    const ctx = setup();
    const sheet = ctx.luckysheetfile[0];
    sheet.data[7][2] = { sourceBorder: { b: thin } };
    expect(used(ctx)).toEqual(A1);
    ctx.config = { sourceBorders: true };
    sheet.config = ctx.config;
    expect(used(ctx)).toEqual({ row: [0, 7], column: [0, 2] });
  });
});
