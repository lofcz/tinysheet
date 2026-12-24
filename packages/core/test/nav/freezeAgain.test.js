import { contextFactory } from "../factories/context";
import { freezePanes } from "../../src/modules/freeze";

test("Freeze Top Row of a scrolled sheet with a frozen column", () => {
  const ctx = contextFactory({
    visibledatarow: Array.from({ length: 60 }, (_, i) => (i + 1) * 20),
    cellmainHeight: 300,
    cellmainWidth: 500,
  });
  freezePanes(ctx, "firstColumn");
  ctx.scrollTop = 400;
  freezePanes(ctx, "topRow");
  expect(ctx.luckysheetfile[0].frozen).toEqual({
    type: "rangeRow",
    top: 20,
    range: { row_focus: 20, column_focus: 0 },
  });
  expect(ctx.scrollTop).toBe(400);
});
