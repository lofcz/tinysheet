import { makeContext } from "../formula/helpers";
import { select } from "../clipboard/helpers";
import { moveAfterEnter } from "../../src/modules/navigation";
import { protectSheet } from "../../src/modules/protection";

test("Tab after an entry goes to the next unlocked cell, merged ones whole", () => {
  const ctx = makeContext();
  const [file] = ctx.luckysheetfile;
  const mc = { r: 2, c: 3 };
  file.data[0][0] = { lo: 0 };
  file.data[2][3] = { lo: 0, mc: { ...mc, rs: 1, cs: 2 } };
  file.data[2][4] = { mc };
  ctx.config = { merge: { "2_3": { ...mc, rs: 1, cs: 2 } } };
  file.config = ctx.config;
  protectSheet(ctx, "id_1", {});
  ctx.config = file.config;
  select(ctx, "A1");
  moveAfterEnter(ctx, "right");
  expect(ctx.luckysheet_select_save).toMatchObject([
    { row: [2, 2], column: [3, 4], row_focus: 2, column_focus: 3 },
  ]);
  moveAfterEnter(ctx, "left");
  expect(ctx.luckysheet_select_save).toMatchObject([
    { row: [0, 0], column: [0, 0] },
  ]);
});
