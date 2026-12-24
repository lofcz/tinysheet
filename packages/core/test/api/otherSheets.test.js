import { contextFactory } from "../factories/context";
import { api } from "../../src";

test("formatting a cell of another sheet keeps the shown sheet's settings", () => {
  const config = { columnlen: { 0: 200 }, rowReadOnly: { 1: 1 } };
  const ctx = contextFactory({ config });
  ctx.luckysheetfile[0].config = config;
  api.setCellFormat(ctx, 0, 0, "bl", 1, { id: "id_2" });
  api.setCellFormatByRange(
    ctx,
    "bl",
    1,
    { row: [0, 1], column: [0, 0] },
    { id: "id_2" }
  );
  expect(ctx.config).toEqual(config);
  expect(ctx.luckysheetfile[1].data[1][0].bl).toBe(1);
});
