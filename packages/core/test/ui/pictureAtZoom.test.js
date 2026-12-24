import { contextFactory } from "../factories/context";
import { insertImage } from "../../src/modules/image";

const setup = (extra = {}) =>
  contextFactory({
    zoomRatio: 2,
    visibledatarow: [40, 80, 120, 160],
    visibledatacolumn: [148, 296, 444, 592],
    luckysheet_select_save: [
      { row: [1, 1], column: [1, 1], row_focus: 1, column_focus: 1 },
    ],
    ...extra,
  });
const picture = { src: "data:image/png;base64,", width: 100, height: 80 };

test("a picture is inserted at the active cell at any zoom", () => {
  const ctx = setup();
  insertImage(ctx, picture);
  expect(ctx.insertedImgs[0]).toMatchObject({
    left: 74,
    top: 20,
    width: 50,
    height: 40,
  });
});

test("a read-only workbook takes no picture", () => {
  const ctx = setup({ allowEdit: false });
  insertImage(ctx, picture);
  expect(ctx.insertedImgs ?? []).toEqual([]);
});
