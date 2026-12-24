import { input, makeContext } from "../formula/helpers";
import {
  getGoToSpecialRanges,
  goToReference,
  parseGoToReference,
} from "../../src/modules/goTo";
import { getGroupedSheetIds } from "../../src/modules/sheet";

function select(ctx, r, c, r2 = r, c2 = c) {
  ctx.luckysheet_select_save = [
    { row: [r, r2], column: [c, c2], row_focus: r, column_focus: c },
  ];
}

test("a hidden sheet is no destination", () => {
  const ctx = makeContext();
  ctx.luckysheetfile[1].hide = 1;
  expect(parseGoToReference(ctx, "'My Sheet'!A1")).toBeNull();
  expect(
    parseGoToReference(ctx, "Items", () => ({
      sheetId: "id_2",
      ranges: [{ row: [0, 0], column: [0, 0] }],
    }))
  ).toBeNull();
  expect(goToReference(ctx, "'My Sheet'!A1")).toBe(false);
  expect(ctx.currentSheetId).toBe("id_1");
});

test("going to a sheet outside the group ends the group", () => {
  const ctx = makeContext();
  ctx.sheetScrollRecord = {};
  ctx.luckysheetfile.push({
    name: "Third",
    id: "id_3",
    order: 2,
    data: [[null, null]],
  });
  ctx.groupedSheetIds = ["id_1", "id_2"];
  goToReference(ctx, "'My Sheet'!A1");
  expect(getGroupedSheetIds(ctx)).toEqual(["id_1", "id_2"]);
  goToReference(ctx, "Third!A1");
  expect(getGroupedSheetIds(ctx)).toEqual([]);
});

test("row differences look at the used range only", () => {
  const ctx = makeContext({ rows: 12, cols: 8 });
  input(ctx, "A1", "1");
  input(ctx, "B1", "1");
  input(ctx, "A2", "1");
  input(ctx, "B2", "2");
  select(ctx, 0, 0, 11, 7);
  expect(getGoToSpecialRanges(ctx, "rowDifferences")).toEqual([
    { row: [1, 1], column: [1, 1] },
  ]);
  expect(getGoToSpecialRanges(ctx, "columnDifferences")).toEqual([
    { row: [1, 1], column: [1, 1] },
  ]);
});
