import { input, makeContext, value } from "../formula/helpers";
import { createPivotTable } from "../../src/modules/pivot";
import {
  replaceAllMatches,
  replaceNextMatch,
} from "../../src/modules/searchReplace";

/** Regions and sales with their report in B3 of the second sheet. */
function report() {
  const ctx = makeContext({ rows: 40, cols: 12 });
  [
    ["Region", "Sales"],
    ["East", "10"],
    ["West", "30"],
  ].forEach((row, r) =>
    row.forEach((v, c) => input(ctx, `${"AB"[c]}${r + 1}`, v))
  );
  const { error } = createPivotTable(
    ctx,
    { sheetId: "id_1", range: { row: [0, 2], column: [0, 1] } },
    { newSheet: false, sheetId: "id_2", anchor: { r: 2, c: 1 } }
  );
  expect(error).toBeUndefined();
  ctx.currentSheetId = "id_2";
  input(ctx, "H1", "PivotTable1", "id_2");
  return ctx;
}

const select = (r, c) => [
  { row: [r, r], column: [c, c], row_focus: r, column_focus: c },
];

test("Replace All leaves the PivotTable reports", () => {
  const ctx = report();
  const shown = value(ctx, "B3", "id_2");
  expect(shown).toBe("PivotTable1");
  ctx.luckysheet_select_save = select(0, 0);
  expect(replaceAllMatches(ctx, "PivotTable1", "x", {})).toBe(1);
  expect(value(ctx, "B3", "id_2")).toBe(shown);
  expect(value(ctx, "H1", "id_2")).toBe("x");
});

test("Replace on a report says that it cannot change", () => {
  const ctx = report();
  ctx.luckysheet_select_save = select(2, 1);
  expect(replaceNextMatch(ctx, "PivotTable1", "x", {})).toEqual({
    replaced: 0,
    next: null,
  });
  expect(value(ctx, "B3", "id_2")).toBe("PivotTable1");
  expect(ctx.protectionAlert?.message).toBeTruthy();
});
