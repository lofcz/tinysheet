import { makeContext, input, cell } from "../formula/helpers";
import { deleteCells, insertCells } from "../../src/modules/shiftCells";
import { getBorderInfoCompute } from "../../src/modules/border";
import { handleBorder } from "../../src/modules/toolbar";

const thin = { style: "1", color: "#000" };

/** B2 is red with a border and a list, C2 plain. */
function setup() {
  const ctx = makeContext();
  ctx.config = {};
  ctx.luckysheetfile[0].config = ctx.config;
  input(ctx, "B2", "5");
  Object.assign(cell(ctx, "B2"), {
    bg: "#f00",
    ct: { fa: "0.00", t: "n" },
    m: "5.00",
  });
  input(ctx, "B3", "below");
  ctx.luckysheet_select_save = [{ row: [1, 1], column: [1, 1] }];
  handleBorder(ctx, "border-all");
  ctx.luckysheetfile[0].dataVerification = {
    "1_1": { type: "dropdown", value1: "5,6", checked: true },
  };
  return ctx;
}

describe("inserted cells take the formats of the ones before them", () => {
  test("from above", () => {
    const ctx = setup();
    insertCells(ctx, { row: [2, 3], column: [1, 2] }, "down");
    ["B3", "B4"].forEach((at) =>
      expect(cell(ctx, at)).toEqual({ bg: "#f00", ct: { fa: "0.00", t: "n" } })
    );
    expect(cell(ctx, "C3")).toBeNull();
    expect(cell(ctx, "B5").v).toBe("below");
    expect(cell(ctx, "B5").bg).toBeUndefined();
    const borders = getBorderInfoCompute(ctx);
    expect(borders["3_1"]).toMatchObject({
      l: thin,
      r: thin,
      t: thin,
      b: thin,
    });
    expect(borders["3_2"]).toBeUndefined();
    expect(ctx.luckysheetfile[0].dataVerification["3_1"]).toEqual({
      type: "dropdown",
      value1: "5,6",
    });
  });

  test("from the left, none at the edge of the sheet", () => {
    const ctx = setup();
    insertCells(ctx, { row: [1, 1], column: [2, 2] }, "right");
    expect(cell(ctx, "C2").bg).toBe("#f00");
    insertCells(ctx, { row: [1, 1], column: [0, 0] }, "right");
    expect(cell(ctx, "A2")).toBeNull();
    insertCells(ctx, { row: [0, 0], column: [1, 1] }, "down");
    expect(cell(ctx, "B1")).toBeNull();
  });

  test("not where cells are deleted", () => {
    const ctx = setup();
    deleteCells(ctx, { row: [2, 2], column: [1, 1] }, "up");
    expect(cell(ctx, "B3")).toBeNull();
  });
});
