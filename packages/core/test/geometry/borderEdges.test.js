import { makeContext } from "../formula/helpers";
import { getBorderInfoCompute } from "../../src/modules/border";
import { applyFormatCells } from "../../src/modules/formatCells";
import { deleteRowCol } from "../../src/modules/rowcol";

const line = { style: "1", color: "#f00" };
const borders = (borderType, row, column) => ({
  rangeType: "range",
  borderType,
  ...line,
  range: [{ row, column }],
});

function sheet(...borderInfo) {
  const ctx = makeContext();
  ctx.config.borderInfo = borderInfo;
  ctx.luckysheetfile[0].config = ctx.config;
  return ctx;
}

describe("removing one edge in Format Cells", () => {
  const removeLeft = (ctx, row, column) => {
    ctx.luckysheet_select_save = [{ row, column }];
    applyFormatCells(ctx, { borders: { left: null } });
    return getBorderInfoCompute(ctx);
  };

  test("leaves the lines of the cells around", () => {
    const ctx = sheet(
      borders("border-bottom", [0, 0], [1, 1]),
      borders("border-left", [1, 1], [2, 2]),
      borders("border-left", [1, 1], [1, 1])
    );
    const left = removeLeft(ctx, [1, 1], [1, 1]);
    expect(left["0_1"].b).toEqual(line);
    expect(left["1_2"].l).toEqual(line);
    expect(left["1_1"].l).toBeFalsy();
  });

  test("leaves the lines of hidden rows", () => {
    const ctx = sheet(borders("border-all", [0, 2], [0, 0]));
    ctx.config.rowhidden = { 1: 0 };
    const left = removeLeft(ctx, [0, 2], [0, 0]);
    expect(left["1_0"].r).toEqual(line);
    expect(left["1_0"].l).toBeFalsy();
  });
});

describe("an outline without its first or last cells", () => {
  const outline = (axis) =>
    sheet(
      axis === "row"
        ? borders("border-outside", [1, 4], [1, 1])
        : borders("border-outside", [1, 1], [1, 4])
    );
  test.each([
    ["row", 1, 2, "1_1", "t"],
    ["row", 4, 6, "3_1", "b"],
    ["column", 0, 1, "1_0", "l"],
    ["column", 4, 4, "1_3", "r"],
  ])("%s %d to %d", (type, start, end, key, side) => {
    const ctx = outline(type);
    deleteRowCol(ctx, { type, start, end });
    const cell = getBorderInfoCompute(ctx)[key];
    const sides = ["t", "b", "l", "r"].filter((s) => cell[s]);
    const across = type === "row" ? ["l", "r"] : ["t", "b"];
    expect(sides.sort()).toEqual(across.sort());
    expect(sides).not.toContain(side);
  });

  test("keeps both ends when its middle is deleted", () => {
    const ctx = outline("row");
    deleteRowCol(ctx, { type: "row", start: 2, end: 3 });
    const left = getBorderInfoCompute(ctx);
    expect(left["1_1"].t).toEqual(line);
    expect(left["2_1"].b).toEqual(line);
  });
});
