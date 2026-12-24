import { makeContext, input, cell, value } from "../formula/helpers";
import { clearCell, getCellValue, setCellValue } from "../../src/api";
import { placeImageInCell } from "../../src/modules/cellImageEdit";

const rich = () => {
  const ctx = makeContext();
  ctx.luckysheetfile[0].data[0][0] = {
    ct: { fa: "0.00", t: "inlineStr", s: [{ v: "rich" }] },
    bl: 1,
  };
  return ctx;
};

describe("API: the content of a cell", () => {
  test.each([
    ["clearCell", (ctx) => clearCell(ctx, 0, 0)],
    ["setCellValue(null)", (ctx) => setCellValue(ctx, 0, 0, null, null)],
    ['setCellValue("")', (ctx) => setCellValue(ctx, 0, 0, "", null)],
  ])("%s empties rich text and pictures, formats stay", (_name, clear) => {
    let ctx = rich();
    clear(ctx);
    expect(getCellValue(ctx, 0, 0)).toBeNull();
    expect(cell(ctx, "A1")).toEqual({ ct: { fa: "0.00", t: "g" }, bl: 1 });
    ctx = makeContext();
    placeImageInCell(ctx, 0, 0, { src: "data:image/png;base64,AAAA" });
    clear(ctx);
    expect(cell(ctx, "A1").img).toBeUndefined();
  });

  test("formats alone leave the formula and rich text", () => {
    const ctx = makeContext();
    input(ctx, "A1", "5");
    input(ctx, "B1", "=A1*2");
    setCellValue(ctx, 0, 1, { bg: "#f00", ct: { fa: "0.0", t: "n" } }, null);
    input(ctx, "A1", "7");
    expect(value(ctx, "B1")).toBe(14);
    expect(cell(ctx, "B1")).toMatchObject({
      f: "=A1*2",
      bg: "#f00",
      m: "14.0",
    });
    const other = rich();
    setCellValue(other, 0, 0, { it: 1 }, null);
    expect(getCellValue(other, 0, 0)).toBe("rich");
  });
});
