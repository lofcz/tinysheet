import { contextFactory } from "../factories/context";
import { deleteCells, insertCells } from "../../src/modules/shiftCells";
import { getBorderInfoCompute } from "../../src/modules/border";

const setup = (config = {}, extra = {}) => {
  const data = Array.from({ length: 10 }, () => Array(5).fill(null));
  for (let r = 0; r < 6; r += 1) data[r][1] = { v: r, m: String(r) };
  return contextFactory({
    luckysheetfile: [{ id: "id_1", name: "S", order: 0, data, config }],
    config,
    luckysheetCellUpdate: [],
    ...extra,
  });
};
const at = (r1, r2, c1, c2) => ({ row: [r1, r2], column: [c1, c2] });
const column = (ctx) =>
  ctx.luckysheetfile[0].data.map((row) => row[1]?.v ?? null);

describe("cells that shift", () => {
  test.each([
    ["row", { rowReadOnly: { 5: 1 } }],
    ["column", { colReadOnly: { 1: 1 } }],
    ["cell", { cellReadOnly: { "5_1": 1 } }],
  ])("a read-only %s in their way keeps them", (_name, config) => {
    const ctx = setup(config);
    expect(insertCells(ctx, at(2, 2, 1, 1), "down")).toBe(false);
    expect(deleteCells(ctx, at(2, 2, 1, 1), "up")).toBe(false);
    expect(column(ctx).slice(0, 7)).toEqual([0, 1, 2, 3, 4, 5, null]);
  });

  test("read-only cells elsewhere do not matter", () => {
    const ctx = setup({ rowReadOnly: { 0: 1 }, colReadOnly: { 3: 1 } });
    expect(insertCells(ctx, at(2, 2, 1, 1), "down")).toBe(true);
    expect(column(ctx).slice(0, 7)).toEqual([0, 1, null, 2, 3, 4, 5]);
  });

  test("a read-only workbook refuses them", () => {
    const ctx = setup({}, { allowEdit: false });
    expect(insertCells(ctx, at(2, 2, 1, 1), "down")).toBe(false);
    expect(deleteCells(ctx, at(2, 2, 1, 1), "up")).toBe(false);
  });
});

describe("borders wider than the shifted cells", () => {
  const all = (range) => ({
    rangeType: "range",
    borderType: "border-all",
    color: "#000",
    style: "1",
    range: [range],
  });
  const bordered = (ctx) =>
    Object.entries(getBorderInfoCompute(ctx, "id_1"))
      .filter(([, b]) => b.l && b.r && b.t && b.b)
      .map(([key]) => key)
      .sort();

  test("follow the cells pushed down", () => {
    const ctx = setup({ borderInfo: [all(at(0, 5, 0, 2))] });
    insertCells(ctx, at(2, 2, 1, 1), "down");
    expect(bordered(ctx)).toContain("6_1");
    expect(bordered(ctx)).not.toContain("6_0");
  });

  test("go away with the deleted cells", () => {
    const ctx = setup({ borderInfo: [all(at(2, 2, 0, 2))] });
    deleteCells(ctx, at(2, 2, 1, 1), "up");
    expect(bordered(ctx)).toEqual(["2_0", "2_2"]);
  });
});
