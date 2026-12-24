import { makeContext, input } from "../formula/helpers";
import { getBorderInfoCompute } from "../../src/modules/border";
import { insertRowCol } from "../../src/modules/rowcol";

const insert = (ctx, type, index, direction = "lefttop", count = 1) =>
  insertRowCol(ctx, { type, index, count, direction, id: "id_1" });

const line = { style: "1", color: "#f00" };

function sheet() {
  const ctx = makeContext({ rows: 6, cols: 4 });
  input(ctx, "A2", "12");
  Object.assign(ctx.luckysheetfile[0].data[1][0], {
    bg: "#ffff00",
    ct: { fa: "0.00", t: "n" },
  });
  ctx.luckysheetfile[0].data[2][0] = { v: "below", bg: "#ff0000" };
  ctx.luckysheetfile[0].config = ctx.config;
  return ctx;
}

describe("inserted rows and columns take the formats before them", () => {
  test.each([
    ["lefttop", 2],
    ["rightbottom", 1],
  ])("rows, %s", (direction, index) => {
    const ctx = sheet();
    insert(ctx, "row", index, direction, 2);
    const { data } = ctx.luckysheetfile[0];
    const cell = { bg: "#ffff00", ct: { fa: "0.00", t: "n" } };
    expect([data[2][0], data[3][0]]).toEqual([cell, cell]);
    expect(data[2][0]).not.toBe(data[3][0]);
    expect(data[4][0].v).toBe("below");
  });

  test("columns", () => {
    const ctx = sheet();
    insert(ctx, "column", 1);
    expect(ctx.luckysheetfile[0].data[1][1].bg).toBe("#ffff00");
  });

  test("nothing before the first row nor when the sheet only grows", () => {
    const ctx = sheet();
    ctx.luckysheetfile[0].data[5][0] = { bg: "#00ff00" };
    insert(ctx, "row", 5, "rightbottom");
    insert(ctx, "row", 0);
    const { data } = ctx.luckysheetfile[0];
    expect(data[0]).toEqual([null, null, null, null]);
    expect(data[7]).toEqual([null, null, null, null]);
  });

  test("borders", () => {
    const ctx = sheet();
    const cellBorder = (r) => ({
      rangeType: "cell",
      value: { row_index: r, col_index: 1, b: line },
    });
    ctx.config.borderInfo = [
      {
        rangeType: "range",
        borderType: "border-outside",
        ...line,
        range: [{ row: [0, 1], column: [0, 0] }],
      },
      cellBorder(1),
      { ...cellBorder(2), value: { row_index: 2, col_index: 2, t: line } },
    ];
    insert(ctx, "row", 2);
    const borders = getBorderInfoCompute(ctx);
    expect(borders["2_0"]).toMatchObject({ l: line, r: line, b: line });
    expect(borders["2_1"].b).toEqual(line);
    expect(borders["2_2"]?.t).toBeFalsy();
    expect(borders["3_2"].t).toEqual(line);
  });

  test("data validation, unchecked", () => {
    const ctx = sheet();
    const rule = { type: "checkbox", value1: "a", value2: "b", checked: true };
    ctx.luckysheetfile[0].dataVerification = {
      "1_0": rule,
      "2_1": { type: "any" },
    };
    insert(ctx, "row", 2);
    const { checked, ...plain } = rule;
    expect(checked).toBe(true);
    expect(ctx.luckysheetfile[0].dataVerification).toEqual({
      "1_0": rule,
      "2_0": plain,
      "3_1": { type: "any" },
    });
  });

  test("a merged area grows over the new row", () => {
    const ctx = sheet();
    const { data } = ctx.luckysheetfile[0];
    const mc = { r: 1, c: 0, rs: 2, cs: 1 };
    ctx.config.merge = { "1_0": mc };
    data[1][0].mc = mc;
    data[2][0] = { mc: { r: 1, c: 0 } };
    insert(ctx, "row", 2);
    expect(ctx.config.merge["1_0"].rs).toBe(3);
    expect(data[1][0].mc.rs).toBe(3);
    expect([data[2][0].mc, data[3][0].mc]).toEqual([
      { r: 1, c: 0 },
      { r: 1, c: 0 },
    ]);
  });
});
