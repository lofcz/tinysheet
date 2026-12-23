import { makeContext } from "../formula/helpers";
import { deleteRowCol, insertRowCol } from "../../src/modules/rowcol";

const insert = (ctx, type, index, direction = "lefttop", count = 1) =>
  insertRowCol(ctx, { type, index, count, direction, id: "id_1" });
const remove = (ctx, type, start, end = start) =>
  deleteRowCol(ctx, { type, start, end, id: "id_1" });

/** Sheet1 with `merge` = [r, c, rs, cs] areas, as the merge command makes. */
function withMerges(...areas) {
  const ctx = makeContext();
  const sheet = ctx.luckysheetfile[0];
  sheet.config = { merge: {} };
  areas.forEach(([r, c, rs, cs]) => {
    sheet.config.merge[`${r}_${c}`] = { r, c, rs, cs };
    for (let i = r; i < r + rs; i += 1) {
      for (let j = c; j < c + cs; j += 1) sheet.data[i][j] = { mc: { r, c } };
    }
    sheet.data[r][c] = { v: "x", mc: { r, c, rs, cs } };
  });
  return { ctx, sheet };
}

describe("row and column settings follow their rows and columns", () => {
  test("custom sizes and read-only marks, inserting", () => {
    const ctx = makeContext();
    const sheet = ctx.luckysheetfile[0];
    sheet.config = {
      customHeight: { 1: 1, 5: 1 },
      customWidth: { 1: 1, 5: 1 },
      rowReadOnly: { 1: 1, 6: 1 },
      colReadOnly: { 1: 1, 6: 1 },
    };
    insert(ctx, "row", 2, "lefttop", 2);
    insert(ctx, "column", 2, "lefttop", 2);
    expect(sheet.config).toMatchObject({
      customHeight: { 1: 1, 7: 1 },
      customWidth: { 1: 1, 7: 1 },
      rowReadOnly: { 1: 1, 8: 1 },
      colReadOnly: { 1: 1, 8: 1 },
    });
    expect(Object.keys(sheet.config.customHeight)).toEqual(["1", "7"]);
    expect(Object.keys(sheet.config.rowReadOnly)).toEqual(["1", "8"]);
  });

  test("custom sizes, deleting", () => {
    const ctx = makeContext();
    const sheet = ctx.luckysheetfile[0];
    sheet.config = {
      customHeight: { 1: 1, 2: 1, 5: 1 },
      customWidth: { 1: 1, 2: 1, 5: 1 },
    };
    remove(ctx, "row", 2, 3);
    remove(ctx, "column", 2, 3);
    expect(sheet.config.customHeight).toEqual({ 1: 1, 3: 1 });
    expect(sheet.config.customWidth).toEqual({ 1: 1, 3: 1 });
  });
});

test("rows are inserted where code generation is forbidden (CSP)", () => {
  const { ctx, sheet } = withMerges([1, 0, 3, 1]);
  const original = global.Function;
  global.Function = function blocked() {
    throw new EvalError("unsafe-eval");
  };
  try {
    insert(ctx, "row", 2, "lefttop", 2);
  } finally {
    global.Function = original;
  }
  expect(sheet.data).toHaveLength(14);
  expect(sheet.config.merge).toEqual({ "1_0": { r: 1, c: 0, rs: 5, cs: 1 } });
  [2, 3, 4, 5].forEach((r) =>
    expect(sheet.data[r][0]).toEqual({ mc: { r: 1, c: 0 } })
  );
  expect(sheet.data[2][0]).not.toBe(sheet.data[3][0]);
});

describe("merged areas", () => {
  test("a row inserted below a one-row merge stays outside of it", () => {
    const { ctx, sheet } = withMerges([0, 0, 1, 3], [1, 0, 1, 3]);
    insert(ctx, "row", 0, "rightbottom");
    expect(sheet.config.merge).toEqual({
      "0_0": { r: 0, c: 0, rs: 1, cs: 3 },
      "2_0": { r: 2, c: 0, rs: 1, cs: 3 },
    });
    sheet.data[1].forEach((cell) => expect(cell?.mc).toBeUndefined());
  });

  test("a column inserted right of a one-column merge stays outside", () => {
    const { ctx, sheet } = withMerges([0, 0, 3, 1], [0, 1, 3, 1]);
    insert(ctx, "column", 0, "rightbottom");
    expect(sheet.config.merge).toEqual({
      "0_0": { r: 0, c: 0, rs: 3, cs: 1 },
      "0_2": { r: 0, c: 2, rs: 3, cs: 1 },
    });
    sheet.data.forEach((row) => expect(row[1]?.mc).toBeUndefined());
  });

  test("a merge cut down to one cell is no longer a merge", () => {
    const { ctx, sheet } = withMerges([0, 0, 2, 1], [4, 1, 1, 3]);
    remove(ctx, "row", 1);
    expect(sheet.config.merge).toEqual({ "3_1": { r: 3, c: 1, rs: 1, cs: 3 } });
    expect(sheet.data[0][0]).toEqual({ v: "x" });
    remove(ctx, "column", 2, 3);
    expect(sheet.config.merge).toEqual({});
    expect(sheet.data[3][1]).toEqual({ v: "x" });
  });
});
