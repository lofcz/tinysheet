import { makeHost, sheetOf, type } from "../editing/historyHarness";
import { deleteRowCol, insertRowCol } from "../../src/modules/rowcol";
import { sortRange } from "../../src/modules/sort";
import { mergeCells } from "../../src/modules/merge";

const id = "id_1";

/** How many rows and cells `recipe` makes a working copy (a proxy) of. */
function drafts(host, recipe) {
  const spy = jest.spyOn(Proxy, "revocable");
  try {
    host.act(recipe);
    return spy.mock.calls.length;
  } finally {
    spy.mockRestore();
  }
}

test("a row inserted into a long sheet leaves the cells of others alone", () => {
  const rows = 9000;
  const host = makeHost({ rows, cols: 6 });
  host.act((d) => {
    const { data } = d.luckysheetfile[0];
    for (let r = 0; r < rows; r += 1) {
      for (let c = 0; c < 5; c += 1) data[r][c] = { v: r, m: `${r}` };
    }
  });
  const op = { type: "row", index: 5, count: 1, direction: "lefttop", id };
  expect(drafts(host, (d) => insertRowCol(d, op))).toBeLessThan(rows * 2);
  expect(sheetOf(host.ctx).data).toHaveLength(rows + 1);
});

test("a long list is sorted without a working copy of every cell", () => {
  const rows = 9000;
  const host = makeHost({ rows, cols: 6 });
  host.act((d) => {
    const { data } = d.luckysheetfile[0];
    for (let r = 0; r < rows; r += 1) {
      for (let c = 0; c < 5; c += 1) data[r][c] = { v: r, m: `${r}` };
    }
  });
  type(host, "F1", "=E1*2");
  const range = { row: [0, rows - 1], column: [0, 5] };
  const levels = [{ index: 0, order: "desc" }];
  const before = JSON.stringify(sheetOf(host.ctx).data);
  expect(drafts(host, (d) => sortRange(d, { range, levels }))).toBeLessThan(
    rows * 2
  );
  const { data } = sheetOf(host.ctx);
  expect(data[0].slice(0, 5).map(({ v }) => v)).toEqual(
    Array(5).fill(rows - 1)
  );
  expect(data[rows - 1][5]).toMatchObject({ f: `=E${rows}*2`, v: 0 });
  host.undo();
  expect(JSON.stringify(sheetOf(host.ctx).data) === before).toBe(true);
});

test("cells that move with their rows can be written in the same update", () => {
  const host = makeHost({ rows: 30, cols: 6 });
  type(host, "A20", "x");
  type(host, "C20", "note");
  host.act((d) => {
    mergeCells(d, id, [{ row: [19, 20], column: [0, 1] }], "merge-all");
    d.luckysheetfile[0].data[19][2].ps = { left: 10, top: 400 };
  });
  host.act((d) => {
    insertRowCol(d, {
      type: "row",
      index: 5,
      count: 1,
      direction: "lefttop",
      id,
    });
    d.luckysheetfile[0].data[20][2].v = "changed";
  });
  const { data } = sheetOf(host.ctx);
  expect(data[20][0].mc).toEqual({ r: 20, c: 0, rs: 2, cs: 2 });
  expect(data[21][1].mc).toEqual({ r: 20, c: 0 });
  expect(data[20][2].v).toBe("changed");
  expect(data[20][2].ps.top).toBeGreaterThan(400);
  host.act((d) => deleteRowCol(d, { type: "row", start: 5, end: 5, id }));
  expect(sheetOf(host.ctx).data[19][2].ps.top).toBe(400);
});
