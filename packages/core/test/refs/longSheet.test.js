import {
  expectUndoRedo,
  makeHost,
  sheetOf,
  type,
} from "../editing/historyHarness";
import { moveCellRange } from "../../src/modules/moveCells";
import { removeDuplicates } from "../../src/modules/removeDuplicates";
import { deleteRowCol, insertRowCol } from "../../src/modules/rowcol";
import { sortRange } from "../../src/modules/sort";
import { mergeCells } from "../../src/modules/merge";

const id = "id_1";
const rowOp = (direction) => ({
  type: "row",
  index: 5,
  count: 1,
  direction,
  id,
});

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

describe.each([
  ["short", 40],
  ["long", 9000],
])("rows of a %s sheet written at once", (_name, rows) => {
  const make = () => {
    const host = makeHost({ rows, cols: 6 });
    host.act((d) => {
      const { data } = d.luckysheetfile[0];
      for (let r = 0; r < rows; r += 1) {
        for (let c = 0; c < 3; c += 1) {
          data[r][c] = {
            v: (r * 7) % 40,
            m: `${(r * 7) % 40}`,
            ct: { fa: "General", t: "n" },
          };
        }
      }
    });
    type(host, "D20", "=A20*2");
    return host;
  };
  const column = (index) => ({
    type: "column",
    index,
    count: 1,
    direction: "lefttop",
    id,
  });

  test.each([
    ["a column inserted", (d) => insertRowCol(d, column(1))],
    [
      "a column deleted",
      (d) => deleteRowCol(d, { type: "column", start: 1, end: 1, id }),
    ],
    [
      "sorting",
      (d) =>
        sortRange(d, {
          range: { row: [0, rows - 1], column: [0, 3] },
          levels: [{ index: 0, order: "desc" }],
        }),
    ],
    [
      "duplicates removed",
      (d) =>
        removeDuplicates(d, {
          range: { row: [0, rows - 1], column: [0, 3] },
          columns: [0],
        }),
    ],
    [
      "a column moved",
      (d) =>
        moveCellRange(
          d,
          { sheetId: id, range: { row: [0, rows - 1], column: [0, 0] } },
          { sheetId: id, row: 0, column: 4 }
        ),
    ],
  ])("%s, then written to in the same update", (_what, change) => {
    const host = make();
    expectUndoRedo(host, () =>
      host.act((d) => {
        change(d);
        const { data } = d.luckysheetfile[0];
        const c = data[19].findIndex((cell) => cell);
        if (c < 0) data[19][0] = { v: "new", m: "new" };
        else {
          data[19][c].v = "changed";
          data[19][c].ct.fa = "@";
        }
      })
    );
    const cell = sheetOf(host.ctx).data[19].find((one) => one);
    expect(["new", "changed"]).toContain(cell.v);
  });

  test("the patches name the cells that changed only", () => {
    const host = make();
    host.act((d) => {
      d.luckysheetfile[0].data[1] = d.luckysheetfile[0].data[1].map(
        (cell, c) =>
          c === 1 ? { v: 7, m: "7" } : cell && { ...cell, ct: { ...cell.ct } }
      );
    });
    const [{ patches, inversePatches }] = host.cache.undoList.slice(-1);
    [patches, inversePatches].forEach((list) => {
      const paths = list
        .map(({ path }) => path)
        .filter((path) => path[2] === "data");
      expect(paths).toEqual([["luckysheetfile", 0, "data", 1, 1]]);
    });
  });
});

test.each([
  ["rows inserted", (d) => insertRowCol(d, rowOp("lefttop"))],
  [
    "rows deleted",
    (d) => deleteRowCol(d, { type: "row", start: 5, end: 5, id }),
  ],
  ["a row changed", (d) => (d.luckysheetfile[0].data[30][1] = { v: 1 })],
])(
  "%s and cells written leave the state before a matrix was given for alone",
  (_what, change) => {
    const host = makeHost({ rows: 9000, cols: 4 });
    const { data } = sheetOf(host.ctx);
    data[8000][0] = { v: "kept", m: "kept" };
    expect(Object.isFrozen(data[8000])).toBe(false);
    const before = JSON.stringify(data);
    const state = host.ctx;
    host.act((d) => {
      change(d);
      const cells = d.luckysheetfile[0].data;
      [4, 1500, 8000, 8001].forEach((r) => {
        cells[r][2] = { v: "new", m: "new" };
      });
    });
    expect(JSON.stringify(sheetOf(state).data) === before).toBe(true);
    host.undo();
    expect(JSON.stringify(sheetOf(host.ctx).data) === before).toBe(true);
    host.redo();
    expect(sheetOf(host.ctx).data[8001][2].v).toBe("new");
  }
);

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
