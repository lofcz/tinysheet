import { makeHost, sheetOf, type } from "../editing/historyHarness";
import { ROW_CHUNKS, ROW_CHUNK_SIZE } from "../../src/modules/rowStore";
import { deleteRowCol, insertRowCol } from "../../src/modules/rowcol";
import { deleteCells, insertCells } from "../../src/modules/shiftCells";
import { moveCellRange } from "../../src/modules/moveCells";
import { expandRowsAndColumns } from "../../src/modules/sheet";

const id = "id_1";

/** Row numbers in A, a formula in B of the first and of the last row. */
function filled(rows) {
  const host = makeHost({ rows, cols: 4 });
  host.act((d) => {
    const { data } = d.luckysheetfile[0];
    for (let r = 0; r < rows; r += 1) data[r][0] = { v: r, m: `${r}` };
  });
  type(host, "B1", "=COUNT(A:A)");
  type(host, `B${rows}`, "=ROW()");
  host.cache.undoList = [];
  return host;
}
const matrix = (host) => JSON.stringify(sheetOf(host.ctx).data);
const at = (host, r, c) => sheetOf(host.ctx).data[r]?.[c]?.v;

/** One step: undo gives the state before, redo the one after. */
function step(host, recipe) {
  const before = matrix(host);
  host.act(recipe);
  const after = matrix(host);
  host.undo();
  expect(matrix(host) === before).toBe(true);
  host.redo();
  expect(matrix(host) === after).toBe(true);
}

describe.each([8191, 8192, 8193, ROW_CHUNK_SIZE * 10 - 1, ROW_CHUNK_SIZE * 10])(
  "a sheet of %i rows",
  (rows) => {
    test("rows are added and the ones before them written in one update", () => {
      const host = filled(rows);
      const added = ROW_CHUNK_SIZE + 5;
      step(host, (d) => {
        const { data } = d.luckysheetfile[0];
        expandRowsAndColumns(data, added, 0);
        data[0][2] = { v: "first" };
        data[rows - 1][2] = { v: "last" };
        data[rows - 1][0].v = -1;
        data[rows][2] = { v: "new" };
        data[rows + added - 1][2] = { v: "end" };
      });
      expect(sheetOf(host.ctx).data).toHaveLength(rows + added);
      expect(at(host, 0, 2)).toBe("first");
      expect(at(host, rows - 1, 2)).toBe("last");
      expect(at(host, rows - 1, 0)).toBe(-1);
      expect(at(host, rows, 2)).toBe("new");
      expect(at(host, rows + added - 1, 2)).toBe("end");
    });

    test("rows before inserted and deleted ones are written after it", () => {
      const host = filled(rows);
      const middle = 5000;
      step(host, (d) => {
        const { data } = d.luckysheetfile[0];
        data.splice(middle, 1, [{ v: "x" }, null, null, null], [null]);
        data[1][2] = { v: "a" };
        data[middle - 1][0].v = "b";
        data.push([{ v: "end" }, null, null, null]);
      });
      expect(at(host, 1, 2)).toBe("a");
      expect(at(host, middle - 1, 0)).toBe("b");
      expect(at(host, middle, 0)).toBe("x");
      expect(at(host, middle + 2, 0)).toBe(middle + 1);
      expect(at(host, rows + 1, 0)).toBe("end");
      expect(sheetOf(host.ctx).data).toHaveLength(rows + 2);
    });

    test("cells are inserted, deleted and moved past the last row", () => {
      const host = filled(rows);
      const range = { row: [2, 3], column: [0, 0] };
      step(host, (d) => insertCells(d, range, "down"));
      expect(at(host, rows + 1, 0)).toBe(rows - 1);
      expect(at(host, rows - 1, 1)).toBe(rows);
      expect(at(host, 0, 1)).toBe(rows);
      step(host, (d) => deleteCells(d, range, "up"));
      expect(at(host, rows - 1, 0)).toBe(rows - 1);
      const size = sheetOf(host.ctx).data.length;
      step(host, (d) =>
        moveCellRange(
          d,
          { sheetId: id, range: { row: [0, 3], column: [0, 0] } },
          { sheetId: id, row: size - 1, column: 2 }
        )
      );
      expect(at(host, size + 2, 2)).toBe(3);
      // four of the numbers left column A
      expect(at(host, 0, 1)).toBe(rows - 4);
    });

    test("rows are inserted and deleted", () => {
      const host = filled(rows);
      step(host, (d) =>
        insertRowCol(d, {
          type: "row",
          index: rows - 1,
          count: 3,
          direction: "rightbottom",
          id,
        })
      );
      step(host, (d) =>
        insertRowCol(d, {
          type: "row",
          index: 1,
          count: 2,
          direction: "lefttop",
          id,
        })
      );
      expect(at(host, rows + 1, 1)).toBe(rows + 2);
      step(host, (d) => deleteRowCol(d, { type: "row", start: 1, end: 3, id }));
      expect(at(host, 0, 1)).toBe(rows - 1);
      expect(at(host, rows - 2, 1)).toBe(rows - 1);
    });
  }
);

test("chunks before the change are shared with the state before it", () => {
  const rows = ROW_CHUNK_SIZE * 20 + 10;
  const host = filled(rows);
  const chunks = () => sheetOf(host.ctx)[ROW_CHUNKS];
  const before = chunks();
  const shared = (n) =>
    before.slice(0, n).every((chunk, i) => chunk === chunks()[i]);
  host.act((d) => {
    const { data } = d.luckysheetfile[0];
    expandRowsAndColumns(data, 2, 0);
    data[rows][0] = { v: 1 };
  });
  expect(shared(20)).toBe(true);
  // the rows of the chunk that grew are shared as well
  expect(chunks()[20][3]).toBe(before[20][3]);
  host.undo();
  host.act((d) => {
    d.luckysheetfile[0].data.splice(ROW_CHUNK_SIZE * 5 + 1, 1);
  });
  expect(shared(5)).toBe(true);
  expect(chunks()[5][0]).toBe(before[5][0]);
  expect(chunks()[5][1]).toBe(before[5][2]);
});
