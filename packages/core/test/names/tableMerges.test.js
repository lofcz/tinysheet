import { cellAt, makeHost, sheetOf, type } from "../editing/historyHarness";
import { mergeCells } from "../../src/modules/merge";
import {
  checkTableResize,
  createTable,
  resizeTable,
} from "../../src/modules/tables";

const id = "id_1";
const merge = (row, column) => (d) =>
  mergeCells(d, id, [{ row, column }], "merge-all");

/** The table B2:C4. */
function sheet() {
  const host = makeHost();
  type(host, "B2", "a");
  type(host, "C2", "b");
  type(host, "B3", "1");
  host.act((d) => {
    createTable(d, id, { row: [1, 3], column: [1, 2] });
  });
  return host;
}

const table = (host) => sheetOf(host.ctx).tables[0];

test("a table is not resized over merged cells", () => {
  const host = sheet();
  host.act(merge([0, 1], [3, 3]));
  const range = { row: [1, 3], column: [1, 3] };
  let error;
  host.act((d) => {
    error = resizeTable(d, "Table1", range);
  });
  expect(error).toBe("merged");
  expect(checkTableResize(host.ctx, "Table1", range)).toBe("merged");
  expect(table(host).range).toEqual({ row: [1, 3], column: [1, 2] });
  expect(cellAt(host.ctx, "D2").v).toBeUndefined();
});

test.each([
  ["beside", [0, 1], [3, 3], "D3"],
  ["below", [4, 4], [2, 3], "B5"],
])("a table does not grow over merged cells %s it", (_where, r, c, entry) => {
  const host = sheet();
  host.act(merge(r, c));
  const before = table(host).range;
  type(host, entry, "7");
  expect(cellAt(host.ctx, entry).v).toBe(7);
  expect(table(host).range).toEqual(before);
});
