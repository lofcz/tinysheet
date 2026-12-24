import { makeHost } from "../editing/historyHarness";
import { createTable, findTable, resizeTable } from "../../src/modules/tables";
import { deleteRowCol } from "../../src/modules/rowcol";

test("a table left alone by a deleted column can be used after it", () => {
  const host = makeHost();
  const create = (row, column) =>
    host.act((d) => createTable(d, "id_1", { row, column }));
  create([0, 2], [0, 1]);
  create([0, 2], [4, 6]);
  host.act((d) =>
    deleteRowCol(d, { type: "column", start: 5, end: 5, id: "id_1" })
  );
  expect(findTable(host.ctx, "Table1").table.range).toEqual({
    row: [0, 2],
    column: [0, 1],
  });
  let error;
  host.act((d) => {
    error = resizeTable(d, "Table1", { row: [0, 4], column: [0, 1] });
  });
  expect(error).toBeNull();
  expect(findTable(host.ctx, "Table1").table.range.row).toEqual([0, 4]);
});
