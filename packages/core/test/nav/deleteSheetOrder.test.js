import { cellAt, makeHost, sheetOf, type } from "../editing/historyHarness";
import { deleteSheet, moveSheet } from "../../src/modules/sheet";

const tabs = (host) =>
  [...host.ctx.luckysheetfile]
    .sort((a, b) => a.order - b.order)
    .map(({ id, order }) => [id, order]);
const remove = (host, id) =>
  host.act((d) => deleteSheet(d, id), { deleteSheetOp: { id } });

function threeSheets() {
  const host = makeHost();
  const [first] = host.ctx.luckysheetfile;
  host.ctx = {
    ...host.ctx,
    luckysheetfile: [
      ...host.ctx.luckysheetfile,
      { ...first, name: "Sheet3", id: "id_3", order: 2, status: 0 },
    ],
  };
  return host;
}

test("deleting a sheet keeps the order of the other tabs", () => {
  const host = threeSheets();
  host.act((d) => moveSheet(d, "id_1", null));
  host.act((d) => moveSheet(d, "id_3", "id_2"));
  const before = tabs(host);
  expect(before).toEqual([
    ["id_3", 0],
    ["id_2", 1],
    ["id_1", 2],
  ]);
  remove(host, "id_1");
  const after = [
    ["id_3", 0],
    ["id_2", 1],
  ];
  expect(tabs(host)).toEqual(after);
  host.undo();
  expect(tabs(host)).toEqual(before);
  host.redo();
  expect(tabs(host)).toEqual(after);
});

test("two deleted sheets that refer to each other come back", () => {
  const host = threeSheets();
  type(host, "A1", "5", "id_2");
  type(host, "A1", "=Sheet2!A1", "id_3");
  remove(host, "id_2");
  remove(host, "id_3");
  host.undo().undo();
  expect(sheetOf(host.ctx, "id_2").celldata).toEqual([
    { r: 0, c: 0, v: expect.objectContaining({ v: 5 }) },
  ]);
  expect(cellAt(host.ctx, "A1", "id_3")).toMatchObject({
    f: "=Sheet2!A1",
    v: 5,
  });
  host.redo().redo();
  expect(tabs(host)).toEqual([["id_1", 0]]);
});
