import _ from "lodash";
import { cellAt, makeHost, type, val } from "./historyHarness";
import { startFormatPainter } from "../../src/modules/toolbar";
import { addSheet, deleteSheet } from "../../src/modules/sheet";

const ids = (host) => host.ctx.luckysheetfile.map((sheet) => sheet.id);

function threeSheets() {
  const host = makeHost();
  const { luckysheetfile } = host.ctx;
  const third = { ..._.cloneDeep(luckysheetfile[1]), id: "id_3", order: 2 };
  host.ctx = {
    ...host.ctx,
    luckysheetfile: [...luckysheetfile, { ...third, name: "Sheet3" }],
  };
  return host;
}

const show = (host, id) =>
  host.act((d) => Object.assign(d, { currentSheetId: id }), {
    noHistory: true,
  });
const remove = (host, id) =>
  host.act((d) => deleteSheet(d, id), { deleteSheetOp: { id } });
const removedByOthers = (host, id) =>
  host.act((d) => deleteSheet(d, id), { noHistory: true });

test("steps before a deleted sheet are undone on their own sheet", () => {
  ["id_2", "id_3"].forEach((id) => {
    const host = threeSheets();
    show(host, id);
    type(host, "A1", "x", id);
    remove(host, "id_1");
    host.undo().undo();
    expect(ids(host)).toEqual(["id_1", "id_2", "id_3"]);
    ids(host).forEach((sheet) =>
      expect(val(host.ctx, "A1", sheet)).toBeUndefined()
    );
    host.redo();
    expect(val(host.ctx, "A1", id)).toBe("x");
    host.redo();
    expect(ids(host)).toEqual(["id_2", "id_3"]);
    expect(val(host.ctx, "A1", id)).toBe("x");
  });
});

test("the cells of a sheet that came back are undone", () => {
  const host = threeSheets();
  type(host, "A1", "x");
  remove(host, "id_1");
  host.undo().undo();
  expect(val(host.ctx, "A1")).toBeUndefined();
  host.redo();
  expect(val(host.ctx, "A1")).toBe("x");
});

test("a sheet that came back keeps its cells when another one does", () => {
  const host = threeSheets();
  type(host, "A1", "5", "id_3");
  type(host, "B1", "=A1*2", "id_3");
  type(host, "C1", "=Sheet2!A1+1", "id_3");
  remove(host, "id_3");
  host.undo();
  const formulas = () =>
    ["A1", "B1", "C1"].map((a1) => {
      const { f, v } = cellAt(host.ctx, a1, "id_3");
      return f ?? v;
    });
  remove(host, "id_2");
  expect(formulas()).toEqual([5, "=A1*2", "=#REF!+1"]);
  host.undo();
  expect(ids(host)).toEqual(["id_1", "id_2", "id_3"]);
  expect(formulas()).toEqual([5, "=A1*2", "=Sheet2!A1+1"]);
  host.redo();
  expect(formulas()).toEqual([5, "=A1*2", "=#REF!+1"]);
  host.undo().undo();
  expect(cellAt(host.ctx, "C1", "id_3")).toBeNull();
  expect(val(host.ctx, "B1", "id_3")).toBe(10);
});

test("references to a sheet that comes back are restored", () => {
  const host = threeSheets();
  type(host, "A1", "5");
  type(host, "B1", "=Sheet1!A1*2", "id_2");
  type(host, "C1", "=B1+1", "id_2");
  const cells = () => ["B1", "C1"].map((a1) => cellAt(host.ctx, a1, "id_2"));
  const before = cells();
  remove(host, "id_1");
  const without = cells();
  expect(without[0].f).toContain("#REF!");
  host.undo();
  expect(cells()).toEqual(before);
  host.redo();
  expect(cells()).toEqual(without);
  host.undo();
  expect(cells()).toEqual(before);
});

test("a deleted sheet that was never shown comes back with its cells", () => {
  const host = threeSheets();
  type(host, "A1", "5", "id_2");
  type(host, "B1", "=Sheet2!A1*2");
  host.ctx = {
    ...host.ctx,
    luckysheetfile: host.ctx.luckysheetfile.map(({ data, ...sheet }) =>
      sheet.id === "id_2"
        ? { ...sheet, celldata: [{ r: 0, c: 0, v: data[0][0] }] }
        : { data, ...sheet }
    ),
  };
  remove(host, "id_2");
  for (let i = 0; i < 2; i += 1) {
    host.undo();
    const back = host.ctx.luckysheetfile.find(({ id }) => id === "id_2");
    expect(back.celldata).toEqual([
      { r: 0, c: 0, v: expect.objectContaining({ v: 5 }) },
    ]);
    host.redo();
  }
  host.undo().undo().undo();
  expect(val(host.ctx, "A1", "id_2")).toBeUndefined();
});

describe("sheets of other editors", () => {
  test("one they add survives the undo of an own one", () => {
    const host = threeSheets();
    const add = (id, options) =>
      host.act((d) => addSheet(d, undefined, id, false, id), options);
    add("mine", { addSheetOp: true });
    add("theirs", { noHistory: true });
    host.undo();
    expect(ids(host)).toEqual(["id_1", "id_2", "id_3", "theirs"]);
    host.redo();
    expect(ids(host).sort()).toEqual([
      "id_1",
      "id_2",
      "id_3",
      "mine",
      "theirs",
    ]);
  });

  test("one they delete: the other sheets are undone and redone", () => {
    const host = threeSheets();
    show(host, "id_3");
    type(host, "A1", "x", "id_3");
    type(host, "A2", "y", "id_3");
    host.undo();
    removedByOthers(host, "id_1");
    host.redo();
    expect(val(host.ctx, "A2", "id_3")).toBe("y");
    host.undo().undo();
    expect(val(host.ctx, "A1", "id_3")).toBeUndefined();
  });

  test("one they delete after an own one was deleted", () => {
    const host = threeSheets();
    type(host, "A1", "2", "id_2");
    type(host, "A1", "3", "id_3");
    remove(host, "id_1");
    removedByOthers(host, "id_2");
    host.undo();
    expect(ids(host)).toEqual(["id_1", "id_3"]);
    host.undo();
    expect(val(host.ctx, "A1", "id_3")).toBeUndefined();
    host.undo().redo();
    expect(val(host.ctx, "A1", "id_3")).toBe(3);
    host.redo();
    expect(ids(host)).toEqual(["id_3"]);
  });
});

test("Undo ends the Format Painter", () => {
  const host = makeHost();
  type(host, "A1", "x");
  host.act((d) => startFormatPainter(d, true));
  expect(host.ctx.luckysheetPaintModelOn).toBe(true);
  host.undo();
  expect(host.ctx.luckysheetPaintModelOn).toBe(false);
});
