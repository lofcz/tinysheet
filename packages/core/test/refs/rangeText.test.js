import { input, makeContext } from "../formula/helpers";
import { getRangeByTxt } from "../../src/modules/cell";
import {
  execfunction,
  getAllFunctionGroup,
  getcellrange,
  iscelldata,
  rangeDrag,
  rangeSetValue,
} from "../../src/modules/formula";
import { expandRowsAndColumns } from "../../src/modules/sheet";

describe("references as texts", () => {
  test("what is one", () => {
    ["A1", "$B$2:A1", "a:c", "$1:$3", "'My Sheet'!A1", "'a!b, c'!A:A"].forEach(
      (t) => expect([t, iscelldata(t)]).toEqual([t, true])
    );
    ["", "A", "A0", "ABCD1", "A1:B", "Rate", "A1,B2", "1:3s", "A:B!A1"].forEach(
      (t) => expect([t, iscelldata(t)]).toEqual([t, false])
    );
  });
  test("the cells they stand for", () => {
    const ctx = makeContext({ rows: 12, cols: 8 });
    const range = (t) => getcellrange(ctx, t);
    expect(range("B3:A1")).toEqual({
      row: [0, 2],
      column: [0, 1],
      sheetId: "id_1",
    });
    expect(range("'my sheet'!2:4")).toEqual({
      row: [1, 3],
      column: [0, 7],
      sheetId: "id_2",
    });
    expect(range("Nowhere!A1")).toBeNull();
    expect(range("A:A").row).toEqual([0, 11]);
    expandRowsAndColumns(ctx.luckysheetfile[0].data, 5, 0);
    expect(range("A:A").row).toEqual([0, 16]);
  });
  test("several of them, also of a sheet with a comma in its name", () => {
    const ctx = makeContext();
    ctx.luckysheetfile[1].name = "a, b";
    expect(getRangeByTxt(ctx, "A1,'a, b'!B2:C3")).toEqual([
      { row: [0, 0], column: [0, 0], sheetId: "id_1" },
      { row: [1, 2], column: [1, 2], sheetId: "id_2" },
    ]);
    expect(getRangeByTxt(ctx, "A1,x")).toEqual([]);
  });
});

test("every missing parenthesis is added", () => {
  const ctx = makeContext();
  input(ctx, "A1", "4");
  expect(execfunction(ctx, "=SQRT(ABS(A1", 0, 1, "id_1")[1]).toBe(2);
});

test("every formula of the dynamic array list is given", () => {
  const ctx = makeContext();
  ctx.luckysheetfile[0].dynamicArray_compute = [
    { r: 0, c: 0, id: "id_1" },
    { r: 3, c: 1, id: "id_1" },
  ];
  expect(getAllFunctionGroup(ctx).map((x) => x.r)).toEqual([0, 3]);
});

describe("a range pointed at with the mouse", () => {
  const setup = () => {
    const ctx = makeContext();
    ctx.visibledatarow = Array.from({ length: 12 }, (_v, i) => (i + 1) * 20);
    ctx.visibledatacolumn = Array.from({ length: 8 }, (_v, i) => (i + 1) * 50);
    ctx.rowHeaderWidth = 0;
    ctx.columnHeaderHeight = 0;
    window.getSelection().removeAllRanges();
    const editor = document.createElement("div");
    editor.innerHTML = "<span>=SUM(</span>";
    document.body.append(editor);
    return { ctx, editor };
  };
  test("ends at the cell it was started from, however fast the mouse is", () => {
    const { ctx, editor } = setup();
    ctx.formulaCache.func_selectedrange = {
      row: [5, 5],
      column: [1, 1],
      top: 100,
      height: 19,
      left: 50,
      width: 49,
    };
    const to = (r, c) => {
      const e = { pageX: c * 50 + 9, pageY: r * 20 + 9, preventDefault() {} };
      rangeDrag(ctx, e, editor, 0, 0, document.createElement("div"));
      return ctx.formulaCache.func_selectedrange;
    };
    expect(to(2, 0).row).toEqual([2, 5]);
    expect(to(8, 3)).toMatchObject({ row: [5, 8], column: [1, 3] });
  });
  test("that starts at a merged cell can be larger than it", () => {
    const text = (row, column) => {
      const { ctx, editor } = setup();
      ctx.config.merge = { "0_0": { r: 0, c: 0, rs: 1, cs: 2 } };
      rangeSetValue(ctx, editor, { row, column });
      return editor.textContent.replace("=SUM(", "");
    };
    expect(text([0, 0], [0, 1])).toBe("A1");
    expect(text([0, 4], [0, 2])).toBe("A1:C5");
  });
});
