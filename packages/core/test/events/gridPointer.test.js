import { contextFactory, selectionFactory } from "../factories/context";
import {
  handleCellAreaDoubleClick,
  handleCellAreaMouseDown,
  handleContextMenu,
  handleOverlayMouseMove,
  handleOverlayMouseUp,
  getDragAutoScroll,
} from "../../src/events/mouse";
import { onCellsMoveStart } from "../../src/modules/moveCells";

const rows = 12;
const cols = 6;
const area = document.createElement("div");
area.getBoundingClientRect = () => ({
  left: 0,
  top: 0,
  right: 600,
  bottom: 400,
  width: 600,
  height: 400,
});

function context(extra = {}) {
  return contextFactory({
    scrollLeft: 0,
    scrollTop: 0,
    zoomRatio: 1,
    formulaCache: {},
    luckysheetCellUpdate: [],
    visibledatarow: Array.from({ length: rows }, (_, i) => (i + 1) * 20),
    visibledatacolumn: Array.from({ length: cols }, (_, i) => (i + 1) * 70),
    luckysheetfile: [
      {
        id: "id_1",
        name: "Sheet1",
        order: 0,
        data: Array.from({ length: rows }, () => Array(cols).fill(null)),
        ...extra.file,
      },
    ],
    getRefs: () => ({ globalCache: {} }),
    ...extra.ctx,
  });
}

const at = (type, x, y) => {
  const e = new MouseEvent(type, { clientX: x, clientY: y, cancelable: true });
  Object.defineProperty(e, "pageX", { value: x + window.scrollX });
  Object.defineProperty(e, "pageY", { value: y + window.scrollY });
  return e;
};

/** Runs `fn` on a page scrolled by 100 px right and 300 px down. */
function onScrolledPage(fn) {
  const saved = [window.scrollX, window.scrollY];
  Object.assign(window, { scrollX: 100, scrollY: 300 });
  try {
    fn();
  } finally {
    [window.scrollX, window.scrollY] = saved;
  }
}

const select = (r, c) => selectionFactory([r, r], [c, c], r, c)[0];
const pickList = { type: "dropdown", value1: "a,b", prohibitInput: true };

describe("double click", () => {
  const press = (ctx, x, y) =>
    handleCellAreaDoubleClick(ctx, {}, {}, at("dblclick", x, y), area);

  test("edits the cell that was added to a selection", () => {
    const ctx = context();
    ctx.luckysheet_select_save = [select(0, 0), select(3, 2)];
    press(ctx, 150, 70);
    expect(ctx.luckysheetCellUpdate).toEqual([3, 2]);
  });

  test("opens the list of the cell on a scrolled page", () => {
    onScrolledPage(() => {
      const ctx = context({ file: { dataVerification: { "1_1": pickList } } });
      ctx.luckysheet_select_save = [select(1, 1)];
      press(ctx, 80, 30);
      expect(ctx.dataVerificationDropDownList).toBe(true);
      expect(ctx.luckysheetCellUpdate).toEqual([]);
    });
  });

  test("opens the list of a merged cell", () => {
    const mc = { r: 1, c: 1, rs: 2, cs: 2 };
    const ctx = context({ file: { dataVerification: { "1_1": pickList } } });
    ctx.config = { merge: { "1_1": mc } };
    const { data } = ctx.luckysheetfile[0];
    data[1][1] = { mc };
    [data[1][2], data[2][1], data[2][2]] = [1, 2, 3].map(() => ({
      mc: { r: 1, c: 1 },
    }));
    ctx.luckysheet_select_save = [selectionFactory([1, 2], [1, 2], 1, 1)[0]];
    press(ctx, 150, 50);
    expect(ctx.dataVerificationDropDownList).toBe(true);
  });
});

test("the context menu opens at the pointer on a scrolled page", () => {
  onScrolledPage(() => {
    const ctx = context();
    const settings = { cellContextMenu: ["copy"] };
    handleContextMenu(
      ctx,
      settings,
      at("contextmenu", 80, 30),
      area,
      area,
      "cell"
    );
    expect(ctx.contextMenu).toMatchObject({ x: 80, y: 30 });
    expect(ctx.luckysheet_select_save[0]).toMatchObject({ row: [1, 1] });
  });
});

describe("dragging a selection", () => {
  const drag = (ctx, x, y) =>
    handleOverlayMouseMove(
      ctx,
      {},
      at("mousemove", x, y),
      area,
      area,
      area,
      area
    );
  const start = (extra) => ({
    ...select(1, 0),
    left: 0,
    width: 69,
    top: 20,
    height: 19,
    ...extra,
  });

  test("comes back from the last column", () => {
    const ctx = context({ ctx: { luckysheet_select_status: true } });
    ctx.luckysheet_select_save = [start()];
    drag(ctx, 400, 30);
    expect(ctx.luckysheet_select_save[0].column).toEqual([0, 5]);
    drag(ctx, 80, 30);
    expect(ctx.luckysheet_select_save[0].column).toEqual([0, 1]);
  });

  test("of rows keeps whole rows", () => {
    const ctx = context({ ctx: { luckysheet_select_status: true } });
    ctx.luckysheet_select_save = [start({ column: [0, 5], row_select: true })];
    drag(ctx, 80, 70);
    expect(ctx.luckysheet_select_save[0]).toMatchObject({
      row: [1, 3],
      column: [0, 5],
    });
  });
});

// Microsoft, "Select cell contents in Excel": Ctrl+click or Ctrl+drag over
// selected cells deselects them.
describe("Ctrl on a selected cell", () => {
  const ctrl = (type, x, y) => {
    const e = at(type, x, y);
    Object.defineProperty(e, "ctrlKey", { value: true });
    Object.defineProperty(e, "button", { value: 0 });
    return e;
  };
  const click = (ctx, x, y) => {
    const cache = { undoList: [], redoList: [] };
    const input = document.createElement("div");
    handleCellAreaMouseDown(
      ctx,
      cache,
      ctrl("mousedown", x, y),
      input,
      area,
      input
    );
    const up = ctrl("mouseup", x, y);
    handleOverlayMouseUp(ctx, cache, {}, up, area, area, area, input, input);
    return ctx.luckysheet_select_save.map((s) => [...s.row, ...s.column]);
  };

  test("takes the cell out of the selection", () => {
    const ctx = context();
    ctx.luckysheet_select_save = [selectionFactory([0, 2], [0, 2], 0, 0)[0]];
    expect(click(ctx, 80, 30)).toEqual([
      [0, 0, 0, 2],
      [2, 2, 0, 2],
      [1, 1, 0, 0],
      [1, 1, 2, 2],
    ]);
  });

  test("adds a cell outside of it and keeps the only cell", () => {
    const ctx = context();
    ctx.luckysheet_select_save = [select(0, 0)];
    expect(click(ctx, 10, 10)).toEqual([[0, 0, 0, 0]]);
    expect(click(ctx, 80, 30)).toEqual([
      [0, 0, 0, 0],
      [1, 1, 1, 1],
    ]);
  });
});

test("a drop that merged cells refuse ends the drag", () => {
  const ctx = context();
  ctx.config = { merge: { "3_2": { r: 3, c: 2, rs: 1, cs: 2 } } };
  const { data } = ctx.luckysheetfile[0];
  data[0][0] = { v: 1, m: "1" };
  data[3][2] = { mc: { r: 3, c: 2, rs: 1, cs: 2 } };
  data[3][3] = { mc: { r: 3, c: 2 } };
  ctx.luckysheet_select_save = [select(0, 0)];
  const cache = {};
  onCellsMoveStart(ctx, cache, at("mousedown", 5, 5), area, area, area);
  const move = at("mousemove", 150, 70);
  handleOverlayMouseMove(ctx, cache, move, area, area, area, area);
  const up = at("mouseup", 150, 70);
  expect(() =>
    handleOverlayMouseUp(ctx, cache, {}, up, area, area, area, null, null)
  ).toThrow();
  expect(data[0][0]).toEqual({ v: 1, m: "1" });
  // the sheet does not scroll on its own when the pointer leaves it
  const outside = { clientX: 700, clientY: 500 };
  expect(getDragAutoScroll(ctx, cache, outside, area, 16)).toEqual({
    dx: 0,
    dy: 0,
  });
});
