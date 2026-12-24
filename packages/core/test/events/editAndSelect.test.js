import _ from "lodash";
import { contextFactory } from "../factories/context";
import {
  getEditMode,
  getFrozenHandleLeft,
  groupValuesRefresh,
  setEditMode,
  switchSheetWhileEditing,
} from "../../src";
import {
  applyRowColShortcutOp,
  getRowColShortcutOp,
  handleGlobalKeyDown,
} from "../../src/events/keyboard";
import {
  handleCellAreaMouseDown,
  handleColFreezeHandleMouseDown,
  handleColumnHeaderMouseDown,
  handleContextMenu,
  handleOverlayMouseMove,
  handleOverlayMouseUp,
  handleRowHeaderMouseDown,
} from "../../src/events/mouse";
import { updateCell } from "../../src/modules/cell";
import {
  calcSelectionInfo,
  deleteSelectedCellText,
  rangeValueToHtml,
} from "../../src/modules/selection";

const ROW = 20;
const COL = 70;
const num = (v, extra) => ({
  v,
  m: `${v}`,
  ct: { fa: "General", t: "n" },
  ...extra,
});
const grid = (rows, cols) =>
  Array.from({ length: rows }, () => Array(cols).fill(null));

const area = document.createElement("div");
area.getBoundingClientRect = () => ({
  left: 0,
  top: 0,
  right: 700,
  bottom: 400,
  width: 700,
  height: 400,
});

function editor(text = "") {
  const el = document.createElement("div");
  Object.defineProperty(el, "innerText", {
    get() {
      return this.textContent;
    },
    set(v) {
      this.textContent = v;
    },
  });
  el.textContent = text;
  return el;
}

const range = (row, column, extra) => ({
  row,
  column,
  row_focus: row[0],
  column_focus: column[0],
  ...extra,
});

/** A sheet with a pointer and a keyboard; `cell` and `bar` are its editors. */
function sheet(data = grid(12, 8), extra = {}, file = {}) {
  const config = extra.config ?? {};
  const cell = editor();
  const bar = editor();
  const cache = { undoList: [], redoList: [] };
  const ctx = contextFactory({
    luckysheetfile: [
      { id: "id_1", name: "Sheet1", order: 0, data, config, ...file },
    ],
    visibledatarow: data.map((_row, i) => (i + 1) * ROW),
    visibledatacolumn: data[0].map((_cell, i) => (i + 1) * COL),
    luckysheetCellUpdate: [],
    sheetFocused: true,
    contextMenu: {},
    cellmainHeight: 400,
    cellmainWidth: 700,
    rowHeaderWidth: 0,
    columnHeaderHeight: 0,
    luckysheet_select_save: [range([0, 0], [0, 0])],
    getRefs: () => ({ globalCache: cache, cellInput: { current: cell } }),
    ...extra,
    config,
  });
  const event = (type, x, y, init) => {
    const e = new MouseEvent(type, {
      clientX: x,
      clientY: y,
      button: 0,
      cancelable: true,
      ...init,
    });
    Object.defineProperty(e, "pageX", { value: x });
    Object.defineProperty(e, "pageY", { value: y });
    return e;
  };
  const point = (r, c) => [c * COL + 30, r * ROW + 10];
  const self = {
    ctx,
    cell,
    bar,
    cache,
    data,
    event,
    down(r, c, init) {
      const e = event("mousedown", ...point(r, c), init);
      handleCellAreaMouseDown(ctx, cache, e, cell, area, bar);
      return self;
    },
    move(r, c, init) {
      const e = event("mousemove", ...point(r, c), init);
      handleOverlayMouseMove(ctx, cache, e, cell, area, area, area, bar);
      return self;
    },
    up(r = 0, c = 0, init) {
      const e = event("mouseup", ...point(r, c), init);
      handleOverlayMouseUp(ctx, cache, {}, e, area, area, area, cell, bar);
      return self;
    },
    click: (r, c, init) => self.down(r, c, init).up(r, c, init),
    menu(r, c, where = "cell") {
      const e = event("contextmenu", ...point(r, c), { button: 2 });
      const settings = { cellContextMenu: ["copy"] };
      handleContextMenu(ctx, settings, e, area, area, where);
      return e;
    },
    header(kind, i, init) {
      const [x, y] = point(i, i);
      const e = event("mousedown", x, y, init);
      (kind === "row" ? handleRowHeaderMouseDown : handleColumnHeaderMouseDown)(
        ctx,
        cache,
        e,
        area,
        cell,
        bar
      );
      return self;
    },
    press(key, init = {}) {
      const e = new KeyboardEvent("keydown", {
        key,
        cancelable: true,
        keyCode: { Enter: 13, Escape: 27, Delete: 46 }[key] ?? 65,
        ...init,
      });
      handleGlobalKeyDown(
        ctx,
        cell,
        bar,
        e,
        cache,
        () => {},
        () => {}
      );
      return e;
    },
    edit(text, r, c) {
      const active = _.last(ctx.luckysheet_select_save);
      ctx.luckysheetCellUpdate = [
        r ?? active.row_focus,
        c ?? active.column_focus,
      ];
      setEditMode(ctx, "enter");
      cell.textContent = text;
      return self;
    },
    select(...ranges) {
      ctx.luckysheet_select_save = ranges;
      return self;
    },
    ranges: () =>
      ctx.luckysheet_select_save.map((s) => [...s.row, ...s.column]),
    active() {
      const s = _.last(ctx.luckysheet_select_save);
      return [s.row_focus, s.column_focus];
    },
    values: (c) => data.map((row) => row[c]?.v ?? null),
  };
  return self;
}

const ctrlMinus = () =>
  new KeyboardEvent("keydown", { key: "-", code: "Minus", ctrlKey: true });

describe("a typed value that reads like the cell", () => {
  test("replaces the formula that shows it", () => {
    const data = grid(4, 3);
    data[0][0] = num(2);
    data[0][1] = num(4, { f: "=A1*2" });
    const s = sheet(data).select(range([0, 0], [1, 1]));
    s.edit("4").press("Enter");
    expect(data[0][1].f).toBeUndefined();
    expect(data[0][1].v).toBe(4);
  });

  test("replaces the number that is displayed rounded", () => {
    const data = grid(2, 2);
    data[0][0] = { v: 1234.567, m: "1234.57", ct: { fa: "0.00", t: "n" } };
    const { ctx } = sheet(data);
    updateCell(ctx, 0, 0, editor("1234.57"));
    expect(data[0][0].v).toBe(1234.57);
  });

  test("the untouched text of the editor changes nothing", () => {
    const data = grid(2, 3);
    data[0][0] = num(4, { f: "=2+2" });
    data[0][1] = { v: 1 / 3, m: "0.33", ct: { fa: "0.00", t: "n" } };
    data[0][2] = {
      v: 46000,
      m: "2025-12-09",
      ct: { fa: "yyyy-MM-dd", t: "d" },
    };
    const before = _.cloneDeep(data);
    const { ctx } = sheet(data);
    updateCell(ctx, 0, 0, editor("=2+2"));
    updateCell(ctx, 0, 1, editor("0.333333333333333"));
    updateCell(ctx, 0, 2, editor("2025-12-09"));
    expect(data).toEqual(before);
  });

  test("Ctrl+Enter fills it into the selection", () => {
    const data = grid(4, 3);
    data[0][0] = num(2);
    data[0][1] = num(4, { f: "=A1*2" });
    const s = sheet(data).select(range([0, 3], [1, 1]));
    s.edit("4").press("Enter", { ctrlKey: true });
    expect(s.values(1)).toEqual([4, 4, 4, 4]);
    expect(data[1][1].f).toBeUndefined();
  });
});

describe("Ctrl+Enter", () => {
  test("fills nothing when the entry is refused", () => {
    const data = grid(4, 3);
    data[0][1] = num(4, { f: "=2*2" });
    const s = sheet(data, {
      hooks: { beforeUpdateCell: (r) => r !== 0 },
    }).select(range([0, 3], [1, 1]));
    s.edit("x").press("Enter", { ctrlKey: true });
    expect(s.values(1)).toEqual([4, null, null, null]);
  });

  test("fills several lines of text as such", () => {
    const s = sheet(grid(3, 2)).select(range([0, 1], [0, 0]));
    s.edit("a\nb").press("Enter", { ctrlKey: true });
    expect(s.data[1][0].ct.s).toEqual(s.data[0][0].ct.s);
  });
});

describe("rows hidden by a filter", () => {
  const filtered = () => {
    const data = grid(5, 2);
    data.forEach((row, i) => {
      row[0] = num(i + 1);
    });
    const filter = {
      0: {
        rowhidden: { 2: 0, 3: 0 },
        cindex: 0,
        str: 0,
        edr: 4,
        stc: 0,
        edc: 0,
      },
    };
    return sheet(
      data,
      {
        config: { rowhidden: { 2: 0, 3: 0 } },
        filter,
        visibledatarow: [20, 40, 40, 40, 60],
      },
      { filter }
    ).select(range([1, 4], [0, 0]));
  };

  test("keep their contents on Delete", () => {
    const s = filtered();
    expect(deleteSelectedCellText(s.ctx)).toBe("success");
    expect(s.values(0)).toEqual([1, null, 3, 4, null]);
  });

  test("keep their contents on Ctrl+Enter", () => {
    const s = filtered();
    s.edit("9").press("Enter", { ctrlKey: true });
    expect(s.values(0)).toEqual([1, 9, 3, 4, 9]);
  });

  test("rows hidden by hand are cleared", () => {
    const s = filtered();
    s.ctx.filter = {};
    delete s.ctx.luckysheetfile[0].filter;
    deleteSelectedCellText(s.ctx);
    expect(s.values(0)).toEqual([1, null, null, null, null]);
  });

  test("stay hidden when the selected rows get another height", () => {
    const s = filtered().select(range([0, 4], [0, 1], { row_select: true }));
    s.ctx.luckysheet_rows_change_size = true;
    s.ctx.luckysheet_rows_change_size_start = [0, 0];
    const e = s.event("mouseup", 5, 10);
    handleOverlayMouseUp(
      s.ctx,
      s.cache,
      {},
      e,
      area,
      area,
      area,
      s.cell,
      s.bar
    );
    expect(s.ctx.config.rowhidden).toEqual({ 2: 0, 3: 0 });
    expect(Object.keys(s.ctx.config.rowlen)).toEqual(["0", "1", "4"]);
  });
});

describe("text with a line break", () => {
  test("recalculates the formulas that read the cell", () => {
    const data = grid(2, 2);
    data[0][0] = num(2);
    data[0][1] = { v: "two", m: "two", f: '=IF(A1=2,"two","other")' };
    const { ctx } = sheet(
      data,
      {},
      { calcChain: [{ r: 0, c: 1, id: "id_1" }] }
    );
    updateCell(ctx, 0, 0, editor("ab\ncd"));
    groupValuesRefresh(ctx);
    expect(data[0][1].v).toBe("other");
  });

  test("removes the values its formula spilled", () => {
    const s = sheet(grid(4, 2));
    updateCell(s.ctx, 0, 0, editor("=SEQUENCE(3)"));
    groupValuesRefresh(s.ctx);
    expect(s.values(0)).toEqual([1, 2, 3, null]);
    updateCell(s.ctx, 0, 0, editor("a\nb"));
    groupValuesRefresh(s.ctx);
    expect(s.values(0)).toEqual([null, null, null, null]);
    expect(s.data[0][0].spill).toBeUndefined();
    expect(s.data[0][0].ct.t).toBe("inlineStr");
  });
});

test("an edit refused by beforeUpdateCell changes nothing", () => {
  const data = grid(1, 2);
  data[0][0] = { ct: { fa: "General", t: "inlineStr", s: [{ v: "rich" }] } };
  data[0][1] = num(7);
  const before = _.cloneDeep(data);
  const { ctx } = sheet(data, { hooks: { beforeUpdateCell: () => false } });
  updateCell(ctx, 0, 0, editor("x"));
  updateCell(ctx, 0, 1, editor("a\nb"));
  expect(data).toEqual(before);
});

describe("whole rows and columns", () => {
  const rows = (from, to = from) =>
    range([from, to], [0, 7], { row_select: true });

  test.each([
    ["Esc", (s) => s.select(rows(2)).edit("x").press("Escape"), "row"],
    [
      "Shift+click",
      (s) => s.header("row", 2).up().click(4, 2, { shiftKey: true }),
      null,
    ],
    [
      "Shift+Home",
      (s) => s.select(rows(2)).press("Home", { shiftKey: true }),
      null,
    ],
  ])("Ctrl+- after %s deletes only what is selected", (_n, act, type) => {
    const s = sheet();
    act(s);
    const op = getRowColShortcutOp(s.ctx, ctrlMinus());
    expect(op?.deleteRowColOp.type ?? null).toBe(type);
  });

  test("Shift+click on a row header selects the rows from the active cell", () => {
    const s = sheet().click(1, 1);
    s.header("row", 4, { shiftKey: true });
    expect(s.ctx.luckysheet_select_save[0]).toMatchObject({
      ...range([1, 4], [0, 7]),
      column_focus: 1,
      row_select: true,
    });
    s.move(6, 3).up();
    expect(s.ranges()).toEqual([[1, 6, 0, 7]]);
  });

  test("Shift+click on a row header leaves a column selection", () => {
    const s = sheet().header("column", 2).up();
    s.header("row", 4, { shiftKey: true }).up();
    const [sel] = s.ctx.luckysheet_select_save;
    expect(s.ranges()).toEqual([[0, 4, 0, 7]]);
    expect([!!sel.row_select, !!sel.column_select]).toEqual([true, false]);
  });

  test("Ctrl+drag over the headers adds all of the rows and columns", () => {
    const s = sheet().header("row", 1).up();
    s.header("row", 4, { ctrlKey: true }).move(7, 0).up();
    expect(s.ranges()).toEqual([
      [1, 1, 0, 7],
      [4, 7, 0, 7],
    ]);
    s.header("column", 1).up();
    s.header("column", 3, { ctrlKey: true }).move(0, 5).up();
    expect(s.ranges()).toEqual([
      [0, 11, 1, 1],
      [0, 11, 3, 5],
    ]);
  });

  test("Ctrl+click on a selected row header deselects the row", () => {
    const s = sheet().select(rows(1, 5));
    s.header("row", 3, { ctrlKey: true }).up(3, 0);
    expect(s.ranges()).toEqual([
      [1, 2, 0, 7],
      [4, 5, 0, 7],
    ]);
    expect(s.ctx.luckysheet_select_save.every((x) => x.row_select)).toBe(true);
  });
});

describe("back to the active cell", () => {
  test("Shift+click", () => {
    const s = sheet().click(4, 3);
    s.click(2, 1, { shiftKey: true }).click(4, 3, { shiftKey: true });
    expect(s.ranges()).toEqual([[4, 4, 3, 3]]);
  });

  test("dragging", () => {
    const s = sheet().down(4, 3).move(2, 1);
    expect(s.ranges()).toEqual([[2, 4, 1, 3]]);
    expect(s.move(4, 3).ranges()).toEqual([[4, 4, 3, 3]]);
  });

  test("Shift+click on the headers", () => {
    const s = sheet().header("row", 4).up();
    s.header("row", 2, { shiftKey: true }).up();
    s.header("row", 4, { shiftKey: true }).up();
    expect(s.ranges()).toEqual([[4, 4, 0, 7]]);
  });
});

describe("several selected ranges", () => {
  const two = () =>
    sheet().select(range([0, 1], [0, 0]), range([0, 1], [2, 2]));
  const walk = (s, key, init, n) =>
    _.times(n, () => {
      s.press(key, init);
      return s.active();
    });

  test("Enter goes through all of them", () => {
    const s = two();
    expect(walk(s, "Enter", {}, 5)).toEqual([
      [1, 2],
      [0, 0],
      [1, 0],
      [0, 2],
      [1, 2],
    ]);
    expect(s.ranges().sort()).toEqual([
      [0, 1, 0, 0],
      [0, 1, 2, 2],
    ]);
    expect(walk(s, "Enter", { shiftKey: true }, 3)).toEqual([
      [0, 2],
      [1, 0],
      [0, 0],
    ]);
  });

  test("Enter after typing stays in the selected cells", () => {
    const s = sheet().select(
      range([0, 0], [0, 0]),
      range([0, 0], [2, 2]),
      range([0, 0], [4, 4])
    );
    s.edit("5").press("Enter");
    expect(s.data[0][4].v).toBe(5);
    expect(s.active()).toEqual([0, 0]);
    expect(s.ranges()).toHaveLength(3);
  });

  test("extending with the keyboard keeps the others", () => {
    const s = two();
    s.press("ArrowDown", { shiftKey: true });
    expect(s.ranges()).toEqual([
      [0, 1, 0, 0],
      [0, 2, 2, 2],
    ]);
  });

  test("Ctrl+Space selects the columns of all of them", () => {
    const s = two();
    s.press(" ", { ctrlKey: true, code: "Space" });
    expect(s.ranges()).toEqual([
      [0, 11, 0, 0],
      [0, 11, 2, 2],
    ]);
  });
});

test.each([
  ["ArrowUp", "ArrowDown", 0],
  ["ArrowDown", "ArrowUp", 6],
])("Shift+%s shrinks a selection past a merged cell", (back, out, start) => {
  const data = grid(12, 3);
  const mc = { r: 2, c: 0, rs: 3, cs: 1 };
  data[2][0] = { mc };
  data[3][0] = { mc: { r: 2, c: 0 } };
  data[4][0] = { mc: { r: 2, c: 0 } };
  const s = sheet(data, { config: { merge: { "2_0": mc } } });
  s.select(range([start, start], [0, 0]));
  s.press(out, { shiftKey: true });
  s.press(out, { shiftKey: true });
  expect(s.ranges()).toEqual([start ? [2, 6, 0, 0] : [0, 4, 0, 0]]);
  s.press(back, { shiftKey: true });
  expect(s.ranges()).toEqual([start ? [5, 6, 0, 0] : [0, 1, 0, 0]]);
  s.press(back, { shiftKey: true });
  expect(s.ranges()).toEqual([[start, start, 0, 0]]);
});

test("Esc keeps the selection around the edited cell", () => {
  const s = sheet().select(range([0, 4], [0, 0]));
  s.edit("x").press("Escape");
  expect(s.ctx.luckysheetCellUpdate).toEqual([]);
  expect(s.ranges()).toEqual([[0, 4, 0, 0]]);
});

describe("the context menu during an edit", () => {
  test("enters the edit first", () => {
    const s = sheet().click(4, 0).edit("typed");
    s.menu(1, 1);
    expect(s.data[4][0].v).toBe("typed");
    expect(s.ctx.luckysheetCellUpdate).toEqual([]);
    expect(s.ranges()).toEqual([[1, 1, 1, 1]]);
    expect(s.ctx.contextMenu.x).toBeDefined();
  });

  test("does not open while a formula waits for a reference", () => {
    const s = sheet().click(4, 0).edit("=SUM(");
    s.menu(1, 1);
    expect(s.ctx.luckysheetCellUpdate).toEqual([4, 0]);
    expect(s.ctx.contextMenu).toEqual({});
  });
});

describe("checkboxes clicked into a formula", () => {
  test("a checkbox cell", () => {
    const data = grid(4, 3);
    data[1][1] = { v: false, m: "FALSE", ct: { fa: "General", t: "b" }, cb: 1 };
    const s = sheet(data).edit("=");
    const e = s.event("mousedown", COL + COL / 2, ROW + 10);
    handleCellAreaMouseDown(s.ctx, s.cache, e, s.cell, area, s.bar);
    expect(s.cell.textContent).toBe("=B2");
    expect(data[1][1].v).toBe(false);
  });

  test("a validation checkbox", () => {
    document.body.innerHTML =
      '<div id="luckysheet-dataVerification-showHintBox"></div>' +
      '<div id="luckysheet-dataVerification-dropdown-btn"></div>';
    const data = grid(4, 3);
    data[1][1] = { v: "No", m: "No" };
    const item = { type: "checkbox", value1: "Yes", value2: "No" };
    const s = sheet(data, {}, { dataVerification: { "1_1": item } });
    s.edit("=").down(1, 1);
    expect(s.cell.textContent).toBe("=B2");
    expect(data[1][1].v).toBe("No");
    document.body.innerHTML = "";
  });
});

describe("locked cells that cannot be selected", () => {
  const form = () => {
    const data = grid(6, 5);
    [
      [0, 0],
      [0, 3],
      [3, 0],
    ].forEach(([r, c]) => {
      data[r][c] = { lo: 0 };
    });
    return sheet(data, {
      config: {
        authority: { sheet: 1, selectLockedCells: 0, selectunLockedCells: 1 },
      },
    });
  };

  test("the context menu", () => {
    const s = form();
    s.menu(1, 1);
    expect(s.ranges()).toEqual([[0, 0, 0, 0]]);
    expect(s.ctx.contextMenu).toEqual({});
    s.menu(1, 1, "rowHeader");
    s.menu(1, 1, "columnHeader");
    expect(s.ranges()).toEqual([[0, 0, 0, 0]]);
  });

  test("the arrow keys go to the next cell that can be selected", () => {
    const s = form();
    s.press("ArrowRight");
    expect(s.active()).toEqual([0, 3]);
    s.press("ArrowDown");
    expect(s.active()).toEqual([0, 3]);
    s.press("ArrowLeft");
    s.press("ArrowDown");
    expect(s.active()).toEqual([3, 0]);
  });

  test.each([
    ["a", { ctrlKey: true, code: "KeyA" }],
    [" ", { ctrlKey: true, code: "Space" }],
    [" ", { shiftKey: true, code: "Space" }],
    ["ArrowDown", { shiftKey: true }],
    ["ArrowDown", { ctrlKey: true }],
    ["End", { ctrlKey: true }],
  ])("%s %p", (key, init) => {
    const s = form();
    s.data[5][4] = { v: "secret", m: "secret" };
    s.press(key, init);
    s.ranges().forEach(([r1, r2, c1, c2]) => {
      expect([r1, c1]).toEqual([r2, c2]);
      expect(s.data[r1][c1]).toMatchObject({ lo: 0 });
    });
  });

  test("a click that enters the edit", () => {
    const s = form().edit("5");
    s.down(1, 1);
    expect(s.data[0][0].v).toBe(5);
    expect(s.ranges()).toEqual([[0, 0, 0, 0]]);
    expect(s.ctx.luckysheet_select_status).toBeFalsy();
  });
});

describe("the freeze handle on a scrolled sheet", () => {
  const frozen = () =>
    sheet(
      grid(12, 60),
      { scrollLeft: 2000 },
      {
        frozen: {
          type: "rangeColumn",
          range: { row_focus: 0, column_focus: 1 },
        },
      }
    );
  const grab = (s) => {
    const x = getFrozenHandleLeft(s.ctx) - s.ctx.scrollLeft + 1;
    const e = s.event("mousedown", x, 5);
    handleColFreezeHandleMouseDown(s.ctx, s.cache, e, area, area, area);
    return x;
  };
  const release = (s, x) => {
    const e = s.event("mouseup", x, 5);
    handleOverlayMouseUp(
      s.ctx,
      s.cache,
      {},
      e,
      area,
      area,
      area,
      s.cell,
      s.bar
    );
    return s.ctx.luckysheetfile[0].frozen?.range.column_focus;
  };

  test("a click changes nothing", () => {
    const s = frozen();
    expect(release(s, grab(s))).toBe(1);
    expect(s.ctx.scrollLeft).toBe(2000);
  });

  test("dragging it counts from the first column", () => {
    const s = frozen();
    const x = grab(s) + COL;
    const e = s.event("mousemove", x, 5);
    handleOverlayMouseMove(s.ctx, s.cache, e, s.cell, area, area, area, s.bar);
    expect(release(s, x)).toBe(2);
  });
});

describe("a selection that is only partly locked", () => {
  const partly = () => {
    const data = grid(3, 3);
    data[0][0] = { lo: 0 };
    return sheet(data, { config: { authority: { sheet: 1 } } }).select(
      range([0, 2], [0, 0])
    );
  };

  test("typing goes into its unlocked active cell", () => {
    const s = partly();
    s.press("a");
    expect(s.ctx.luckysheetCellUpdate).toEqual([0, 0]);
    expect(getEditMode(s.ctx)).toBe("enter");
    s.edit("5").press("Enter");
    expect(s.values(0)).toEqual([5, null, null]);
  });

  test("Ctrl+Enter is refused", () => {
    const s = partly().edit("5");
    s.press("Enter", { ctrlKey: true });
    expect(s.values(0)).toEqual([null, null, null]);
    expect(s.ctx.protectionAlert).toBeDefined();
  });
});

test("Esc cancels a cut: a later paste moves nothing", () => {
  const s = sheet();
  s.ctx.luckysheet_paste_iscut = true;
  s.ctx.luckysheet_selection_range = [{ row: [0, 0], column: [0, 0] }];
  s.press("Escape");
  expect(s.ctx.luckysheet_paste_iscut).toBe(false);
});

describe("whole rows on a protected sheet", () => {
  const rows = { row: [1, 2], column: [0, 7], row_select: true };
  const sheetWith = (allowed) =>
    sheet(grid(12, 8), {
      config: { authority: { sheet: 1, ...allowed } },
    }).select({ ...rows, row_focus: 1, column_focus: 0 });

  test("Ctrl+9 hides them when Format Rows is allowed", () => {
    const s = sheetWith({ formatRows: 1 });
    s.press("9", { ctrlKey: true, code: "Digit9" });
    expect(s.ctx.config.rowhidden).toEqual({ 1: 0, 2: 0 });
  });

  test("Ctrl++ inserts when Insert Rows is allowed", () => {
    const plus = new KeyboardEvent("keydown", { key: "+", ctrlKey: true });
    const s = sheetWith({ insertRows: 1 });
    applyRowColShortcutOp(s.ctx, getRowColShortcutOp(s.ctx, plus));
    expect(s.ctx.luckysheetfile[0].data).toHaveLength(14);
    const refused = sheetWith({});
    applyRowColShortcutOp(refused.ctx, getRowColShortcutOp(refused.ctx, plus));
    expect(refused.ctx.luckysheetfile[0].data).toHaveLength(12);
    expect(refused.ctx.protectionAlert).toBeDefined();
  });

  test("Ctrl+- does not delete locked cells", () => {
    const s = sheetWith({ deleteRows: 1 });
    applyRowColShortcutOp(s.ctx, getRowColShortcutOp(s.ctx, ctrlMinus()));
    expect(s.ctx.luckysheetfile[0].data).toHaveLength(12);
    expect(s.ctx.protectionAlert).toBeDefined();
  });
});

test("Shift+Backspace selects only the active cell", () => {
  const s = sheet().select(
    range([0, 1], [0, 0]),
    range([2, 4], [1, 3], { row_focus: 3, column_focus: 2 })
  );
  s.press("Backspace", { shiftKey: true, keyCode: 8 });
  expect(s.ranges()).toEqual([[3, 3, 2, 2]]);
  expect(s.ctx.luckysheetCellUpdate).toEqual([]);
});

test("Ctrl+click is a right click on a Mac", () => {
  const platform = jest
    .spyOn(window.navigator, "platform", "get")
    .mockReturnValue("MacIntel");
  try {
    const s = sheet().select(range([0, 4], [0, 4]));
    s.click(2, 2, { ctrlKey: true });
    expect(s.ranges()).toEqual([[0, 4, 0, 4]]);
    s.click(6, 6, { ctrlKey: true });
    expect(s.ranges()).toEqual([[6, 6, 6, 6]]);
    s.header("row", 8, { ctrlKey: true }).up();
    expect(s.ranges()).toEqual([[8, 8, 0, 7]]);
    s.click(1, 1, { metaKey: true });
    expect(s.ranges()).toHaveLength(2);
  } finally {
    platform.mockRestore();
  }
});

test("the numbers of a selection are its values, not their display", () => {
  const data = grid(3, 2);
  data[0][0] = { v: 1234.5, m: "1,234.50", ct: { fa: "#,##0.00", t: "n" } };
  data[1][0] = { v: 0.5, m: "50%", ct: { fa: "0%", t: "n" } };
  data[2][0] = { v: "x", m: "x", ct: { fa: "General", t: "g" } };
  const s = sheet(data).select(range([0, 2], [0, 0]));
  expect(calcSelectionInfo(s.ctx)).toMatchObject({
    numberC: 2,
    count: 3,
    sum: "1235.00",
  });
});

test("HTML of a merged cell bordered only on a covered row", () => {
  const data = grid(2, 1);
  const mc = { r: 0, c: 0, rs: 2, cs: 1 };
  data[0][0] = { v: "m", m: "m", mc };
  data[1][0] = { mc: { r: 0, c: 0 } };
  const side = { style: "1", color: "#000" };
  const config = {
    merge: { "0_0": mc },
    borderInfo: [
      { rangeType: "cell", value: { row_index: 0, col_index: 0, t: side } },
      { rangeType: "cell", value: { row_index: 1, col_index: 0, l: side } },
    ],
  };
  const { ctx } = sheet(data, { config });
  const html = rangeValueToHtml(ctx, "id_1", [range([0, 1], [0, 0])]);
  expect(html).toContain("border-left");
});

test("Enter commits a formula while a protected sheet is shown to point at", () => {
  const s = sheet(grid(4, 3), {
    config: { merge: {}, rowlen: { 0: 30 } },
    luckysheet_selection_range: [],
  });
  const other = {
    id: "id_2",
    name: "Sheet2",
    order: 1,
    data: grid(4, 3),
    config: { authority: { sheet: 1 } },
  };
  other.data[1][1] = num(7);
  s.ctx.luckysheetfile.push(other);
  s.edit("=");
  switchSheetWhileEditing(s.ctx, "id_2", s.cell);
  expect(s.ctx.config).toBe(other.config);
  s.ctx.luckysheet_select_save = [range([0, 0], [0, 0])];
  s.down(1, 1);
  expect(s.cell.textContent).toBe("=Sheet2!B2");
  s.press("Enter");
  expect(s.ctx.currentSheetId).toBe("id_1");
  expect(s.ctx.config.rowlen).toEqual({ 0: 30 });
  expect(s.data[0][0]).toMatchObject({ f: "=Sheet2!B2", v: 7 });
});

test.each([{ shiftKey: true }, { ctrlKey: true }])(
  "a click with %p selects the cell when nothing is selected",
  (init) => {
    const s = sheet();
    s.ctx.luckysheet_select_save = undefined;
    expect(s.click(2, 2, init).ranges()).toEqual([[2, 2, 2, 2]]);
  }
);
