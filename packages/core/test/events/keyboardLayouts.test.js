import { contextFactory } from "../factories/context";
import { handleGlobalKeyDown } from "../../src/events/keyboard";

function makeCtx(extra = {}) {
  const data = Array.from({ length: 5 }, () => Array(5).fill(null));
  return contextFactory({
    luckysheetfile: [{ id: "id_1", name: "Sheet1", order: 0, data }],
    visibledatarow: data.map((_, i) => (i + 1) * 20),
    visibledatacolumn: data[0].map((_, i) => (i + 1) * 74),
    luckysheetCellUpdate: [],
    luckysheet_select_save: [
      { row: [0, 0], column: [0, 0], row_focus: 0, column_focus: 0 },
    ],
    sheetFocused: true,
    cellmainHeight: 100,
    cellmainWidth: 300,
    config: {},
    contextMenu: {},
    ...extra,
  });
}

function press(ctx, init) {
  const undo = jest.fn();
  const redo = jest.fn();
  const e = new KeyboardEvent("keydown", { cancelable: true, ...init });
  const editor = document.createElement("div");
  editor.innerText = "x";
  handleGlobalKeyDown(ctx, editor, null, e, {}, undo, redo);
  return { e, undo, redo };
}

describe("letter shortcuts follow the printed key", () => {
  test("Ctrl+Z undoes on a QWERTZ keyboard", () => {
    const { undo } = press(makeCtx(), {
      key: "z",
      code: "KeyY",
      keyCode: 90,
      ctrlKey: true,
    });
    expect(undo).toHaveBeenCalledTimes(1);
  });

  test("the key at the place of Z does not undo when it is Y", () => {
    const { undo } = press(makeCtx(), {
      key: "y",
      code: "KeyZ",
      keyCode: 89,
      ctrlKey: true,
    });
    expect(undo).not.toHaveBeenCalled();
  });

  test("Ctrl+A selects all on an AZERTY keyboard", () => {
    const ctx = makeCtx();
    press(ctx, { key: "a", code: "KeyQ", keyCode: 65, ctrlKey: true });
    expect(ctx.luckysheet_select_save[0].row).toEqual([0, 4]);
  });

  test("a keyboard without Latin letters uses the key's place", () => {
    const { undo } = press(makeCtx(), {
      key: "я",
      code: "KeyZ",
      keyCode: 90,
      ctrlKey: true,
    });
    expect(undo).toHaveBeenCalledTimes(1);
  });
});

describe("text composition (IME)", () => {
  const editing = () =>
    makeCtx({
      luckysheetCellUpdate: [0, 0],
      editState: { mode: "enter", cell: [0, 0], sheetId: "id_1" },
    });

  test.each([
    ["Enter", { isComposing: true, keyCode: 229 }],
    ["Tab", { isComposing: true, keyCode: 229 }],
    ["Escape", { isComposing: true, keyCode: 229 }],
    ["ArrowDown", { isComposing: true, keyCode: 229 }],
    // Safari ends the composition before the key that confirms it
    ["Enter", { isComposing: false, keyCode: 229 }],
  ])("%s belongs to the composition (%j)", (key, init) => {
    const ctx = editing();
    const { e } = press(ctx, { key, code: key, ...init });
    expect(ctx.luckysheetCellUpdate).toEqual([0, 0]);
    expect(e.defaultPrevented).toBe(false);
  });

  test("Enter after the composition commits", () => {
    const ctx = editing();
    press(ctx, { key: "Enter", code: "Enter", keyCode: 13 });
    expect(ctx.luckysheetCellUpdate).toEqual([]);
  });
});
