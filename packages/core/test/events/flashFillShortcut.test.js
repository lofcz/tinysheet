import { makeContext, input, value } from "../formula/helpers";
import { handleGlobalKeyDown } from "../../src/events/keyboard";
import { registerShortcut } from "../../src/modules/extensions";

const press = (ctx) => {
  const el = document.createElement("div");
  const e = new KeyboardEvent("keydown", {
    key: "e",
    code: "KeyE",
    keyCode: 69,
    ctrlKey: true,
    cancelable: true,
  });
  handleGlobalKeyDown(ctx, el, el, e, { undoList: [], redoList: [] });
  return e;
};

const names = () => {
  const ctx = makeContext();
  ctx.sheetFocused = true;
  ["Ann Lee", "Bob Ray", "Cid Fox"].forEach((name, i) =>
    input(ctx, `A${i + 1}`, name)
  );
  input(ctx, "B1", "Ann");
  ctx.luckysheetCellUpdate = [];
  ctx.luckysheet_select_save = [
    { row: [1, 1], column: [1, 1], row_focus: 1, column_focus: 1 },
  ];
  return ctx;
};

test("Ctrl+E fills by example", () => {
  const ctx = names();
  expect(press(ctx).defaultPrevented).toBe(true);
  expect(value(ctx, "B3")).toBe("Cid");
});

test("a host can take Ctrl+E", () => {
  const handler = jest.fn();
  const off = registerShortcut("mine", { key: "e", mod: true, handler });
  const ctx = names();
  press(ctx);
  off();
  expect(handler).toHaveBeenCalledTimes(1);
  expect(value(ctx, "B3")).toBeUndefined();
});
