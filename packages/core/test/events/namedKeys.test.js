import { input, makeContext, value } from "../formula/helpers";
import { select } from "../clipboard/helpers";
import { handleGlobalKeyDown } from "../../src/events/keyboard";

function press(key, keyCode) {
  const ctx = makeContext();
  Object.assign(ctx, { sheetFocused: true, contextMenu: {} });
  input(ctx, "B2", "keep");
  ctx.luckysheetCellUpdate = [];
  ctx.getRefs = () => ({ globalCache: {} });
  select(ctx, "B2");
  const cache = {};
  const editor = document.createElement("div");
  editor.innerText = "";
  const e = new KeyboardEvent("keydown", { key, keyCode });
  handleGlobalKeyDown(ctx, editor, null, e, cache);
  expect(value(ctx, "B2")).toBe("keep");
  return { editing: ctx.luckysheetCellUpdate.length > 0, cache };
}

test.each([
  ["AltGraph", 225],
  ["AudioVolumeMute", 173],
  ["AudioVolumeUp", 175],
  ["ScrollLock", 145],
  ["ContextMenu", 93],
  ["F13", 124],
])("%s starts no entry over the cell", (key, keyCode) => {
  expect(press(key, keyCode)).toEqual({ editing: false, cache: {} });
});

test.each([
  ["a", 65],
  ["ž", 0],
  ["Dead", 0],
  ["Process", 229],
  ["Unidentified", 0],
])("%s starts an entry", (key, keyCode) => {
  expect(press(key, keyCode).editing).toBe(true);
});
