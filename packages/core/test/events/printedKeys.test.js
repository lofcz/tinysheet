import { makeContext } from "../formula/helpers";
import { select } from "../clipboard/helpers";
import {
  getInsertDeleteCellsShortcut,
  handleGlobalKeyDown,
} from "../../src/events/keyboard";
import { protectSheet } from "../../src/modules/protection";
import { handleNavigationShortcut } from "../../src/modules/goTo";

function grid() {
  const ctx = makeContext();
  Object.assign(ctx, {
    luckysheetCellUpdate: [],
    sheetFocused: true,
    contextMenu: {},
  });
  select(ctx, "B2");
  return ctx;
}
const key = (init) => new KeyboardEvent("keydown", { ctrlKey: true, ...init });

test("only the key that prints a minus deletes cells", () => {
  const ctx = grid();
  const shortcut = (init) => getInsertDeleteCellsShortcut(ctx, key(init));
  expect(shortcut({ key: "-", code: "Minus" })).toBe("delete");
  // German, Czech
  expect(shortcut({ key: "-", code: "Slash" })).toBe("delete");
  expect(shortcut({ key: "ß", code: "Minus" })).toBeNull();
  expect(shortcut({ key: "=", code: "Minus" })).toBeNull();
  expect(shortcut({ key: "+", code: "BracketRight" })).toBe("insert");
  expect(shortcut({ key: "=", code: "Equal", shiftKey: true })).toBe("insert");
  expect(shortcut({ key: "ˇ", code: "Equal", shiftKey: true })).toBeNull();
});

test("Find, Replace and Go To follow the printed letter", () => {
  const ctx = grid();
  // Dvorak: U is at the place of F
  expect(handleNavigationShortcut(ctx, key({ key: "u", code: "KeyF" }))).toBe(
    false
  );
  expect(handleNavigationShortcut(ctx, key({ key: "f", code: "KeyY" }))).toBe(
    true
  );
  expect(ctx.showSearch).toBe(true);
  expect(handleNavigationShortcut(ctx, key({ key: "п", code: "KeyG" }))).toBe(
    true
  );
  expect(ctx.showGoTo).toBe(true);
});

test("a selected picture is deleted over a locked cell", () => {
  ["Delete", "Backspace"].forEach((name) => {
    const ctx = grid();
    protectSheet(ctx, "id_1", { actions: { editObjects: 1 } });
    ctx.config.authority.editObjects = 1;
    ctx.insertedImgs = [{ id: "a" }, { id: "b" }];
    ctx.activeImg = "a";
    const e = key({ key: name, code: name, ctrlKey: false });
    handleGlobalKeyDown(ctx, document.createElement("div"), null, e, {});
    expect(ctx.insertedImgs).toEqual([{ id: "b" }]);
    expect(ctx.protectionAlert).toBeUndefined();
  });
});
