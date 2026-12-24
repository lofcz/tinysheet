import { contextFactory } from "../factories/context";
import {
  onCommentBoxMove,
  onCommentBoxMoveEnd,
  onCommentBoxMoveStart,
  onCommentBoxResizeEnd,
  onCommentBoxResizeStart,
  removeEditingComment,
} from "../../src/modules/comment";
import { goToLink } from "../../src/modules/hyperlink";

const at = (x, y) => ({ pageX: x, pageY: y });

function noted(config) {
  const ctx = contextFactory({
    zoomRatio: 1,
    hooks: {},
    luckysheetCellUpdate: [],
  });
  const ps = { left: 50, top: 40, width: 100, height: 80, value: "note" };
  ctx.luckysheetfile[0].data[1][1] = { v: 1, ps };
  ctx.config = config ?? {};
  ctx.luckysheetfile[0].config = ctx.config;
  document.body.innerHTML = `<div id="note"></div>`;
  const box = document.getElementById("note");
  Object.assign(box.style, { left: "52px", top: "43px" });
  ["Left", "Top", "Width", "Height"].forEach((side) =>
    Object.defineProperty(box, `offset${side}`, {
      get: () => parseFloat(box.style[side.toLowerCase()]) || 0,
    })
  );
  const editor = document.createElement("div");
  editor.innerText = "changed";
  editor.dataset.r = "1";
  editor.dataset.c = "1";
  return { ctx, box, editor, note: () => ctx.luckysheetfile[0].data[1][1].ps };
}

const rc = { r: 1, c: 1, rc: "1_1" };
const protectedSheet = (editObjects) => ({
  authority: { sheet: 1, editObjects },
});

describe("note boxes", () => {
  test("a click on the frame changes nothing", () => {
    const { ctx, note } = noted();
    const cache = {};
    onCommentBoxMoveStart(ctx, cache, at(5, 5), rc, "note");
    onCommentBoxMoveEnd(ctx, cache);
    onCommentBoxResizeStart(ctx, cache, at(5, 5), rc, "note", "rb");
    onCommentBoxResizeEnd(ctx, cache);
    expect(note()).toMatchObject({ left: 50, top: 40, width: 100, height: 80 });
  });

  test("stay where they are on a sheet with protected objects", () => {
    const { ctx, note, editor } = noted(protectedSheet(0));
    const cache = { editingCommentBoxEle: editor };
    onCommentBoxMoveStart(ctx, cache, at(5, 5), rc, "note");
    onCommentBoxMove(ctx, cache, at(25, 35));
    onCommentBoxMoveEnd(ctx, cache);
    removeEditingComment(ctx, cache);
    expect(note()).toMatchObject({ left: 50, top: 40, value: "note" });
  });

  test("move over locked cells when objects may be edited", () => {
    const { ctx, note } = noted(protectedSheet(1));
    const cache = {};
    onCommentBoxMoveStart(ctx, cache, at(5, 5), rc, "note");
    onCommentBoxMove(ctx, cache, at(25, 35));
    onCommentBoxMoveEnd(ctx, cache);
    expect(note()).toMatchObject({ left: 72, top: 73 });
  });
});

test("a link does not show a hidden sheet", () => {
  const { ctx } = noted();
  ctx.luckysheetfile[1].name = "Secret";
  ctx.luckysheetfile[1].hide = 1;
  ctx.luckysheetfile[0].hyperlink = {
    "0_0": { linkType: "sheet", linkAddress: "Secret" },
  };
  goToLink(ctx, 0, 0, "sheet", "Secret");
  goToLink(ctx, 0, 0, "cellrange", "Secret!A1");
  expect(ctx.currentSheetId).toBe("id_1");
});
