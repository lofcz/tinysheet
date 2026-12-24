import { produce } from "immer";
import { makeContext, cell } from "../formula/helpers";
import {
  deleteComment,
  editComment,
  removeEditingComment,
  setEditingComment,
} from "../../src/modules/comment";

/** A note is edited on Sheet1, then another sheet is shown. */
function leaveForAnotherSheet(prepare) {
  let ctx = makeContext();
  ctx.luckysheetfile[0].data[0][0] = { ps: { value: "one" } };
  ctx.luckysheetfile[1].data[0][0] = { ps: { value: "other" } };
  prepare?.(ctx);
  const cache = {};
  ctx = produce(ctx, (draft) => {
    editComment(draft, cache, 0, 0);
    setEditingComment(draft, draft.luckysheetfile[0].data, 0, 0);
  });
  const editor = document.createElement("div");
  Object.assign(editor.dataset, { r: "0", c: "0" });
  editor.textContent = "edited";
  cache.editingCommentBoxEle = editor;
  return produce(ctx, (draft) => {
    draft.currentSheetId = "id_2";
    removeEditingComment(draft, cache);
  });
}

test("deleting a note closes its box", () => {
  const ctx = makeContext();
  ctx.luckysheetfile[0].data[0][0] = { ps: { value: "one" } };
  const cache = {};
  editComment(ctx, cache, 0, 0);
  deleteComment(ctx, cache, 0, 0);
  expect(ctx.editingCommentBox).toBeUndefined();
});

const notes = (ctx) => ["id_1", "id_2"].map((id) => cell(ctx, "A1", id)?.ps);

test("a note left for another sheet is saved on its own", () => {
  expect(notes(leaveForAnotherSheet())).toEqual([
    { value: "edited" },
    { value: "other" },
  ]);
});

test("the protection of its own sheet counts", () => {
  const ctx = leaveForAnotherSheet((c) => {
    c.luckysheetfile[1].config = { authority: { sheet: 1 } };
  });
  expect(notes(ctx)[0].value).toBe("edited");
});
