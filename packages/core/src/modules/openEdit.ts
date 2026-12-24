import type { Context } from "../context";
import { updateCell } from "./cell";
import {
  clearEditMode,
  isEditingTextCell,
  returnToEditSheet,
} from "./editMode";
import { finishFormulaEdit } from "./formulaEditor";

/** Completes the formula in `editor` before it is entered (Excel). */
export function finishEntry(
  ctx: Context,
  editor: HTMLElement | null | undefined
) {
  if (!isEditingTextCell(ctx)) finishFormulaEdit(ctx, editor);
}

/**
 * Enters the cell edit in progress, like a click on another cell does.
 * Commands that move the selection or change rows and columns call it first.
 */
export function commitOpenEdit(ctx: Context) {
  if (ctx.luckysheetCellUpdate.length === 0) return;
  const editor = ctx.getRefs().cellInput.current;
  // Point mode may show another sheet than the edited cell's
  returnToEditSheet(ctx, editor);
  if (editor) {
    finishEntry(ctx, editor);
    const [r, c] = ctx.luckysheetCellUpdate;
    updateCell(ctx, r, c, editor);
  }
  clearEditMode(ctx);
  ctx.luckysheetCellUpdate = [];
}
