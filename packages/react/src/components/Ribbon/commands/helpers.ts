import type React from "react";
import { useCallback, useContext, useMemo } from "react";
import { flushSync } from "react-dom";
import {
  cancelNormalSelected,
  clearEditMode,
  Context,
  finishFormulaEdit,
  isAllowEdit,
  returnToEditSheet,
  ribbonLocale,
  sortSelection,
  updateCell,
} from "@lofcz/tinysheet-core";
import WorkbookContext from "../../../context";
import type { SetContextOptions } from "../../../context";
import { ModalContext } from "../../../context/modal";
import { useDialog } from "../../../hooks/useDialog";
import type { ContextMenuActionHelpers } from "../../ContextMenu/actions";

/**
 * What a ribbon command needs to act: the workbook context (context,
 * setContext, settings, refs, undo / redo), dialogs and modals, and
 * `focusSheet` to give the keyboard back to the grid after a command, as
 * Excel does. The same shape as the context-menu action helpers, so a
 * command can call a registered context-menu action directly.
 */
export type RibbonCommandHelpers = ContextMenuActionHelpers & {
  focusSheet: () => void;
};

export function useRibbonCommandHelpers(): RibbonCommandHelpers {
  const workbook = useContext(WorkbookContext);
  const { showModal } = useContext(ModalContext);
  const { showDialog, hideDialog } = useDialog();
  return useMemo(
    () => ({
      ...workbook,
      showDialog: (content: React.ReactNode) => showDialog(content),
      hideDialog,
      showModal,
      focusSheet: () =>
        workbook.refs?.cellInput?.current?.focus({ preventScroll: true }),
    }),
    [workbook, showDialog, hideDialog, showModal]
  );
}

/**
 * Applies `recipe` at once: what it found out, and `h.context`, can be read
 * right after it.
 */
export function applyNow(
  h: Pick<RibbonCommandHelpers, "setContext">,
  recipe: (ctx: Context) => void,
  options?: SetContextOptions
) {
  flushSync(() => h.setContext(recipe, options));
}

/**
 * Enters the text of the cell being edited, for commands that act on the
 * sheet and not on the text. False when its validation refused the text and
 * asks the user.
 */
export function useCommitCellEdit() {
  const { context, refs, setContext } = useContext(WorkbookContext);
  return useCallback(() => {
    if (context.luckysheetCellUpdate.length < 2) return true;
    const editor = refs.cellInput.current;
    if (!editor) return true;
    const canvas = refs.canvas.current?.getContext("2d") ?? undefined;
    applyNow({ setContext }, (ctx) => {
      if (ctx.luckysheetCellUpdate.length < 2) return;
      returnToEditSheet(ctx, editor);
      const [r, c] = ctx.luckysheetCellUpdate as [number, number];
      if (isAllowEdit(ctx, [{ row: [r, r], column: [c, c] }])) {
        finishFormulaEdit(ctx, editor);
        updateCell(ctx, r, c, editor, undefined, canvas);
      } else cancelNormalSelected(ctx);
      clearEditMode(ctx);
    });
    return !context.dataVerificationAlert;
  }, [context, refs.canvas, refs.cellInput, setContext]);
}

/** Sort A to Z / Z to A, with the reason when Excel's rules refuse it. */
export function sortAndReport(
  h: RibbonCommandHelpers,
  ascending: boolean,
  report: (message: string) => void
) {
  let error: string | null = null;
  applyNow(h, (ctx) => {
    error = sortSelection(ctx, ascending);
  });
  h.focusSheet();
  if (error) report(error);
}

/** The ribbon strings (tabs, groups, File menu, commands) for the workbook. */
export function useRibbonText() {
  const { context } = useContext(WorkbookContext);
  return ribbonLocale(context);
}

const isMac =
  typeof navigator !== "undefined" &&
  /Mac|iP(hone|ad|od)/.test(navigator.platform);

/** A shortcut for display: "Ctrl+B" becomes "⌘B" on a Mac. */
export function shortcutText(shortcut: string | undefined) {
  if (!shortcut || !isMac) return shortcut;
  return shortcut
    .replace(/Ctrl\+/g, "⌘")
    .replace(/Alt\+/g, "⌥")
    .replace(/Shift\+/g, "⇧");
}
