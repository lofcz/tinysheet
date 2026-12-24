/**
 * The range copied or cut (`ctx.luckysheet_copy_save`) follows its cells as
 * rows, columns and cells move.
 */
import _ from "lodash";
import type { Context } from "../context";
import { clipboardState, getCopySource, setCopySource } from "./clipboard";
import { registerReferenceAdjuster } from "./refAdjust";
import type { RangeRect, ReferenceChange } from "./refAdjust";

/**
 * Ends the copy: a copy can still be pasted as the values and formats on the
 * system clipboard, a cut not at all.
 */
export function endCopiedRange(ctx: Context) {
  if (ctx.luckysheet_paste_iscut) {
    clipboardState.consumedCutToken = clipboardState.token;
    ctx.luckysheet_paste_iscut = false;
  }
  ctx.luckysheet_copy_save = undefined;
  ctx.luckysheet_selection_range = [];
}

function changedSheets(change: ReferenceChange) {
  return change.type === "move"
    ? [change.sheetId, change.toSheetId]
    : [change.sheetId];
}

const span = ([from, to]: number[]) => to - from;

registerReferenceAdjuster("copiedRange", (ctx, change, api) => {
  const save = ctx.luckysheet_copy_save;
  const source = getCopySource(ctx);
  // the formulas of the cells follow the change, those of the copy do not
  if (save && source) setCopySource(save, { token: source.token });
  if (
    change.type === "renameSheet" ||
    !save?.copyRange?.length ||
    !changedSheets(change).includes(save.dataSheetId)
  ) {
    return;
  }
  const located =
    change.type === "deleteSheet"
      ? []
      : save.copyRange.map(({ row, column }) => {
          const range = {
            row: [row[0], row[1] ?? row[0]],
            column: [column[0], column[1] ?? column[0]],
          } as RangeRect;
          const to = api.locateRange(range, save.dataSheetId);
          // cells inserted into or deleted from the copied ones
          const isWhole =
            to != null &&
            span(to.range.row) === span(range.row) &&
            span(to.range.column) === span(range.column);
          return isWhole ? to : null;
        });
  const [first] = located;
  if (!first || located.some((to) => to?.sheetId !== first.sheetId)) {
    if (ctx.luckysheetPaintModelOn) {
      ctx.luckysheetPaintModelOn = false;
      ctx.luckysheetPaintSingle = false;
    }
    endCopiedRange(ctx);
    return;
  }
  const ranges = located.map((to) => to!.range);
  if (_.isEqual(ctx.luckysheet_selection_range, save.copyRange)) {
    ctx.luckysheet_selection_range = _.cloneDeep(ranges);
  }
  const moved = {
    ...save,
    dataSheetId: first.sheetId,
    copyRange: ranges,
  };
  ctx.luckysheet_copy_save = moved;
  if (source) setCopySource(moved, { token: source.token });
});
