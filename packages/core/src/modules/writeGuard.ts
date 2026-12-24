import type { Context } from "../context";
import { locale } from "../locale";
import { getSheetIndex, isAllowEdit } from "../utils";
import { checkEditGuards } from "./extensions";
import { checkProtection } from "./protection";

type Range = { row: number[]; column: number[] };

/** Whether read-only rows, columns or cells of a sheet lie in `ranges`. */
export function holdReadOnlyCells(
  ctx: Context,
  ranges: Range[],
  sheetId: string = ctx.currentSheetId
) {
  const index = getSheetIndex(ctx, sheetId);
  const config =
    sheetId === ctx.currentSheetId || index == null
      ? ctx.config
      : (ctx.luckysheetfile[index].config ?? {});
  return !isAllowEdit({ ...ctx, config, allowEdit: true }, ranges, true);
}

/**
 * Whether a command may write `ranges` of the current sheet; tells the user
 * why not (protection, read-only cells, read-only regions of features).
 */
export function mayWriteCells(ctx: Context, ranges: Range[]) {
  if (ctx.allowEdit === false || !checkProtection(ctx, "editCells", ranges)) {
    return false;
  }
  const refused = holdReadOnlyCells(ctx, ranges)
    ? locale(ctx).generalDialog.readOnlyError
    : checkEditGuards(ctx, ranges, "edit");
  if (refused) ctx.warnDialog = refused;
  return !refused;
}
