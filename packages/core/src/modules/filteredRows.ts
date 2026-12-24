import type { Context } from "../context";
import type { Sheet } from "../types";
import { getSheetIndex } from "../utils";
import { filterOwnedRows } from "./tables";

type Rows = { row: [number, number]; column: [number, number] };

/**
 * Rows of a sheet (the current one by default) that a filter hides
 * (AutoFilter, tables, advanced filter). Excel leaves them alone when it
 * formats a selection; rows hidden by hand are formatted like any other.
 */
export function rowsHiddenByFilter(
  ctx: Context,
  sheetId: string = ctx.currentSheetId
): (row: number) => boolean {
  const index = getSheetIndex(ctx, sheetId);
  if (index == null) return () => false;
  const current = sheetId === ctx.currentSheetId;
  const sheet = ctx.luckysheetfile[index];
  const rows = filterOwnedRows(sheet);
  if (current) {
    Object.values(ctx.filter ?? {}).forEach((column: any) =>
      Object.assign(rows, column?.rowhidden)
    );
  }
  const advanced: { hidden: number[] } | undefined = (
    sheet as Sheet & { advancedFilter?: { hidden: number[] } }
  ).advancedFilter;
  advanced?.hidden.forEach((row) => {
    rows[row] = 0;
  });
  if (Object.keys(rows).length === 0) return () => false;
  const hidden = (current ? ctx.config : sheet.config)?.rowhidden ?? {};
  return (row) => rows[row] != null && hidden[row] != null;
}

/** The rows of `range` that `skip` rejects, as whole ranges. */
export function skippedRanges(
  range: Rows,
  skip: (row: number) => boolean
): Rows[] {
  const out: Rows[] = [];
  let start = -1;
  for (let r = range.row[0]; r <= range.row[1] + 1; r += 1) {
    const skipped = r <= range.row[1] && skip(r);
    if (skipped && start < 0) start = r;
    if (!skipped && start >= 0) {
      out.push({ row: [start, r - 1], column: [...range.column] });
      start = -1;
    }
  }
  return out;
}
