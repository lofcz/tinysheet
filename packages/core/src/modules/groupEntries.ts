import type { Context } from "../context";

type Range = { row: number[]; column: number[] };

const ENTRIES = new WeakMap<Context, Set<string>>();

/**
 * Remembers which cells of the active sheet an update entered, for the other
 * sheets of a group: what is entered may equal what the cell held already, so
 * the cells alone do not tell.
 */
export function noteEntries(
  ctx: Context,
  { row, column }: Range,
  skipRow?: (r: number) => boolean
) {
  if ((ctx.groupedSheetIds?.length ?? 0) < 2) return;
  const cells = ENTRIES.get(ctx) ?? new Set<string>();
  ENTRIES.set(ctx, cells);
  for (let r = row[0]; r <= (row[1] ?? row[0]); r += 1) {
    if (skipRow?.(r)) continue;
    for (let c = column[0]; c <= (column[1] ?? column[0]); c += 1) {
      cells.add(`${r}_${c}`);
    }
  }
}

/** The cells noted since the last call, by `r_c`. */
export function takeEntries(ctx: Context): Set<string> {
  const cells = ENTRIES.get(ctx);
  ENTRIES.delete(ctx);
  return cells ?? new Set();
}
