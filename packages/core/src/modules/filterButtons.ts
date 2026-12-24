/**
 * Columns of a filter whose header has no button (Excel: VisibleDropDown of
 * a filter, `hiddenButton` in a file). Their criteria work as any others. A
 * table keeps this on its columns, the sheet's AutoFilter as offsets in its
 * range.
 */
import type { FilterRange } from "../types";

/** Whether column `c` of the AutoFilter range shows its button. */
export function showsFilterButton(range: FilterRange, c: number) {
  return !range.hiddenButtons?.includes(c - range.column[0]);
}

/**
 * The range `to` with the hidden buttons of `from`. `place` gives the column
 * a column of the sheet is at now, null for one that is gone.
 */
export function moveHiddenButtons(
  from: FilterRange,
  to: FilterRange,
  place: (c: number) => number | null
): FilterRange {
  const hiddenButtons = (from.hiddenButtons ?? []).flatMap((offset) => {
    const c = place(from.column[0] + offset);
    return c == null || c < to.column[0] || c > to.column[1]
      ? []
      : [c - to.column[0]];
  });
  return hiddenButtons.length ? { ...to, hiddenButtons } : to;
}
