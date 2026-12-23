/**
 * Point lists of chart parts. A cache names its points by index and gives
 * their number (`c:ptCount`), so a few bytes can stand for any amount of
 * blank points: what a chart may add in blanks is bounded.
 */

/** Rows of a sheet: no one-dimensional reference has more points. */
const MAX_POINTS = 1048576;
/** Blanks one list may add (what a chart reads past a sheet's data). */
const MAX_LIST_BLANKS = 100000;

/** Blank points the lists of one chart may still add. */
export type BlankBudget = { left: number };

export function blankBudget(): BlankBudget {
  return { left: MAX_POINTS };
}

/** A zero-based point index, or null when no chart can have such a point. */
export function pointIndex(text: string | undefined): number | null {
  const n = parseInt(text ?? "", 10);
  return n >= 0 && n < MAX_POINTS ? n : null;
}

/**
 * The points as a list without holes, `count` long when the blanks allow;
 * blanks before a point come first, those after the last one are padding.
 */
export function pointList(
  points: { index: number; value: string }[],
  count: number,
  budget: BlankBudget
): string[] {
  const allowed = points.length + Math.min(MAX_LIST_BLANKS, budget.left);
  let length = 0;
  points.forEach(({ index }) => {
    if (index < allowed) length = Math.max(length, index + 1);
  });
  if (count > length) length = Math.min(count, allowed);
  const out: string[] = new Array(length).fill("");
  points.forEach(({ index, value }) => {
    if (index < length) out[index] = value;
  });
  budget.left = Math.max(0, budget.left - Math.max(0, length - points.length));
  return out;
}
