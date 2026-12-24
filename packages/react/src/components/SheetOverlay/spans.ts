import type { Context, Freezen } from "@lofcz/tinysheet-core";

/**
 * The rows (columns) of several ranges as few spans as possible: ranges that
 * overlap or touch are one. Whole columns hold a million rows, so the spans
 * are joined by their ends.
 */
export function joinSpans(spans: number[][]): [number, number][] {
  const joined: [number, number][] = [];
  spans
    .map(([from, to]): [number, number] => [from, to ?? from])
    .sort((a, b) => a[0] - b[0])
    .forEach(([from, to]) => {
      const last = joined[joined.length - 1];
      if (last && from <= last[1] + 1) last[1] = Math.max(last[1], to);
      else joined.push([from, to]);
    });
  return joined;
}

/**
 * Up to this many ranges are all drawn; of more (Go To Special on a long
 * list selects thousands) only those in the window.
 */
const DRAW_ALL = 200;

type Axis = "row" | "column";

/** Whether the rows (columns) `from`..`to` reach into the window. */
function inWindow(
  context: Context,
  freeze: Freezen | undefined,
  axis: Axis,
  from: number,
  to: number
) {
  const [edges, scroll, size, frozen] =
    axis === "row"
      ? [
          context.visibledatarow,
          context.scrollTop,
          context.cellmainHeight,
          freeze?.horizontal?.freezenhorizontaldata?.[1],
        ]
      : [
          context.visibledatacolumn,
          context.scrollLeft,
          context.cellmainWidth,
          freeze?.vertical?.freezenverticaldata?.[1],
        ];
  if (frozen != null && from < frozen) return true;
  const start = from > 0 ? edges[from - 1] : 0;
  return edges[to] > scroll && start < scroll + size;
}

/** The selected header parts to draw. */
export function drawnSpans<T>(
  context: Context,
  freeze: Freezen | undefined,
  axis: Axis,
  parts: T[],
  spanOf: (part: T) => [number, number]
) {
  if (parts.length <= DRAW_ALL) return parts;
  return parts.filter((part) =>
    inWindow(context, freeze, axis, ...spanOf(part))
  );
}

/** The selected ranges to draw, with their index; always the active one. */
export function drawnRanges<T extends { row: number[]; column: number[] }>(
  context: Context,
  freeze: Freezen | undefined,
  ranges: T[]
) {
  const all = ranges.map((range, index) => ({ range, index }));
  if (all.length <= DRAW_ALL) return all;
  return all.filter(
    ({ range: { row, column }, index }) =>
      index === all.length - 1 ||
      (inWindow(context, freeze, "row", row[0], row[1]) &&
        inWindow(context, freeze, "column", column[0], column[1]))
  );
}
