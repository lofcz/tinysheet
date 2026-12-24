/**
 * Where rows or columns go when others are inserted or deleted, at one place
 * or, in one change, at many (the rows of Data › Subtotal). Lines are 0-based
 * rows or columns.
 */

export type LineInsertion = {
  /** the first new line */
  index: number;
  count: number;
  /**
   * New lines at several places: for every one the line it goes before, as
   * the lines were numbered before the change, ascending. `index` is the
   * first of them and `count` how many there are.
   */
  places?: readonly number[];
};

export type LineDeletion = {
  start: number;
  end: number;
  /**
   * Several spans of deleted lines, ascending and apart. `start` and `end`
   * are the first and the last line of them all.
   */
  spans?: readonly (readonly [number, number])[];
};

export type LineChange =
  | ({ type: "insert" } & LineInsertion)
  | ({ type: "delete" } & LineDeletion);

type Span = [number, number];

/** How many of the ascending `size` values that `at` gives are <= `x`. */
function countUpTo(size: number, at: (i: number) => number, x: number) {
  let lo = 0;
  let hi = size;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (at(mid) <= x) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

function insertedUpTo({ index, count, places }: LineInsertion, line: number) {
  if (places) return countUpTo(places.length, (i) => places[i], line);
  return line >= index ? count : 0;
}

const deletedBefore = new WeakMap<object, number[]>();

/** For every span, the number of lines deleted before it. */
function deletionTotals(spans: readonly (readonly [number, number])[]) {
  let totals = deletedBefore.get(spans);
  if (!totals) {
    let sum = 0;
    totals = spans.map(([a, b]) => {
      const before = sum;
      sum += b - a + 1;
      return before;
    });
    deletedBefore.set(spans, totals);
  }
  return totals;
}

const spansOf = ({ start, end, spans }: LineDeletion) =>
  spans ?? [[start, end] as const];

/** How many lines up to `line`, itself included, are deleted. */
function deletedUpTo(change: LineDeletion, line: number) {
  const { start, end, spans } = change;
  if (!spans) return Math.max(0, Math.min(line, end) - start + 1);
  const n = countUpTo(spans.length, (i) => spans[i][0], line);
  if (n === 0) return 0;
  const [a, b] = spans[n - 1];
  return deletionTotals(spans)[n - 1] + Math.min(line, b) - a + 1;
}

/** Where `line` is after the change; null when it is deleted. */
export function lineAfter(change: LineChange, line: number): number | null {
  if (change.type === "insert") return line + insertedUpTo(change, line);
  const gone = deletedUpTo(change, line);
  return gone > deletedUpTo(change, line - 1) ? null : line - gone;
}

/**
 * Where the span from line `a` to line `b` is after the change: lines
 * inserted inside belong to it; null when all of it is deleted.
 */
export function spanAfter(change: LineChange, [a, b]: Span): Span | null {
  if (change.type === "insert") {
    return [a + insertedUpTo(change, a), b + insertedUpTo(change, b)];
  }
  const from = a - deletedUpTo(change, a - 1);
  const to = b - deletedUpTo(change, b);
  return to < from ? null : [from, to];
}

/** The line that now is `line`, as it was before; null for a new one. */
export function lineBefore(change: LineChange, line: number): number | null {
  if (change.type === "insert") {
    const { index, count, places } = change;
    if (places) {
      const n = countUpTo(places.length, (i) => places[i] + i, line);
      return n > 0 && places[n - 1] + n - 1 === line ? null : line - n;
    }
    if (line < index) return line;
    return line < index + count ? null : line - count;
  }
  const spans = spansOf(change);
  const totals = deletionTotals(spans);
  const n = countUpTo(spans.length, (i) => spans[i][0] - totals[i], line);
  if (n === 0) return line;
  const [a, b] = spans[n - 1];
  return line + totals[n - 1] + b - a + 1;
}

/** The new lines: where they are after the change and what they go before. */
export function newLines({ index, count, places }: LineInsertion) {
  const out: { at: number; place: number }[] = [];
  for (let i = 0; i < count; i += 1) {
    const place = places ? places[i] : index;
    out.push({ at: place + i, place });
  }
  return out;
}

/** The nearest line from `line` on, in steps of 1 or -1, that stays. */
export function nextLineLeft(
  change: LineDeletion,
  line: number,
  step: 1 | -1
): number {
  const spans = spansOf(change);
  const n = countUpTo(spans.length, (i) => spans[i][0], line);
  if (n === 0) return line;
  const [a, b] = spans[n - 1];
  if (line > b) return line;
  // (spans are apart: the line next to one stays)
  return step > 0 ? b + 1 : a - 1;
}

/**
 * The change as one after another of a single place or span, from the last:
 * so none moves the lines of those that follow.
 */
export function oneByOne<T extends LineChange>(change: T): T[] {
  if (change.type === "insert") {
    const { places } = change;
    if (!places) return [change];
    return places
      .map((index) => ({ ...change, index, count: 1, places: undefined }))
      .reverse();
  }
  const { spans } = change;
  if (!spans) return [change];
  return spans
    .map(([start, end]) => ({ ...change, start, end, spans: undefined }))
    .reverse();
}

/** An insertion of one line before each of the ascending `places`. */
export function insertionAt(places: readonly number[]): LineInsertion {
  const [index] = places;
  const together = places[places.length - 1] === index;
  return {
    index,
    count: places.length,
    ...(together ? undefined : { places }),
  };
}

/** The deletion of the ascending `lines`. */
export function deletionOf(lines: readonly number[]): LineDeletion {
  const spans: Span[] = [];
  lines.forEach((line) => {
    const last = spans[spans.length - 1];
    if (last && last[1] === line - 1) last[1] = line;
    else spans.push([line, line]);
  });
  const start = spans[0][0];
  const end = spans[spans.length - 1][1];
  return spans.length > 1 ? { start, end, spans } : { start, end };
}
