/** Values a workbook can hold, for the sheets, charts and shapes to export. */
import { MAX_COL, MAX_ROW } from "../common/formulaText";

export type Span = [number, number];

export const isIndex = (value: unknown, count: number): value is number =>
  Number.isInteger(value) && Number(value) >= 0 && Number(value) < count;

export const isCell = (r: unknown, c: unknown) =>
  isIndex(r, MAX_ROW) && isIndex(c, MAX_COL);

/** A finite number within bounds, undefined for anything else. */
export function bounded(value: unknown, min: number, max: number) {
  if (value == null || typeof value === "boolean" || `${value}`.trim() === "")
    return undefined;
  const number = Number(value);
  return Number.isFinite(number)
    ? Math.min(Math.max(number, min), max)
    : undefined;
}

export const whole = (value: unknown, min: number, max: number) => {
  const number = bounded(value, min, max);
  return number === undefined ? undefined : Math.round(number);
};

/** First and last index of a range, cut at the end of the grid. */
export function span(value: any, count: number): Span | null {
  const first = value?.[0];
  const last = value?.[1] ?? first;
  if (!isIndex(first, count) || !Number.isInteger(last) || last < first)
    return null;
  return last < count && value[1] === last
    ? value
    : [first, Math.min(last, count - 1)];
}

export function area<T extends { row: any; column: any }>(range: T): T | null {
  const row = span(range?.row, MAX_ROW);
  const column = span(range?.column, MAX_COL);
  if (!row || !column) return null;
  return row === range.row && column === range.column
    ? range
    : { ...range, row, column };
}

/** The list with `fn` applied, without its nulls; itself when unchanged. */
export function mapList<T>(list: T[], fn: (item: T) => T | null): T[] {
  if (!Array.isArray(list)) return [];
  const out = list.map(fn).filter((item): item is T & {} => item != null);
  return out.length === list.length && out.every((item, i) => item === list[i])
    ? list
    : out;
}

export function mapRecord<T>(
  record: Record<string, T>,
  fn: (value: T, key: string) => T | null | undefined
): Record<string, T> {
  let changed = false;
  const out: Record<string, T> = {};
  Object.entries(record).forEach(([key, value]) => {
    const next = fn(value, key);
    if (next !== value) changed = true;
    if (next != null) out[key] = next;
  });
  return changed ? out : record;
}

/** `value` with the changed fields of `patch`; undefined removes one. */
export function patched<T extends object>(
  value: T,
  patch: Record<string, any>
): T {
  const changed = Object.entries(patch).filter(
    ([key, next]) => (value as any)[key] !== next
  );
  if (changed.length === 0) return value;
  const out: any = { ...value };
  changed.forEach(([key, next]) => {
    if (next === undefined) delete out[key];
    else out[key] = next;
  });
  return out;
}

export const text = (value: unknown) =>
  value == null || typeof value === "string" ? value : String(value);
