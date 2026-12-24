/**
 * Copies that share their texts. A workbook has a text once however many cells
 * or pictures show it, and texts never change, but structured cloning writes
 * them out at every place: a picture of 5 MB used a thousand times would take
 * 5 GB.
 */

const isPlainData = (value: object) =>
  Array.isArray(value) ||
  (Object.prototype.toString.call(value) === "[object Object]" &&
    !(value instanceof Map));

export type ObjectBudget = { left: number };

/** A structured clone; `budget` limits the objects it may make. */
export function cloneSharingTexts<T>(value: T, budget?: ObjectBudget): T {
  const seen = new Map<object, object>();
  const copy = (item: any): any => {
    if (item === null || typeof item !== "object") {
      if (typeof item === "function" || typeof item === "symbol")
        return structuredClone(item);
      return item;
    }
    const known = seen.get(item);
    if (known) return known;
    if (!isPlainData(item)) return structuredClone(item);
    if (budget && (budget.left -= 1) < 0)
      throw new RangeError("The workbook is too large to list its cells");
    const out: any = Array.isArray(item) ? new Array(item.length) : {};
    seen.set(item, out);
    for (const key of Object.keys(item)) out[key] = copy(item[key]);
    return out;
  };
  return copy(value);
}

/** Texts worth a place in the table: pictures and long cell texts. */
const LONG_TEXT = 1024;

type TextReference = { $text: number };

/**
 * For a worker boundary, which clones by value: long texts moved to a table
 * and named by their index. `unpackTexts` puts them back.
 */
export function packTexts<T>(value: T): { value: T; texts: string[] } {
  const texts: string[] = [];
  const indexes = new Map<string, TextReference>();
  const pack = (item: any): any => {
    if (typeof item === "string") {
      if (item.length < LONG_TEXT) return item;
      let reference = indexes.get(item);
      if (!reference) {
        reference = { $text: texts.length };
        indexes.set(item, reference);
        texts.push(item);
      }
      return reference;
    }
    return mapData(item, pack);
  };
  return { value: pack(value), texts };
}

export function unpackTexts<T>(value: T, texts: string[]): T {
  const unpack = (item: any): any =>
    typeof item?.$text === "number" ? texts[item.$text] : mapData(item, unpack);
  return unpack(value);
}

/** The value with `fn` applied to its parts; itself when nothing changed. */
function mapData(value: any, fn: (item: any) => any) {
  if (value === null || typeof value !== "object" || !isPlainData(value))
    return value;
  let out = value;
  for (const key of Object.keys(value)) {
    const next = fn(value[key]);
    if (next === value[key]) continue;
    if (out === value)
      out = Array.isArray(value) ? value.slice() : { ...value };
    out[key] = next;
  }
  return out;
}
