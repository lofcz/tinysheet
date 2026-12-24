/**
 * Ranges read once and used by many formulas.
 *
 * A host that recalculates a sheet reads the same range for formula after
 * formula (=A1/SUM(A:A) down a column). With `shareRange` it promises that
 * an array it returns from `callRangeValue` will not change, and may return
 * that array again for as long as the cells keep their values. What a call
 * derives from such an array is then kept with it: the conversions of the
 * arguments and the results of built-in functions. Nothing has to be
 * invalidated: changed cells are a new array.
 */
import { isErrorString, toErrorValue } from "./value";

/** array → {id, derived values by key} */
const shared = new WeakMap();
let lastId = 0;

/** Results kept for one array at most: SUMIF(A:A,...) of very many criteria. */
const MAX_RESULTS = 20000;

/**
 * Declare a 2D array of cell values unchanging.
 *
 * @param {Array} array
 * @returns {Array} The same array.
 */
export function shareRange(array) {
  if (!shared.has(array)) {
    lastId += 1;
    shared.set(array, { id: lastId, derived: new Map(), results: new Map() });
  }

  return array;
}

/**
 * `compute(array)`, computed once per key for a shared array. An array it
 * returns is shared too.
 */
export function deriveShared(array, key, compute) {
  const entry = shared.get(array);

  if (!entry) {
    return compute(array);
  }
  let value = entry.derived.get(key);

  if (value === void 0) {
    value = compute(array);
    entry.derived.set(key, value);
    if (Array.isArray(value)) {
      shareRange(value);
    }
  }

  return value;
}

// Their results differ from call to call.
const VOLATILE = new Set(["NOW", "TODAY", "RAND", "RANDBETWEEN", "RANDARRAY"]);

function argumentKey(value) {
  switch (typeof value) {
    case "number":
      return Object.is(value, -0) ? "n-0" : `n${value}`;
    case "string":
      return `s${value.length}:${value}`;
    case "boolean":
      return value ? "T" : "F";
    case "undefined":
      return "U";
    default:
      break;
  }
  if (value === null) {
    return "N";
  }
  const entry = shared.get(value);

  return entry ? `#${entry.id}` : null;
}

/**
 * The result of a built-in function, kept with the first shared array among
 * its arguments when every other argument is a scalar or shared as well.
 *
 * @param {String} name
 * @param {Array} params
 * @param {Function} call Computes the result (or throws the error value).
 */
export function callShared(name, params, call) {
  const owner = params.find((param) => shared.has(param));

  if (owner === void 0 || VOLATILE.has(name.toUpperCase())) {
    return call();
  }
  let key = name.toUpperCase();

  for (let i = 0; i < params.length; i++) {
    const part = argumentKey(params[i]);

    if (part === null) {
      return call();
    }
    key += `,${part}`;
  }
  const { results } = shared.get(owner);
  let entry = results.get(key);

  if (!entry) {
    try {
      const value = call();

      // An array result is the caller's to change.
      if (typeof value === "object" && value !== null) {
        return value;
      }
      entry = { value };
    } catch (error) {
      entry = { error };
    }
    if (results.size >= MAX_RESULTS) {
      results.clear();
    }
    results.set(key, entry);
  }
  if ("error" in entry) {
    throw entry.error;
  }

  return entry.value;
}

const MASK = 0x7ff;
const bits = new DataView(new ArrayBuffer(8));

function binaryExponent(number) {
  bits.setFloat64(0, number);

  return (bits.getUint32(0) >>> 20) & MASK;
}

/**
 * The basic aggregates of a range, cell by cell in reading order: what
 * SUM, COUNT, COUNTA, AVERAGE, MIN and MAX need to know of the cells so far.
 * A host that keeps folds answers =SUM(A$1:A999) from the one of
 * =SUM(A$1:A998) (the parser's "foldRange" event). The results are those of
 * the functions themselves, bit for bit.
 */
export class RangeFold {
  constructor(from) {
    this.total = from ? from.total : 0;
    /** the sum before the last number */
    this.previous = from ? from.previous : 0;
    this.numbers = from ? from.numbers : 0;
    this.values = from ? from.values : 0;
    this.min = from ? from.min : 0;
    this.max = from ? from.max : 0;
    /** the first error */
    this.error = from ? from.error : null;
  }

  /** Adds a cell; false when it is of a kind only the functions know. */
  add(value) {
    if (typeof value === "number") {
      this.values += 1;
      if (Number.isFinite(value)) {
        if (this.numbers === 0) {
          this.min = value;
          this.max = value;
        } else {
          if (value < this.min) this.min = value;
          if (value > this.max) this.max = value;
        }
        this.numbers += 1;
        this.previous = this.total;
        this.total += value;
      }

      return true;
    }
    if (value === null || value === void 0) {
      return true;
    }
    if (value instanceof Date) {
      return false;
    }
    this.values += 1;
    if (this.error === null) {
      if (value instanceof Error) {
        this.error = value;
      } else if (isErrorString(value)) {
        this.error = toErrorValue(value);
      }
    }

    return true;
  }
}

// SUM and AVERAGE are 0 when the last number cancels all but the final bits.
function foldSum({ previous, total }) {
  return binaryExponent(previous) - binaryExponent(total) >= 50 ? 0 : total;
}

function withoutError(calculate) {
  return (fold) => {
    if (fold.error) {
      throw fold.error;
    }

    return calculate(fold);
  };
}

/** Functions of one range that a fold answers. */
export const FOLD_RESULTS = new Map([
  ["SUM", withoutError(foldSum)],
  [
    "AVERAGE",
    withoutError((fold) => {
      if (fold.numbers === 0) {
        throw toErrorValue("DIV/0");
      }

      return foldSum(fold) / fold.numbers;
    }),
  ],
  ["MIN", withoutError((fold) => fold.min)],
  ["MAX", withoutError((fold) => fold.max)],
  ["COUNT", (fold) => fold.numbers],
  ["COUNTA", (fold) => fold.values],
]);
