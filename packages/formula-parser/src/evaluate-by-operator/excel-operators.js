/**
 * Excel operator semantics used by the formula evaluator.
 *
 * - Arithmetic (`+ - * / ^`) coerces blanks to 0, logicals to 1/0 and
 *   numeric text to numbers ("1"+1 = 2); other text is #VALUE!.
 * - `&` joins the text forms (TRUE → "TRUE", 0.1+0.2 → "0.3").
 * - Comparisons are case-insensitive and follow Excel's type ordering.
 * - Errors win: the left operand's error is returned before the right one's.
 * - Arrays are lifted element-wise with Excel broadcasting; errors inside
 *   arrays stay per element.
 * - Numbers: overflow (Infinity/NaN) is #NUM!, division by zero, a blank or
 *   a subnormal number is #DIV/0!, and a sum or difference that is the last
 *   operation of a formula and cancels to rounding noise is 0.
 */
import {
  MIN_NORMAL,
  compare,
  fail,
  toNumber,
  toText,
  toErrorValue,
} from "../helper/value";
import { broadcast, broadcast2 } from "../helper/array";

function checkNumber(result) {
  if (isNaN(result) || !isFinite(result)) {
    fail("NUM");
  }

  return result;
}

const bits = new DataView(new ArrayBuffer(8));

function exponentOf(number) {
  bits.setFloat64(0, number);

  return (bits.getUint16(0) >>> 4) & 0x7ff;
}

// The sum that ends a formula is zero when it is less than 8 steps (units in
// the last place) of its left operand: =0.1+0.2-0.3 is 0. Inside a formula
// the difference stays: =(0.1+0.2-0.3) and =1*(0.1+0.2-0.3) are 5.55E-17.
function cancel(result, left) {
  return exponentOf(left) - exponentOf(result) >= 50 ? 0 : result;
}

function add(a, b) {
  return checkNumber(toNumber(a) + toNumber(b));
}

function subtract(a, b) {
  return checkNumber(toNumber(a) - toNumber(b));
}

function multiply(a, b) {
  return checkNumber(toNumber(a) * toNumber(b));
}

function divide(a, b) {
  const x = toNumber(a);
  const y = toNumber(b);

  if (Math.abs(y) < MIN_NORMAL) {
    fail("DIV/0");
  }

  return checkNumber(x / y);
}

function power(a, b) {
  const x = toNumber(a);
  const y = toNumber(b);

  if (x === 0 && y === 0) {
    fail("NUM");
  }
  // x^-n is 1/x^n: #DIV/0! when x^n is 0 or as good as 0.
  if (y < 0 && Math.pow(Math.abs(x), -y) < MIN_NORMAL) {
    fail("DIV/0");
  }
  // An odd root of a negative number is real: (-8)^(1/3) = -2.
  if (x < 0 && !Number.isInteger(y)) {
    const degree = Math.round(1 / y);

    if (degree % 2 !== 0 && 1 / degree === y) {
      return checkNumber(-Math.pow(-x, y));
    }
  }

  return checkNumber(Math.pow(x, y));
}

// The characters a cell can contain in Excel; a longer result is #VALUE!
const MAX_TEXT_LENGTH = 32767;

function concat(a, b) {
  const text = toText(a) + toText(b);

  if (text.length > MAX_TEXT_LENGTH) {
    fail("VALUE");
  }

  return text;
}

const SCALAR_OPERATORS = {
  "+": add,
  "-": subtract,
  "*": multiply,
  "/": divide,
  "^": power,
  "&": concat,
  "=": (a, b) => compare(a, b) === 0,
  "<>": (a, b) => compare(a, b) !== 0,
  "<": (a, b) => compare(a, b) < 0,
  ">": (a, b) => compare(a, b) > 0,
  "<=": (a, b) => compare(a, b) <= 0,
  ">=": (a, b) => compare(a, b) >= 0,
};

function checkErrors(a, b) {
  if (a instanceof Error) {
    throw a;
  }
  if (b instanceof Error) {
    throw b;
  }
}

function safe(fn) {
  return (...args) => {
    try {
      return fn(...args);
    } catch (ex) {
      return toErrorValue(ex);
    }
  };
}

function lift(fn) {
  return (a, b) => {
    try {
      checkErrors(a, b);

      return fn(a, b);
    } catch (ex) {
      return toErrorValue(ex);
    }
  };
}

const LIFTED_OPERATORS = Object.create(null);

Object.keys(SCALAR_OPERATORS).forEach((op) => {
  LIFTED_OPERATORS[op] = lift(SCALAR_OPERATORS[op]);
});

const FINAL_OPERATORS = {
  "+": (a, b) => cancel(add(a, b), toNumber(a)),
  "-": (a, b) => cancel(subtract(a, b), toNumber(a)),
};

/**
 * Evaluate a binary operator with Excel semantics.
 *
 * @param {String} op One of + - * / ^ & = <> < > <= >=.
 * @param {*} a Left operand (scalar or 2D array).
 * @param {*} b Right operand (scalar or 2D array).
 * @returns {*}
 */
export function binaryOperation(op, a, b) {
  const fn = SCALAR_OPERATORS[op];

  if (!fn) {
    fail("NAME");
  }
  if (Array.isArray(a) || Array.isArray(b)) {
    return broadcast2(a, b, LIFTED_OPERATORS[op]);
  }
  checkErrors(a, b);

  return fn(a, b);
}

/**
 * Evaluate `+` or `-` as the last operation of a formula, where a result
 * within the rounding noise of the left operand is 0.
 *
 * @param {String} op "+" or "-".
 * @param {*} a Left operand (scalar or 2D array).
 * @param {*} b Right operand (scalar or 2D array).
 * @returns {*}
 */
export function finalSum(op, a, b) {
  const fn = FINAL_OPERATORS[op];

  if (Array.isArray(a) || Array.isArray(b)) {
    return broadcast2(a, b, lift(fn));
  }
  checkErrors(a, b);

  return fn(a, b);
}

const negateScalar = (value) => {
  const number = toNumber(value);

  return number === 0 ? 0 : -number;
};

const percentScalar = (value) => toNumber(value) / 100;

const negateLifted = safe(negateScalar);
const percentLifted = safe(percentScalar);

/**
 * Unary minus (`-A1`, `-{1,2}`).
 *
 * @param {*} value
 * @returns {*}
 */
export function negate(value) {
  if (Array.isArray(value)) {
    return broadcast([value], negateLifted);
  }

  return negateScalar(value);
}

/**
 * Postfix percent (`50%`, `A1%`).
 *
 * @param {*} value
 * @returns {*}
 */
export function percent(value) {
  if (Array.isArray(value)) {
    return broadcast([value], percentLifted);
  }

  return percentScalar(value);
}

export const BINARY_OPERATORS = Object.keys(SCALAR_OPERATORS);
