/**
 * Excel value semantics shared by the evaluator, the operators and the
 * higher-order functions: error values, coercion (number / text / logical)
 * and comparison.
 *
 * Error values are `Error` instances whose message is the short error id
 * from ../error.js ("N/A", "DIV/0", "VALUE", ...), the convention of the
 * function registry (see ../functions/index.js). One instance is shared per
 * error. `toFormulajsError` maps them to the formulajs singletons for the
 * formulajs functions that recognise errors by identity (ISERROR, ISNA, ...).
 */
import formulajs from "../formulajs";
import errorParser from "../error";
import { dateToSerial, parseDateTimeText } from "../functions/math-stats";

export { dateToSerial };

const ERROR_CODES = [
  "#NULL!",
  "#DIV/0!",
  "#VALUE!",
  "#REF!",
  "#NAME?",
  "#NUM!",
  "#N/A",
  "#ERROR!",
  "#SPILL!",
  "#CALC!",
];

// "#DIV/0!" -> Error("DIV/0")
const ERROR_VALUES = new Map(
  ERROR_CODES.map((code) => [code, new Error(code.replace(/^#|[!?]$/g, ""))])
);

// "#DIV/0!" -> formulajs' own error singleton
const FORMULAJS_ERRORS = new Map();

(function registerFormulajsErrors() {
  const fjErrors =
    (formulajs && formulajs.utils && formulajs.utils.errors) || {};

  Object.keys(fjErrors).forEach((key) => {
    const value = fjErrors[key];
    const code = value instanceof Error ? errorParser(value.message) : null;

    if (code && !FORMULAJS_ERRORS.has(code)) {
      FORMULAJS_ERRORS.set(code, value);
    }
  });
})();

/**
 * Canonical error code ("#DIV/0!", "#N/A", ...) of an error-ish thing
 * (Error instance, short id such as "DIV/0", or code string).
 * Unknown errors map to "#ERROR!".
 *
 * @param {*} err
 * @returns {String}
 */
export function errorCode(err) {
  const message = err instanceof Error ? err.message : err;

  return errorParser(message) || "#ERROR!";
}

/**
 * Error value (Error instance) for an error code, short id or exception.
 * JS runtime failures (stack overflow) map to #NUM!, anything unknown to #ERROR!.
 *
 * @param {*} err
 * @returns {Error}
 */
export function toErrorValue(err) {
  if (err instanceof RangeError) {
    return ERROR_VALUES.get("#NUM!");
  }
  const code = errorCode(err);

  return ERROR_VALUES.get(code) || ERROR_VALUES.get("#ERROR!");
}

/**
 * The formulajs singleton for an error value (formulajs compares errors by
 * identity); other values are returned unchanged.
 *
 * @param {*} value
 * @returns {*}
 */
export function toFormulajsError(value) {
  if (!(value instanceof Error)) {
    return value;
  }

  return FORMULAJS_ERRORS.get(errorCode(value)) || value;
}

/**
 * @param {*} value
 * @returns {Boolean}
 */
export function isErrorValue(value) {
  return value instanceof Error;
}

const ERROR_STRINGS = new Set(ERROR_CODES);

/**
 * Whether a string cell value is an Excel error literal (e.g. "#N/A").
 *
 * @param {*} value
 * @returns {Boolean}
 */
export function isErrorString(value) {
  return (
    typeof value === "string" &&
    value.charCodeAt(0) === 35 &&
    ERROR_STRINGS.has(value)
  );
}

/**
 * Throw an error value for the given code.
 *
 * @param {String} code Short id ("VALUE") or code ("#VALUE!").
 */
export function fail(code) {
  throw toErrorValue(code);
}

/**
 * Whether the value is blank (empty cell).
 *
 * @param {*} value
 * @returns {Boolean}
 */
export function isBlank(value) {
  return value === null || value === void 0;
}

// The smallest number with full precision; below it Excel sees a 0.
export const MIN_NORMAL = 2 ** -1022;

const NUMBER_RE =
  /^([+-])?(\$)?([+-])?(\d{1,3}(?:,\d{3})+(?:\.\d*)?|\d+(?:\.\d*)?|\.\d+)([eE][+-]?\d+)?\s*(%)?$/;

/**
 * Parse text the way Excel coerces it to a number in arithmetic:
 * "12", " 1,234.5 ", "1e3", "50%", "$10", "(5)", "2024-01-31", "1/31/2024",
 * "31-Jan-2024", "12:30", "1:30 PM", "2024-01-31 06:00".
 *
 * @param {String} text
 * @returns {Number|null} Returns null when the text is not numeric.
 */
export function parseNumericText(text) {
  let str = text.trim();

  if (str === "") {
    return null;
  }
  let negate = false;

  if (str.length > 2 && str[0] === "(" && str[str.length - 1] === ")") {
    negate = true;
    str = str.slice(1, -1).trim();
  }
  const match = NUMBER_RE.exec(str);

  if (match) {
    const [, before, currency, after, digits, exponent, percentSign] = match;
    const sign = before || after;

    // One sign, before or after the currency: -$5, $-5.
    if ((before && after) || (after && !currency) || (negate && sign)) {
      return null;
    }
    const size =
      Number(digits.replace(/,/g, "") + (exponent || "")) /
      (percentSign ? 100 : 1);

    if (!isFinite(size)) {
      return null;
    }

    return negate || sign === "-" ? -size : size;
  }
  if (negate) {
    return null;
  }
  if (/\d[ap]m?$/i.test(str)) {
    // Excel wants AM/PM apart from the digits: "6:00PM" is text.
    return null;
  }
  const serial = parseDateTimeText(str);

  return serial === void 0 ? null : serial;
}

/**
 * Coerce a scalar to a number like Excel's arithmetic operators do.
 * Blank → 0, TRUE → 1, numeric text → number, Date → serial.
 * Throws the error value for errors and #VALUE! for anything else.
 *
 * @param {*} value
 * @returns {Number}
 */
export function toNumber(value) {
  switch (typeof value) {
    case "number":
      return value;
    case "boolean":
      return value ? 1 : 0;
    case "string": {
      const number = parseNumericText(value);

      if (number === null) {
        fail("VALUE");
      }

      return number;
    }
    case "undefined":
      return 0;
    default:
      break;
  }
  if (value === null) {
    return 0;
  }
  if (value instanceof Error) {
    throw value;
  }
  if (value instanceof Date) {
    return dateToSerial(value);
  }
  if (Array.isArray(value)) {
    const first = Array.isArray(value[0]) ? value[0][0] : value[0];

    return toNumber(first);
  }

  return fail("VALUE");
}

const MAX_PLAIN_LENGTH = 20;

/**
 * The text Excel makes of a number in a formula (=A1&""): 15 significant
 * digits in plain decimal form, or in scientific form when the plain one,
 * without its sign, is longer than 20 characters. This is not the General
 * format of a cell, which also depends on the column width.
 *
 * @param {Number} number
 * @returns {String}
 */
export function formatGeneral(number) {
  if (!isFinite(number)) {
    fail("NUM");
  }
  const size = Math.abs(number);

  if (size < MIN_NORMAL) {
    return "0";
  }
  const sign = number < 0 ? "-" : "";
  let [mantissa, power] = size.toExponential(14).split("e");
  const exponent = Number(power);
  let digits = mantissa.replace(".", "").replace(/0+$/, "");
  const plainLength =
    exponent < 0 ? 1 - exponent + digits.length : exponent + 1;

  if (plainLength > MAX_PLAIN_LENGTH) {
    if (Math.abs(exponent) >= 99) {
      // The exponent takes the place of a digit.
      [mantissa] = size.toExponential(13).split("e");
      digits = mantissa.replace(".", "").replace(/0+$/, "");
    }
    power = String(Math.abs(exponent)).padStart(2, "0");

    return `${sign}${digits[0]}${digits.length > 1 ? "." : ""}${digits.slice(
      1
    )}E${exponent < 0 ? "-" : "+"}${power}`;
  }
  if (exponent < 0) {
    return `${sign}0.${"0".repeat(-exponent - 1)}${digits}`;
  }
  const whole = exponent + 1;

  return digits.length > whole
    ? `${sign}${digits.slice(0, whole)}.${digits.slice(whole)}`
    : sign + digits.padEnd(whole, "0");
}

function significantDigits(text) {
  const mantissa = text.split(/e/i)[0].replace(/[-+.]/g, "");

  return mantissa.replace(/^0+/, "").replace(/0+$/, "").length;
}

/**
 * Excel's numeric model for results: -0 is 0, Infinity/NaN are #NUM!, and
 * binary floating-point noise beyond 15 significant digits is removed
 * (0.1+0.2 → 0.3) while genuinely 16/17-digit values (1/3) are kept.
 *
 * @param {Number} number
 * @returns {Number|Error} The number, or the #NUM! error value.
 */
export function normalizeNumber(number) {
  if (number === 0) {
    return 0;
  }
  if (!isFinite(number)) {
    return toErrorValue("NUM");
  }
  if (significantDigits(String(number)) <= 15) {
    return number;
  }
  const rounded = Number(number.toPrecision(15));

  return significantDigits(String(rounded)) <= 12 ? rounded : number;
}

/**
 * Coerce a scalar to text like Excel's `&` operator does.
 *
 * @param {*} value
 * @returns {String}
 */
export function toText(value) {
  switch (typeof value) {
    case "string":
      return value;
    case "number":
      return formatGeneral(value);
    case "boolean":
      return value ? "TRUE" : "FALSE";
    case "undefined":
      return "";
    default:
      break;
  }
  if (value === null) {
    return "";
  }
  if (value instanceof Error) {
    throw value;
  }
  if (value instanceof Date) {
    return formatGeneral(dateToSerial(value));
  }
  if (Array.isArray(value)) {
    const first = Array.isArray(value[0]) ? value[0][0] : value[0];

    return toText(first);
  }
  if (typeof value === "function") {
    fail("VALUE");
  }

  return String(value);
}

/**
 * Coerce a scalar to a logical value like IF() does.
 * Blank → FALSE, numbers → non-zero, "TRUE"/"FALSE" text (any case).
 *
 * @param {*} value
 * @returns {Boolean}
 */
export function toBoolean(value) {
  switch (typeof value) {
    case "boolean":
      return value;
    case "number":
      return value !== 0;
    case "string": {
      const upper = value.toUpperCase();

      if (upper === "TRUE") {
        return true;
      }
      if (upper === "FALSE") {
        return false;
      }

      return fail("VALUE");
    }
    case "undefined":
      return false;
    default:
      break;
  }
  if (value === null) {
    return false;
  }
  if (value instanceof Error) {
    throw value;
  }
  if (value instanceof Date) {
    return true;
  }

  return fail("VALUE");
}

const collator =
  typeof Intl !== "undefined" && Intl.Collator
    ? new Intl.Collator("en-US", { sensitivity: "accent" })
    : null;

function compareText(a, b) {
  if (a === b) {
    return 0;
  }
  const la = a.toLowerCase();
  const lb = b.toLowerCase();

  if (la === lb) {
    return 0;
  }
  if (collator) {
    const result = collator.compare(la, lb);

    if (result !== 0) {
      return result < 0 ? -1 : 1;
    }
  }

  return la < lb ? -1 : 1;
}

function roundSignificant(number) {
  return number === 0 || !isFinite(number)
    ? number
    : Number(number.toPrecision(15));
}

function compareNumbers(a, b) {
  if (Math.abs(a) < MIN_NORMAL) {
    a = 0;
  }
  if (Math.abs(b) < MIN_NORMAL) {
    b = 0;
  }
  if (a === b) {
    return 0;
  }
  // Values further apart than the 15th significant digit cannot round to the
  // same number; skip the (slow) toPrecision round trip for them.
  if (Math.abs(a - b) > 1e-13 * Math.max(Math.abs(a), Math.abs(b))) {
    return a < b ? -1 : 1;
  }
  const ra = roundSignificant(a);
  const rb = roundSignificant(b);

  if (ra === rb) {
    return 0;
  }

  return ra < rb ? -1 : 1;
}

// Excel orders numbers < text < logicals.
function typeRank(value) {
  switch (typeof value) {
    case "number":
      return 0;
    case "string":
      return 1;
    case "boolean":
      return 2;
    default:
      return 3;
  }
}

function blankLike(other) {
  switch (typeof other) {
    case "string":
      return "";
    case "boolean":
      return false;
    default:
      return 0;
  }
}

function normalizeComparable(value) {
  if (value instanceof Date) {
    return dateToSerial(value);
  }
  if (Array.isArray(value)) {
    return normalizeComparable(
      Array.isArray(value[0]) ? value[0][0] : value[0]
    );
  }
  if (typeof value === "function") {
    fail("VALUE");
  }

  return value;
}

/**
 * Compare two scalars with Excel semantics (case-insensitive text,
 * numbers < text < logicals, blanks match 0 / "" / FALSE, 15 significant
 * digits for numbers). Errors are thrown (left operand first).
 *
 * @param {*} a
 * @param {*} b
 * @returns {Number} -1, 0 or 1.
 */
export function compare(a, b) {
  if (a instanceof Error) {
    throw a;
  }
  if (b instanceof Error) {
    throw b;
  }
  a = normalizeComparable(a);
  b = normalizeComparable(b);

  const aBlank = isBlank(a);
  const bBlank = isBlank(b);

  if (aBlank && bBlank) {
    return 0;
  }
  if (aBlank) {
    a = blankLike(b);
  } else if (bBlank) {
    b = blankLike(a);
  }
  const rankA = typeRank(a);
  const rankB = typeRank(b);

  if (rankA !== rankB) {
    return rankA < rankB ? -1 : 1;
  }
  if (rankA === 0) {
    return compareNumbers(a, b);
  }
  if (rankA === 1) {
    return compareText(a, b);
  }
  if (a === b) {
    return 0;
  }

  return a < b ? -1 : 1;
}

/**
 * Excel `=` equality (never throws for mismatching types).
 *
 * @param {*} a
 * @param {*} b
 * @returns {Boolean}
 */
export function equals(a, b) {
  return compare(a, b) === 0;
}
