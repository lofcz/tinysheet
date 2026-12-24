/**
 * LAMBDA values and the higher-order functions that consume them
 * (MAP, REDUCE, SCAN, BYROW, BYCOL, MAKEARRAY).
 *
 * See ./index.js for the general calling convention.
 *
 * ## LAMBDA value representation
 *
 * `LAMBDA(x, y, x + y)` evaluates (in the grammar evaluator) to a plain JS
 * function branded with `LAMBDA_BRAND`; use `isLambda(value)` to detect one.
 *
 *   - `fn(...args)` evaluates the body with the arguments bound to the
 *     parameters and returns the result (scalar or 2D array). Formula errors
 *     are thrown as `Error` values, exactly like any other function. Use
 *     `callLambdaSafe(fn, args)` to get the error back as a value instead.
 *   - Leaving out optional parameters (`[b]`), or passing `undefined`, leaves
 *     them "omitted": `ISOMITTED(param)` is TRUE and the
 *     parameter reads as blank. In a formula, more arguments or fewer than the
 *     required ones are #VALUE!.
 *   - The result `undefined` is a missing value, LAMBDA(x,IF(x=1,,x))(1). In
 *     an array it is a missing element, where null is a blank cell.
 *   - `fn.params` is the upper-case parameter name list, `fn.length` is not
 *     meaningful; use `fn.params.length` for the arity.
 *
 * The special forms LET, LAMBDA and ISOMITTED are implemented by the
 * evaluator (they need unevaluated arguments). The stubs exported below only
 * make them visible in SUPPORTED_FORMULAS.
 */
import { ERROR_CALC, ERROR_VALUE } from "../error";
import { toErrorValue, toNumber } from "../helper/value";
import { columnCount, to2D } from "../helper/array";
import { cellsOf } from "../helper/reference";

export const LAMBDA_BRAND = Symbol.for("tinysheet.formula-parser.lambda");

/**
 * Create a LAMBDA value.
 *
 * @param {String[]} params Upper-case parameter names.
 * @param {Function} invoke (argsArray) => result.
 * @param {Function} [invokeAny] The same, but the result may be a reference
 *   of the evaluator, to be passed on unread.
 * @param {Number} [required] How many parameters are not optional ([b]).
 * @returns {Function}
 */
export function createLambda(
  params,
  invoke,
  invokeAny = invoke,
  required = params.length
) {
  const fn = function lambda(...args) {
    return invoke(args);
  };

  Object.defineProperty(fn, LAMBDA_BRAND, { value: true });
  Object.defineProperty(fn, "params", { value: params.slice() });
  Object.defineProperty(fn, "required", { value: required });
  Object.defineProperty(fn, "any", {
    value: (...args) => invokeAny(args),
  });

  return fn;
}

/**
 * Whether a value is a LAMBDA produced by the formula grammar.
 *
 * @param {*} value
 * @returns {Boolean}
 */
export function isLambda(value) {
  return typeof value === "function" && value[LAMBDA_BRAND] === true;
}

/**
 * Call a LAMBDA, returning formula errors as error values instead of throwing.
 *
 * @param {Function} fn LAMBDA value.
 * @param {Array} args Arguments.
 * @returns {*}
 */
export function callLambdaSafe(fn, args) {
  try {
    return fn(...args);
  } catch (ex) {
    return toErrorValue(ex);
  }
}

function requireLambda(fn, arity) {
  // a function passed by its name (REDUCE(,A1:A9,SUM)) checks the count itself
  if (
    !isLambda(fn) ||
    (!fn.functionName && (fn.required > arity || fn.params.length < arity))
  ) {
    throw Error(ERROR_VALUE);
  }

  return fn;
}

// A LAMBDA result stored into a single element must be a scalar;
// 1x1 arrays are unwrapped, anything bigger is #CALC! (nested arrays).
function toElement(value) {
  if (Array.isArray(value)) {
    const matrix = to2D(value);

    if (matrix.length === 1 && matrix[0].length === 1) {
      return matrix[0][0];
    }

    return toErrorValue(ERROR_CALC);
  }
  if (isLambda(value)) {
    return toErrorValue(ERROR_CALC);
  }

  return value;
}

function throwIfError(value) {
  if (value instanceof Error) {
    throw value;
  }

  return value;
}

/** The first array argument: any value but an error or a missing one. */
function requireArray(value) {
  if (throwIfError(value) === void 0) {
    throw Error(ERROR_VALUE);
  }

  return to2D(value);
}

// A size of MAKEARRAY; 1 when it is left out.
function positiveInteger(value = 1) {
  const number = Math.trunc(toNumber(throwIfError(value)));

  if (!(number >= 1)) {
    throw Error(ERROR_VALUE);
  }

  return number;
}

const MAX_ELEMENTS = 1048576 * 16;

/**
 * MAP(array1, [array2, ...], lambda) → array of lambda(array1[i], array2[i], ...).
 * Arrays of different sizes are padded with #N/A.
 */
function MAP(...args) {
  if (args.length < 2) {
    throw Error(ERROR_VALUE);
  }
  const fn = args[args.length - 1];
  const arrays = args.slice(0, -1).map((value, k) => {
    if (k > 0 && !Array.isArray(value)) {
      throw Error(ERROR_VALUE);
    }

    return requireArray(value);
  });
  const cells = arrays.map(cellsOf);

  requireLambda(fn, arrays.length);

  const rows = Math.max(...arrays.map((m) => m.length));
  const cols = Math.max(...arrays.map(columnCount));
  const na = toErrorValue("N/A");
  const result = [];

  for (let i = 0; i < rows; i++) {
    const row = [];

    for (let j = 0; j < cols; j++) {
      const values = arrays.map((m, k) =>
        i < m.length && j < m[i].length ? cells[k].element(i, j) : na
      );

      row.push(toElement(callLambdaSafe(fn, values)));
    }
    result.push(row);
  }

  return result;
}

// An initial value left out: the first element of the array takes its place
// and the function is called from the second one on. (An empty cell is a
// blank initial value.)
const OMITTED = Symbol("omitted");

function reduceArgs(args) {
  if (args.length === 2) {
    return [null, args[0], args[1]];
  }
  if (args.length !== 3) {
    throw Error(ERROR_VALUE);
  }

  return [args[0] === void 0 ? OMITTED : args[0], args[1], args[2]];
}

/**
 * REDUCE([initial_value], array, lambda(accumulator, value)).
 */
function REDUCE(...args) {
  const [initial, array, fn] = reduceArgs(args);

  const matrix = requireArray(array);
  const cells = cellsOf(matrix);
  let accumulator = initial;

  requireLambda(fn, 2);
  for (let i = 0; i < matrix.length; i++) {
    const row = matrix[i];

    for (let j = 0; j < row.length; j++) {
      if (initial === OMITTED && i === 0 && j === 0) {
        accumulator = cells.element(i, j);
        continue;
      }
      accumulator = callLambdaSafe(fn.any, [accumulator, cells.element(i, j)]);
    }
  }

  return throwIfError(accumulator);
}

/**
 * SCAN([initial_value], array, lambda(accumulator, value)) → array of the
 * intermediate accumulator values, same shape as `array`.
 */
function SCAN(...args) {
  const [initial, array, fn] = reduceArgs(args);

  const matrix = requireArray(array);
  const cells = cellsOf(matrix);
  let accumulator = initial;

  requireLambda(fn, 2);

  return matrix.map((row, i) =>
    row.map((value, j) => {
      if (accumulator === OMITTED) {
        accumulator = cells.element(i, j);

        // a blank cell is a missing element of the result
        return value ?? void 0;
      }
      accumulator = toElement(
        callLambdaSafe(fn, [accumulator, cells.element(i, j)])
      );

      return accumulator;
    })
  );
}

/**
 * BYROW(array, lambda(row)) → column of one result per row.
 */
function BYROW(array, fn) {
  const matrix = requireArray(array);
  const cells = cellsOf(matrix);

  requireLambda(fn, 1);

  return matrix.map((_row, i) => [
    toElement(callLambdaSafe(fn, [cells.row(i)])),
  ]);
}

/**
 * BYCOL(array, lambda(column)) → row of one result per column.
 */
function BYCOL(array, fn) {
  const matrix = requireArray(array);
  const cells = cellsOf(matrix);
  const cols = columnCount(matrix);
  const result = [];

  requireLambda(fn, 1);
  for (let j = 0; j < cols; j++) {
    result.push(toElement(callLambdaSafe(fn, [cells.column(j)])));
  }

  return [result];
}

/**
 * MAKEARRAY(rows, columns, lambda(row, column)) with 1-based indexes.
 */
function MAKEARRAY(rows, cols, fn) {
  const rowCount = positiveInteger(rows);
  const colCount = positiveInteger(cols);

  requireLambda(fn, 2);
  if (rowCount * colCount > MAX_ELEMENTS) {
    throw Error(ERROR_VALUE);
  }
  const result = [];

  for (let i = 1; i <= rowCount; i++) {
    const row = [];

    for (let j = 1; j <= colCount; j++) {
      row.push(toElement(callLambdaSafe(fn, [i, j])));
    }
    result.push(row);
  }

  return result;
}

// Special forms handled by the evaluator; reaching these means the call
// bypassed the grammar (e.g. evaluateByOperator("LET", ...)).
function specialForm() {
  throw Error(ERROR_VALUE);
}

export default {
  MAP,
  REDUCE,
  SCAN,
  BYROW,
  BYCOL,
  MAKEARRAY,
  LET: specialForm,
  LAMBDA: specialForm,
  ISOMITTED: specialForm,
};
