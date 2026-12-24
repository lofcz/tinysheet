/**
 * The functions of formulajs in the calling convention of ./index.js.
 *
 * formulajs takes and returns error values of its own, recognised by
 * identity, while the engine uses the ones of ../helper/value.js; both occur
 * inside arrays too. An array of one element that a dynamic array function
 * returns is that element here.
 */
import { ERROR_VALUE } from "../error";
import formulajs from "../formulajs";
import { requiredArguments } from "../grammar-parser/function-traits";
import {
  fail,
  isErrorString,
  toErrorValue,
  toFormulajsError,
} from "../helper/value";

const { utils, ...functions } = formulajs;

const DYNAMIC_ARRAY_FUNCTIONS = new Set([
  "CHOOSECOLS",
  "CHOOSEROWS",
  "DROP",
  "EXPAND",
  "FILTER",
  "HSTACK",
  "RANDARRAY",
  "SEQUENCE",
  "SORT",
  "SORTBY",
  "TAKE",
  "TOCOL",
  "TOROW",
  "TRIMRANGE",
  "UNIQUE",
  "VSTACK",
  "WRAPCOLS",
  "WRAPROWS",
]);

/** The value with its errors converted; an array without any is not copied. */
function mapErrors(value, convert) {
  if (value instanceof Error) {
    return convert(value);
  }
  if (!Array.isArray(value)) {
    return value;
  }
  let result = value;

  for (let i = 0; i < value.length; i++) {
    const element = value[i];

    if (typeof element === "object" && element !== null) {
      const converted = mapErrors(element, convert);

      if (converted !== element) {
        result = result === value ? value.slice() : result;
        result[i] = converted;
      }
    }
  }

  return result;
}

function singleElement(value) {
  return Array.isArray(value) && value.length === 1 && value[0].length === 1
    ? value[0][0]
    : value;
}

function adapt(name, fn) {
  const isDynamicArray = DYNAMIC_ARRAY_FUNCTIONS.has(name);
  const required = requiredArguments(name);

  return (...params) => {
    if (params.length < required) {
      fail(ERROR_VALUE);
    }
    const result = mapErrors(
      fn(...params.map((param) => mapErrors(param, toFormulajsError))),
      toErrorValue
    );

    return isDynamicArray ? singleElement(result) : result;
  };
}

function functionsIn(scope, prefix) {
  return Object.keys(scope).flatMap((key) => {
    const value = scope[key];
    const name = prefix + key;

    if (typeof value === "function") {
      return [[name, adapt(name, value)], ...functionsIn(value, `${name}.`)];
    }

    return value && typeof value === "object"
      ? functionsIn(value, `${name}.`)
      : [];
  });
}

/** Functions by name, dotted names such as "BINOM.DIST.RANGE" included. */
const LIBRARY_FUNCTIONS = new Map(functionsIn(functions, ""));

export default LIBRARY_FUNCTIONS;

function criterionValue(value) {
  return toFormulajsError(isErrorString(value) ? toErrorValue(value) : value);
}

/**
 * Predicate for one cell of database criteria, or null for an empty one.
 * Errors may be given as error values or by their text ("#N/A").
 */
export function databaseCriterion(value) {
  const matches = utils.criteria.databaseCriterion(criterionValue(value));

  return matches && ((candidate) => matches(criterionValue(candidate)));
}
