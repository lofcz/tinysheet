/**
 * The functions of formulajs in the calling convention of ./index.js.
 *
 * formulajs takes and returns error values of its own, recognised by
 * identity, while the engine uses the ones of ../helper/value.js; both occur
 * inside arrays too.
 */
import { ERROR_VALUE } from "../error";
import formulajs from "../formulajs";
import { deriveShared } from "../helper/shared-range";
import { requiredArguments } from "../grammar-parser/function-traits";
import {
  fail,
  isErrorString,
  toErrorValue,
  toFormulajsError,
} from "../helper/value";

const { utils, ...functions } = formulajs;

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

function toFormulajsArgument(value) {
  return Array.isArray(value)
    ? deriveShared(value, "formulajs", (array) =>
        mapErrors(array, toFormulajsError)
      )
    : mapErrors(value, toFormulajsError);
}

// formulajs 5.0 puts zeros into the blanks of the array it is given.
const CHANGES_ARGUMENTS = new Set(["TRANSPOSE"]);

function copyRows(value) {
  return Array.isArray(value)
    ? value.map((row) => (Array.isArray(row) ? row.slice() : row))
    : value;
}

function adapt(name, fn) {
  const required = requiredArguments(name);

  return (...params) => {
    if (params.length < required) {
      fail(ERROR_VALUE);
    }
    const args = params.map(toFormulajsArgument);

    return mapErrors(
      fn(...(CHANGES_ARGUMENTS.has(name) ? args.map(copyRows) : args)),
      toErrorValue
    );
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
