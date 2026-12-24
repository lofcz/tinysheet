/**
 * The functions the evaluator can call: those of formulajs and, where they
 * need the engine or the host, functions of TinySheet itself.
 *
 * Every module exports a plain object `{ NAME: (...args) => result }` where
 * NAME is the upper-case Excel name (dotted names such as "FORECAST.LINEAR"
 * are plain keys). Entries here take precedence over formulajs.
 *
 * Arguments arrive exactly as the grammar produces them: scalars, or 2D
 * arrays (row-major) for ranges and array literals. Errors are signalled by
 * returning or throwing an Error whose message is an error code from
 * ../error.js (e.g. ERROR_VALUE, ERROR_NOT_AVAILABLE).
 */
import lambda from "./lambda";
import groupby from "./groupby";
import misc from "./misc";
import { setFunctionRegistry } from "./eta";
import LEGACY_FUNCTION_NAMES from "./legacy";
import LIBRARY_FUNCTIONS from "./library";

const CUSTOM_FUNCTIONS = Object.assign(
  Object.create(null),
  lambda,
  groupby,
  misc
);

/**
 * @param {String} name Upper-case function name.
 * @returns {Function|undefined}
 */
export function resolveFunction(name) {
  return CUSTOM_FUNCTIONS[name] || LIBRARY_FUNCTIONS.get(name);
}

setFunctionRegistry(resolveFunction);

// Resolved on call so aliases follow whichever implementation wins.
Object.keys(LEGACY_FUNCTION_NAMES).forEach((legacyName) => {
  const target = LEGACY_FUNCTION_NAMES[legacyName];
  CUSTOM_FUNCTIONS[legacyName] = (...args) => resolveFunction(target)(...args);
});

export { LEGACY_FUNCTION_NAMES };
export default CUSTOM_FUNCTIONS;
