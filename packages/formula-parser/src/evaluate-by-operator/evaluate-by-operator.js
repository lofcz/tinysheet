/* eslint-disable import/no-named-as-default-member */
import formulaFunction from "./operator/formula-function";
import { ERROR_NAME } from "./../error";

const availableOperators = Object.create(null);

/**
 * Calls a registered function by its name (the operators of a formula are
 * evaluated in ./excel-operators.js).
 *
 * @param {String} operator Function name.
 * @param {Array} [params=[]] Arguments.
 * @returns {*}
 */
export default function evaluateByOperator(operator, params = []) {
  operator = operator.toUpperCase();

  if (!availableOperators[operator]) {
    throw Error(ERROR_NAME);
  }

  return availableOperators[operator](...params);
}

/**
 * Register operator.
 *
 * @param {String|Array} symbol Symbol to register.
 * @param {Function} func Logic to register for this symbol.
 */
export function registerOperation(symbol, func) {
  if (!Array.isArray(symbol)) {
    symbol = [symbol.toUpperCase()];
  }
  symbol.forEach((s) => {
    if (func.isFactory) {
      availableOperators[s] = func(s);
    } else {
      availableOperators[s] = func;
    }
  });
}

registerOperation(formulaFunction.SYMBOL, formulaFunction);
