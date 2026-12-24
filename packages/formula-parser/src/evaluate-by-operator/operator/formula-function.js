import { resolveFunction } from "./../../functions";
import SUPPORTED_FORMULAS from "./../../supported-formulas";
import { ERROR_NAME } from "./../../error";

export const SYMBOL = SUPPORTED_FORMULAS;

export default function func(symbol) {
  return function __formulaFunction(...params) {
    const formula = resolveFunction(symbol.toUpperCase());

    if (!formula) {
      throw Error(ERROR_NAME);
    }
    const result = formula(...params);

    if (result instanceof Error) {
      throw result;
    }

    return result;
  };
}

func.isFactory = true;
func.SYMBOL = SYMBOL;
