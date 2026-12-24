import Parser from "../src/parser";
import SUPPORTED_FORMULAS from "../src/supported-formulas";
import { isErrorString, toErrorValue } from "../src/helper/value";

const KNOWN = new Set(SUPPORTED_FORMULAS);

/** A cell value: "#N/A" in a cell is the error. */
function cellValue(value) {
  if (Array.isArray(value)) {
    return value.map(cellValue);
  }

  return isErrorString(value) ? toErrorValue(value) : value;
}

/** Calls a function from a formula, with its arguments in variables. */
function call(name, args) {
  const parser = new Parser();
  const list = args.map((value, i) => {
    parser.setVariable(`arg_${i}`, cellValue(value));

    return value === undefined ? "" : `arg_${i}`;
  });
  const { error, result } = parser.parse(`${name}(${list.join()})`);

  if (error) {
    throw new Error(error.replace(/^#|[!?]$/g, ""));
  }

  return result;
}

/** The functions by name: `functions.ROUND(1.25, 1)`. */
export default new Proxy(
  {},
  {
    get: (_target, name) =>
      KNOWN.has(name) ? (...args) => call(name, args) : undefined,
  }
);
