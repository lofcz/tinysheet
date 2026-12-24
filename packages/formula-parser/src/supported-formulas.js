import CUSTOM_FUNCTIONS from "./functions";
import LIBRARY_FUNCTIONS from "./functions/library";

/** Function names, dotted ones such as BINOM.DIST.RANGE included. */
const SUPPORTED_FORMULAS = [
  ...new Set([...Object.keys(CUSTOM_FUNCTIONS), ...LIBRARY_FUNCTIONS.keys()]),
];

export default SUPPORTED_FORMULAS;
