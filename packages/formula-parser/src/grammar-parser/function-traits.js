/**
 * Per-function argument traits used by the evaluator:
 *
 * - `arrayParams(key)`: which parameters accept arrays / references. A
 *   parameter that does not is "scalar": when a 2D array is passed there the
 *   evaluator calls the function once per element and returns a same-shaped
 *   array (Excel's implicit lifting: ABS({-1,2}), ROUND(A1:A3,0)).
 *
 *   The default for built-in functions (formulajs and ./functions) is that
 *   every parameter is scalar. ARRAY_PARAMS below lists the exceptions:
 *   aggregates (SUM, COUNT, SUMPRODUCT, ...), lookup/array functions, some
 *   of which lift the other parameters themselves (INDEX, XLOOKUP, ...), and
 *   the array parameters of otherwise scalar functions (TEXTSPLIT's
 *   delimiters, NPV's values, ...).
 *
 *   A function may declare its own traits with an `arrayParams` property:
 *   `true` (no lifting at all), or the list of array-accepting parameter
 *   indexes (the other ones are lifted). The property is read from the
 *   ../functions entry and from functions registered with
 *   `Parser#setFunction`; host functions with a non-Excel name are never
 *   lifted unless they declare it.
 *
 * - `unionPolicy(key)`: how a multi-area reference (`(A1:A2,C1:C2)`) is
 *   passed: "spread" as one argument per area (variadic aggregates),
 *   "flatten" as a single row of all values (LARGE, RANK, ...), otherwise
 *   #VALUE!.
 *
 * - `wrapsReference(key, index)`: aggregates that must see a single-cell
 *   reference as a 1x1 array, so that text and logicals in referenced cells
 *   are ignored while typed arguments are coerced (SUM(A1) with A1 = TRUE is
 *   0, SUM(TRUE) is 1, SUM("abc") is #VALUE!).
 *
 * - `requiredArguments(key)` and `maximumArguments(key)`: how many arguments
 *   a call takes. Excel refuses to enter a formula with fewer or more; here
 *   it is #VALUE!.
 */
import LEGACY_FUNCTION_NAMES from "../functions/legacy";
import { toErrorValue } from "../helper/value";

const ALL = true;

/** SUMIF and AVERAGEIF read as many cells of the third argument as of the first. */
export function sizedByRange(key) {
  return key === "SUMIF" || key === "AVERAGEIF";
}

const ALL_INDEXES = () => true;

// Every parameter is scalar (lifted).
const LIFT_ALL = () => false;

function from(start) {
  return (index) => index >= start;
}

function list(...indexes) {
  return (index) => indexes.indexOf(index) !== -1;
}

// SUMIFS(sum_range, criteria_range1, criteria1, ...): criteria are scalar.
const SUMIFS_LIKE = (index) => index === 0 || index % 2 === 1;
const COUNTIFS_LIKE = (index) => index % 2 === 0;

function names(text) {
  return text.trim().split(/\s+/);
}

const ARRAY_PARAMS = Object.create(null);

function define(nameList, spec) {
  names(nameList).forEach((name) => {
    ARRAY_PARAMS[name] = spec;
  });
}

// Aggregates and multi-array statistics: every argument takes arrays.
define(
  `SUM AVERAGE AVERAGEA COUNT COUNTA MAX MAXA MIN MINA PRODUCT
   SUMSQ MEDIAN MODE MODE.SNGL MODE.MULT MODESNGL MODEMULT STDEV STDEV.S
   STDEV.P STDEVS STDEVP STDEVA STDEVPA VAR VAR.S VAR.P VARS VARP VARA VARPA
   AVEDEV DEVSQ GEOMEAN HARMEAN KURT SKEW SKEW.P SKEWP GCD LCM IMSUM
   IMPRODUCT AND OR XOR CONCAT MULTINOMIAL SUMPRODUCT SUMX2MY2 SUMX2PY2
   SUMXMY2 CORREL COVAR COVARIANCE.P COVARIANCE.S COVARIANCEP COVARIANCES
   PEARSON RSQ SLOPE INTERCEPT STEYX MMULT MDETERM MINVERSE TRANSPOSE
   FREQUENCY LINEST LOGEST TREND GROWTH PERCENTOF
   GROUPBY PIVOTBY FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY
   FORECAST.ETS.STAT`,
  ALL
);

// Lookup, dynamic-array and self-lifting functions.
define(
  `LOOKUP INDEX FILTER CHOOSEROWS CHOOSECOLS HSTACK VSTACK TRIMRANGE
   ARRAYTOTEXT TEXTJOIN`,
  ALL
);
define("SEQUENCE RANDARRAY MUNIT", LIFT_ALL);
define("TAKE DROP TOCOL TOROW WRAPROWS WRAPCOLS UNIQUE", list(0));
define("EXPAND", list(0, 3));
define("SORT", list(0, 1, 2));
define("SORTBY", (index) => index === 0 || index % 2 === 1);
define("MATCH XMATCH VLOOKUP HLOOKUP", list(0, 1));
define("XLOOKUP", list(0, 1, 2, 3));

// Higher-order, lazy and reference functions.
define(
  `MAP REDUCE SCAN BYROW BYCOL MAKEARRAY LET LAMBDA ISOMITTED IF IFS IFERROR
   IFNA CHOOSE SWITCH ROW COLUMN ROWS COLUMNS AREAS ISREF TYPE CELL OFFSET
   INDIRECT ISFORMULA FORMULATEXT SHEET SHEETS`,
  ALL
);

// Database functions.
define(
  `DAVERAGE DCOUNT DCOUNTA DGET DMAX DMIN DPRODUCT DSTDEV DSTDEVP DSUM DVAR
   DVARP`,
  ALL
);

// Scalar functions with array parameters.
define("LARGE SMALL TRIMMEAN Z.TEST ZTEST IRR MIRR", list(0));
define(
  `PERCENTILE PERCENTILE.INC PERCENTILE.EXC PERCENTILEINC PERCENTILEEXC
   QUARTILE QUARTILE.INC QUARTILE.EXC QUARTILEINC QUARTILEEXC PERCENTRANK
   PERCENTRANK.INC PERCENTRANK.EXC PERCENTRANKINC PERCENTRANKEXC`,
  list(0)
);
define("RANK RANK.EQ RANK.AVG RANKEQ RANKAVG FVSCHEDULE", list(1));
define("PROB CHISQ.TEST CHITEST F.TEST FTEST T.TEST TTEST XIRR", list(0, 1));
define("COUNTIF COUNTBLANK", list(0));
define("TEXTBEFORE TEXTAFTER", list(1));
define("TEXTSPLIT", list(1, 2, 5));
define("FORECAST FORECAST.LINEAR XNPV", list(1, 2));
define("SUMIF AVERAGEIF", list(0, 2));
define("SUMIFS AVERAGEIFS MAXIFS MINIFS", SUMIFS_LIKE);
define("COUNTIFS", COUNTIFS_LIKE);
define("NPV SUBTOTAL", from(1));
define("AGGREGATE", from(2));
define("SERIESSUM", list(3));
define("NETWORKDAYS WORKDAY", list(2));
define("NETWORKDAYS.INTL NETWORKDAYSINTL WORKDAY.INTL WORKDAYINTL", list(3));

// The functions of the former Analysis ToolPak. They read their arguments one
// by one, each with its own checks, so the error of an argument read later
// loses to #VALUE! or #NUM! of an earlier one (EDATE(TRUE,NA()) is #VALUE!),
// and they refuse a range of several cells where they expect one value.
const TOOLPAK = new Set(
  names(
    `ACCRINT ACCRINTM AMORDEGRC AMORLINC BESSELI BESSELJ BESSELK BESSELY BIN2DEC
     BIN2HEX BIN2OCT COMPLEX CONVERT COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD
     COUPNUM COUPPCD CUMIPMT CUMPRINC DEC2BIN DEC2HEX DEC2OCT DELTA DISC
     DOLLARDE DOLLARFR DURATION EDATE EFFECT EOMONTH ERF ERF.PRECISE ERFC
     ERFC.PRECISE FACTDOUBLE FVSCHEDULE GESTEP HEX2BIN HEX2DEC HEX2OCT IMABS
     IMAGINARY IMARGUMENT IMCONJUGATE IMCOS IMCOSH IMCOT IMCSC IMCSCH IMDIV
     IMEXP IMLN IMLOG10 IMLOG2 IMPOWER IMPRODUCT IMREAL IMSEC IMSECH IMSIN
     IMSINH IMSQRT IMSUB IMSUM IMTAN INTRATE ISEVEN ISODD MDURATION MROUND
     MULTINOMIAL NETWORKDAYS NETWORKDAYS.INTL NOMINAL OCT2BIN OCT2DEC OCT2HEX
     ODDFPRICE ODDFYIELD ODDLPRICE ODDLYIELD PRICE PRICEDISC PRICEMAT QUOTIENT
     RANDBETWEEN RECEIVED SERIESSUM SQRTPI TBILLEQ TBILLPRICE TBILLYIELD
     WEEKNUM WORKDAY WORKDAY.INTL XIRR XNPV YEARFRAC YIELD YIELDDISC YIELDMAT`
  )
);

const COUNTIFS_CRITERIA = (index) => index % 2 === 1;
const SUMIFS_CRITERIA = (index) => index > 0 && index % 2 === 0;

// COUNTIF(A1:A9,NA()) counts the cells with #N/A.
const TAKES_ERROR = {
  COUNTIF: COUNTIFS_CRITERIA,
  COUNTIFS: COUNTIFS_CRITERIA,
  SUMIF: list(1),
  AVERAGEIF: list(1),
  SUMIFS: SUMIFS_CRITERIA,
  AVERAGEIFS: SUMIFS_CRITERIA,
  MAXIFS: SUMIFS_CRITERIA,
  MINIFS: SUMIFS_CRITERIA,
  // if_not_found, which may not be needed
  XLOOKUP: list(3),
  // match_type is read after the other two
  MATCH: list(2),
  // an element or the accumulator may be an error, a wrong LAMBDA is #VALUE!
  MAP: ALL_INDEXES,
  REDUCE: ALL_INDEXES,
  SCAN: ALL_INDEXES,
  BYROW: ALL_INDEXES,
  BYCOL: ALL_INDEXES,
  MAKEARRAY: list(2),
  // an empty cell as the first argument is #VALUE! first
  WRAPROWS: list(1),
  WRAPCOLS: list(1),
  SUMX2MY2: list(1),
  SUMX2PY2: list(1),
  SUMXMY2: list(1),
};

/**
 * Whether an error value given at `index` goes to the function, which knows
 * what to do with it or reports another wrong argument first. Elsewhere the
 * first error among the arguments is the result.
 *
 * @param {String} key Upper-case function name.
 * @param {Number} index
 * @returns {Boolean}
 */
export function takesError(key, index) {
  const name = canonical(key);

  return TOOLPAK.has(name) || !!TAKES_ERROR[name]?.(index);
}

/**
 * Whether a parameter that expects one value is #VALUE! for a reference to
 * several cells, where other functions are called once per cell.
 *
 * @param {String} key Upper-case function name.
 * @param {Number} index
 * @returns {Boolean}
 */
export function refusesRange(key, index) {
  const name = canonical(key);

  if (
    !TOOLPAK.has(name) ||
    // the weekend, which may be a text, is lifted
    (index === 2 && name.endsWith(".INTL"))
  ) {
    return false;
  }
  const accepts = builtinArrayParams(name);

  return accepts !== ALL && !accepts(index);
}

const REFERENCE_ONLY = Object.assign(Object.create(null), {
  COUNTIF: list(0),
  COUNTBLANK: list(0),
  RANK: list(1),
  "RANK.EQ": list(1),
  "RANK.AVG": list(1),
  SUMIF: list(0, 2),
  AVERAGEIF: list(0, 2),
  SUMIFS: SUMIFS_LIKE,
  AVERAGEIFS: SUMIFS_LIKE,
  MAXIFS: SUMIFS_LIKE,
  MINIFS: SUMIFS_LIKE,
  COUNTIFS: COUNTIFS_LIKE,
  SUBTOTAL: from(1),
});

const DATABASE = new Set(
  names(
    `DAVERAGE DCOUNT DCOUNTA DGET DMAX DMIN DPRODUCT DSTDEV DSTDEVP DSUM DVAR
     DVARP`
  )
);

DATABASE.forEach((name) => {
  REFERENCE_ONLY[name] = list(0);
});

/**
 * Whether a parameter takes references only: Excel refuses to enter a
 * constant there, and an array or value computed in the formula is #VALUE!.
 *
 * @param {String} key Upper-case function name.
 * @param {Number} index
 * @param {Array} params The arguments before this one.
 * @returns {Boolean}
 */
export function referenceOnly(key, index, params) {
  const name = canonical(key);

  if (name === "AGGREGATE") {
    // functions 14 to 19 (LARGE, PERCENTILE.INC, ...) take one array
    return index > 2 ? !(params[0] >= 14) : index === 2 && params[0] < 14;
  }

  return !!REFERENCE_ONLY[name] && REFERENCE_ONLY[name](index);
}

/** DSUM and the like: database, field, criteria. */
export function isDatabase(key) {
  return DATABASE.has(key);
}

/** Lookups take an array of the values to find, and give an array. */
export function looksUpArrays(key) {
  return /^(?:X?MATCH|[XVH]LOOKUP)$/.test(key);
}

/** Functions whose array gets a 0 for a blank value (not a blank cell). */
export function holdsNoBlank(key, index) {
  return (
    /^[HV]STACK$/.test(key) ||
    (index === 0 &&
      /^(?:TAKE|DROP|TOCOL|TOROW|CHOOSECOLS|CHOOSEROWS|FILTER)$/.test(key))
  );
}

function canonical(key) {
  return ARRAY_PARAMS[key] === void 0 && LEGACY_FUNCTION_NAMES[key]
    ? LEGACY_FUNCTION_NAMES[key]
    : key;
}

/**
 * Normalize an `arrayParams` declaration (true / index list / predicate).
 *
 * @param {*} spec
 * @returns {Boolean|Function|null} true: nothing is lifted; a predicate
 *   telling whether a parameter index accepts arrays; null: invalid.
 */
export function normalizeArrayParams(spec) {
  if (spec === true) {
    return ALL;
  }
  if (spec === false) {
    return LIFT_ALL;
  }
  if (Array.isArray(spec)) {
    return list(...spec);
  }
  if (typeof spec === "function") {
    return spec;
  }

  return null;
}

/**
 * Array-parameter traits of a built-in function.
 *
 * @param {String} key Upper-case function name.
 * @returns {Boolean|Function} true when no parameter is lifted, otherwise a
 *   predicate `(index) => acceptsArrays`.
 */
export function builtinArrayParams(key) {
  const spec = ARRAY_PARAMS[canonical(key)];

  return spec === void 0 ? LIFT_ALL : spec;
}

const DYNAMIC_ARRAY_FUNCTIONS = new Set(
  names(
    `CHOOSECOLS CHOOSEROWS DROP EXPAND FILTER HSTACK RANDARRAY SEQUENCE SORT
     SORTBY TAKE TOCOL TOROW TRIMRANGE UNIQUE VSTACK WRAPCOLS WRAPROWS`
  )
);

/**
 * Whether the host receives the element when a formula that ends in this call
 * gives an array of one. Inside a formula it stays an array: SUM ignores the
 * logical in SUM(ISTEXT({"a"})).
 *
 * @param {String} key Upper-case function name.
 * @returns {Boolean}
 */
export function givesElement(key) {
  return (
    DYNAMIC_ARRAY_FUNCTIONS.has(key) ||
    key === "INDEX" ||
    (builtinArrayParams(key) !== ALL && key !== "TEXTSPLIT")
  );
}

const SPREAD_UNION = new Set(
  names(
    `SUM AVERAGE AVERAGEA COUNT COUNTA COUNTBLANK MAX MAXA MIN MINA PRODUCT
     SUMSQ MEDIAN MODE MODE.SNGL MODE.MULT STDEV STDEV.S STDEV.P STDEVP
     STDEVA STDEVPA VAR VAR.S VAR.P VARP VARA VARPA AVEDEV DEVSQ GEOMEAN
     HARMEAN KURT SKEW SKEW.P AND OR XOR GCD LCM CONCAT SUBTOTAL VSTACK
     HSTACK`
  )
);

const MISSING_IS_ZERO = new Set(
  names(
    `SUM AVERAGE AVERAGEA COUNT COUNTA MAX MAXA MIN MINA SUMSQ MEDIAN MODE
     MODE.SNGL MODE.MULT STDEV STDEV.S STDEV.P STDEVP STDEVA STDEVPA VAR VAR.S
     VAR.P VARP VARA VARPA AVEDEV DEVSQ GEOMEAN HARMEAN KURT SKEW SKEW.P AND OR
     XOR TYPE`
  )
);

const MISSING_IS_BLANK = {
  ISBLANK: list(0),
  SORT: list(0),
  SORTBY: list(0),
  UNIQUE: list(0),
  EXPAND: list(0),
  TRANSPOSE: list(0),
};

const NEEDS_ARRAY = {
  VSTACK: ALL_INDEXES,
  HSTACK: ALL_INDEXES,
  TAKE: list(0),
  DROP: list(0),
  CHOOSECOLS: list(0),
  CHOOSEROWS: list(0),
  TOCOL: list(0),
  TOROW: list(0),
  WRAPROWS: list(0),
  WRAPCOLS: list(0),
  FILTER: list(0, 1),
  LOOKUP: list(1, 2),
  XLOOKUP: list(1, 2),
  XMATCH: list(1),
  TEXTSPLIT: list(0),
  AGGREGATE: from(2),
};

/**
 * What a function receives for an argument written empty. The aggregates read
 * a 0 (AVERAGE(1,,3) = 4/3, MAX(,-5) = 0, COUNT(1,,2) = 3, AND(,TRUE) =
 * FALSE), ISBLANK and SORT a blank, and an array to take from is #VALUE!; the
 * others get `undefined` and apply the default of the parameter.
 *
 * @param {String} key Upper-case function name.
 * @param {Number} index
 * @returns {0|null|undefined|Error}
 */
export function missingArgument(key, index) {
  const name = canonical(key);

  if (MISSING_IS_ZERO.has(name)) {
    return 0;
  }
  if (MISSING_IS_BLANK[name]?.(index)) {
    return null;
  }

  return NEEDS_ARRAY[name]?.(index) ? toErrorValue("VALUE") : void 0;
}

const FLATTEN_UNION = new Set(
  names(
    `LARGE SMALL RANK RANK.EQ RANK.AVG PERCENTILE PERCENTILE.INC
     PERCENTILE.EXC QUARTILE QUARTILE.INC QUARTILE.EXC PERCENTRANK
     PERCENTRANK.INC PERCENTRANK.EXC TRIMMEAN FREQUENCY AGGREGATE`
  )
);

/** TOCOL and TOROW read a union, or a 3-D reference, area by area. */
export function stacksAreas(key) {
  return key === "TOCOL" || key === "TOROW";
}

const UNION_ERRORS = Object.create(null);

names("CHOOSECOLS CHOOSEROWS FILTER LINEST LOGEST TREND GROWTH MATCH").forEach(
  (name) => {
    UNION_ERRORS[name] = "REF";
  }
);
UNION_ERRORS.XLOOKUP = "N/A";
UNION_ERRORS.XMATCH = "N/A";

/** The error of a multi-area reference, where it is not #VALUE!. */
export function unionError(key, index) {
  const code = UNION_ERRORS[key];

  return !code || (key === "MATCH" && index !== 2) ? null : toErrorValue(code);
}

// SUM reads the first cell of each reference in an array of them,
// SUMPRODUCT and COUNT text, functions of two arrays a missing element.
const FIRST_CELLS = new Set(
  names(
    `SUM AVERAGE AVERAGEA COUNTA MAX MAXA MIN MINA PRODUCT SUMSQ STDEV STDEV.S
     STDEV.P STDEVP STDEVA STDEVPA VAR VAR.S VAR.P VARP VARA VARPA`
  )
);
const PAIRS = new Set(
  names(
    `SUMX2MY2 SUMX2PY2 SUMXMY2 CORREL COVAR COVARIANCE.P COVARIANCE.S PEARSON
     RSQ SLOPE INTERCEPT STEYX FORECAST FORECAST.LINEAR`
  )
);
const MOVES_ELEMENTS = new Set(
  names("SORT SORTBY UNIQUE EXPAND WRAPROWS WRAPCOLS TRANSPOSE INDEX")
);
const EACH_REFERENCE = new Set(names("N T ROW COLUMN"));

/**
 * What becomes of an array of references (OFFSET(A1,{0;1},0)) as an argument:
 * "each" calls the function for every reference, "first" reads the first cell
 * of each, "row" takes its row number, "cells" hands them to a LAMBDA, "move" passes them on; "text" and
 * "missing" are what the elements count as. Otherwise they are #VALUE!.
 *
 * @param {String} key Upper-case function name.
 * @param {Number} index
 * @returns {String|null}
 */
export function referenceArrayPolicy(key, index) {
  const name = canonical(key);

  if (
    EACH_REFERENCE.has(name) ||
    refusesRange(name, index) ||
    referenceOnly(name, index, [0]) ||
    (name === "MATCH" && index === 2)
  ) {
    return "each";
  }
  if (readsCells(name, index)) {
    return "cells";
  }
  if (name === "SORTBY" && index > 0) {
    return "row";
  }
  if (FIRST_CELLS.has(name)) {
    return "first";
  }
  if (MOVES_ELEMENTS.has(name) && index === 0) {
    return "move";
  }
  if (PAIRS.has(name)) {
    return "missing";
  }

  return name === "SUMPRODUCT" || name === "COUNT" ? "text" : null;
}

/**
 * @param {String} key Upper-case function name.
 * @returns {"spread"|"flatten"|null}
 */
export function unionPolicy(key) {
  const name = canonical(key);

  if (SPREAD_UNION.has(name)) {
    return "spread";
  }
  if (FLATTEN_UNION.has(name)) {
    return "flatten";
  }

  return null;
}

// Functions that take 3-D references, and how: the lists of Microsoft's
// "Create a reference to the same cell range on multiple worksheets" and
// "Overview of formulas in Excel", [MS-OI29500] 18.17.2.3 (d), and for the
// order statistics and text functions the behaviour of Excel.
const SPAN_SPREAD = new Set(
  names(
    `SUM AVERAGE AVERAGEA COUNT COUNTA MAX MAXA MIN MINA PRODUCT STDEV STDEV.S
     STDEV.P STDEVA STDEVP STDEVPA VAR VAR.S VAR.P VARA VARP VARPA AND OR
     AVEDEV DEVSQ GEOMEAN HARMEAN KURT MEDIAN SKEW SUMSQ CONCAT VSTACK HSTACK`
  )
);
// Functions with other parameters: the first (or only) one that takes a span.
const SPAN_SPREAD_FROM = { NPV: 1, TEXTJOIN: 2 };
const SPAN_FLATTEN = {
  LARGE: 0,
  SMALL: 0,
  PERCENTILE: 0,
  "PERCENTILE.INC": 0,
  "PERCENTILE.EXC": 0,
  QUARTILE: 0,
  "QUARTILE.INC": 0,
  "QUARTILE.EXC": 0,
  TRIMMEAN: 0,
  ZTEST: 0,
  "Z.TEST": 0,
  RANK: 1,
  "RANK.EQ": 1,
  "RANK.AVG": 1,
};

/**
 * How a 3-D reference (`Jan:Mar!A1:B2`) reaches a parameter: "spread" as one
 * argument per sheet, "flatten" as a single row of all values, "stack" as one
 * array with the sheets below each other; null when the function takes none.
 *
 * @param {String} key Upper-case function name.
 * @param {Number} index
 * @returns {"spread"|"flatten"|null}
 */
export function spanPolicy(key, index) {
  const name = canonical(key);

  if (SPAN_SPREAD.has(name) || index >= SPAN_SPREAD_FROM[name]) {
    return "spread";
  }

  return SPAN_FLATTEN[name] === index ? "flatten" : null;
}

const WRAP_ALL = new Set(
  names(
    `SUM AVERAGE AVERAGEA COUNT MAX MAXA MIN MINA PRODUCT SUMSQ MEDIAN MODE
     MODE.SNGL MODE.MULT STDEV STDEV.S STDEV.P STDEVP STDEVA STDEVPA VAR
     VAR.S VAR.P VARP VARA VARPA`
  )
);

const LAMBDA_FUNCTIONS = new Set(names("MAP REDUCE SCAN BYROW BYCOL"));

const WRAP_FROM = { SUBTOTAL: 1, NPV: 1, AGGREGATE: 2 };

// Functions whose array parameters read a cell as they read a range.
const WRAPS = Object.create(null);

names(
  `LARGE SMALL PERCENTILE PERCENTILE.INC PERCENTILE.EXC QUARTILE QUARTILE.INC
   QUARTILE.EXC PERCENTRANK PERCENTRANK.INC PERCENTRANK.EXC TRIMMEAN Z.TEST
   ZTEST RANK RANK.EQ RANK.AVG PROB CHISQ.TEST CHITEST F.TEST FTEST T.TEST
   TTEST IRR MIRR AVEDEV DEVSQ GEOMEAN HARMEAN KURT SKEW SKEW.P AND OR XOR
   LINEST LOGEST TREND GROWTH`
).forEach((name) => {
  const spec = ARRAY_PARAMS[name];

  WRAPS[name] = spec === ALL ? ALL_INDEXES : spec;
});
WRAPS.MAP = ALL_INDEXES;
WRAPS.BYROW = list(0);
WRAPS.BYCOL = list(0);
WRAPS.REDUCE = list(1);
WRAPS.SCAN = list(1);
WRAPS.TOCOL = list(0);
WRAPS.TOROW = list(0);
WRAPS.VSTACK = ALL_INDEXES;
WRAPS.HSTACK = ALL_INDEXES;
WRAPS.FREQUENCY = list(1);
WRAPS.MATCH = list(1);
WRAPS.XMATCH = list(1);
WRAPS.XLOOKUP = list(1, 2);
WRAPS.LOOKUP = list(1, 2);
WRAPS.VLOOKUP = list(1);
WRAPS.HLOOKUP = list(1);

/** Whether a function hands the cells of its array arguments to a LAMBDA. */
export function readsCells(key, index) {
  return LAMBDA_FUNCTIONS.has(key) && !!WRAPS[key]?.(index);
}

/**
 * Whether a single-cell reference passed at `index` must reach the function
 * as a 1x1 array (reference semantics) rather than as a typed scalar.
 *
 * @param {String} key Upper-case function name.
 * @param {Number} index
 * @returns {Boolean}
 */
export function wrapsReference(key, index) {
  const name = canonical(key);

  if (WRAP_ALL.has(name)) {
    return true;
  }
  if (index >= WRAP_FROM[name]) {
    return true;
  }

  return !!WRAPS[name] && WRAPS[name](index);
}

/** Function name -> number, from lists of names by number. */
function numbersOf(lists) {
  return new Map(
    Object.entries(lists).flatMap(([number, nameList]) =>
      names(nameList).map((name) => [name, Number(number)])
    )
  );
}

const REQUIRED_ARGUMENTS = numbersOf({
  1: `AND ARABIC ARRAYTOTEXT ASC BAHTTEXT BIN2DEC BIN2HEX BIN2OCT CEILING.MATH
     CEILING.PRECISE CHAR CODE DATEVALUE DAY DBCS DEC2BIN DEC2HEX DEC2OCT DEVSQ
     DOLLAR ENCODEURL ERF ERF.PRECISE ERFC ERFC.PRECISE FACT FLOOR.MATH
     FLOOR.PRECISE GAMMA GAMMALN GAMMALN.PRECISE GAUSS GCD GEOMEAN GROWTH
     HARMEAN HEX2BIN HEX2DEC HEX2OCT HOUR HSTACK IMABS IMAGINARY IMARGUMENT
     IMCONJUGATE IMCOS IMCOSH IMCOT IMEXP IMLN IMLOG10 IMLOG2 IMPRODUCT IMREAL
     IMSEC IMSECH IMSIN IMSINH IMSQRT IMSUM IMTAN INT IRR ISO.CEILING
     ISOWEEKNUM KURT LCM LEFTB LENB LINEST LOGEST LOWER MDETERM MINUTE
     MINVERSE MODEMULT MODESNGL MONTH MULTINOMIAL MUNIT NORM.S.INV NORMSDIST
     NORMSINV NUMBERVALUE OCT2BIN OCT2DEC OCT2HEX OR PHI PHONETIC RIGHTB ROMAN
     SECOND SKEW SKEW.P SKEWP SORT SUMPRODUCT TIMEVALUE TOCOL TOROW TREND
     TRIMRANGE UNICHAR UNICODE UNIQUE VALUE VALUETOTEXT VARS VSTACK WEEKDAY
     WEEKNUM XOR YEAR`,
  2: `ATAN2 AVERAGEIF CEILING CHIDIST CHIINV CHISQ.DIST.RT CHISQ.INV
     CHISQ.INV.RT CHISQ.TEST CHITEST CHOOSECOLS CHOOSEROWS CORREL COUNTIF
     COUNTIFS DAYS DAYS360 DOLLARDE DOLLARFR DROP EDATE EOMONTH EXPAND F.TEST
     FILTER FINDB FLOOR FORECAST.ETS.SEASONALITY FREQUENCY FTEST IMDIV IMSUB
     INDEX INTERCEPT LARGE MMULT MOD MROUND NETWORKDAYS NETWORKDAYS.INTL
     NETWORKDAYSINTL NORM.S.DIST NPV PERCENTILE PERCENTILE.EXC PERCENTILE.INC
     PERCENTOF PERCENTRANK QUARTILE QUARTILE.EXC QUARTILE.INC QUOTIENT RANK
     RANK.AVG RANK.EQ REGEXEXTRACT REGEXTEST ROUND ROUNDDOWN ROUNDUP SEARCH
     SEARCHB SMALL SORTBY SUBTOTAL SUMIF T.DIST.2T T.DIST.RT T.INV T.INV.2T
     TAKE TEXTAFTER TEXTBEFORE TEXTSPLIT TINV WORKDAY WORKDAY.INTL WRAPCOLS
     WRAPROWS XIRR XMATCH YEARFRAC Z.TEST ZTEST`,
  3: `AGGREGATE AVERAGEIFS BETA.INV BETADIST BETAINV BINOM.DIST.RANGE
     BINOM.INV CHISQ.DIST CONFIDENCE CONFIDENCE.NORM CONFIDENCE.T CONVERT
     COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD CRITBINOM DATE
     DATEDIF DAVERAGE DCOUNT DCOUNTA DGET DMAX DMIN DPRODUCT DSTDEV DSTDEVP
     DSUM DVAR DVARP EUROCONVERT EXPON.DIST EXPONDIST F.DIST.RT F.INV F.INV.RT
     FDIST FINV FORECAST FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.STAT
     FORECAST.LINEAR GAMMA.INV GAMMAINV LOGINV LOGNORM.INV LOGNORMDIST
     LOGNORMINV MAXIFS MID MIDB MINIFS NEGBINOMDIST NORM.INV NORMINV NPER
     POISSON POISSON.DIST POISSONDIST RATE REGEXREPLACE SLN SUMIFS T.DIST
     TBILLEQ TBILLPRICE TBILLYIELD TDIST TEXTJOIN TIME XLOOKUP XNPV`,
  4: `ACCRINTM BETA.DIST BINOM.DIST BINOMDIST DB DDB DISC F.DIST GAMMA.DIST GAMMADIST
     HYPGEOMDIST INTRATE ISPMT LOGNORM.DIST NEGBINOM.DIST NORM.DIST NORMDIST
     PRICEDISC RECEIVED REPLACE REPLACEB SERIESSUM T.TEST TTEST WEIBULL
     WEIBULL.DIST WEIBULLDIST YIELDDISC`,
  5: `DURATION HYPGEOM.DIST MDURATION PRICEMAT VDB YIELDMAT`,
  6: `ACCRINT AMORDEGRC AMORLINC CUMIPMT CUMPRINC PRICE YIELD`,
  7: `ODDLPRICE ODDLYIELD`,
  8: `ODDFPRICE ODDFYIELD`,
});

// Functions that take 30 arguments and more have no entry, and neither have
// ROW and COLUMN, whose second argument here picks one line.
const MAXIMUM_ARGUMENTS = numbersOf({
  0: `FALSE NA NOW PI RAND TODAY TRUE`,
  1: `ABS ACOS ACOSH ACOT ACOTH ARABIC AREAS ASC ASIN ASINH ATAN ATANH
     BAHTTEXT BIN2DEC CHAR CLEAN CODE COLUMNS COS COSH COT COTH
     COUNTBLANK CSC CSCH DATEVALUE DAY DBCS DEGREES ENCODEURL ERF.PRECISE
     ERFC ERFC.PRECISE ERROR.TYPE EVEN EXP FACT FACTDOUBLE FISHER FISHERINV
     GAMMA GAMMALN GAMMALN.PRECISE GAUSS HEX2DEC HOUR IMABS IMAGINARY
     IMARGUMENT IMCONJUGATE IMCOS IMCOSH IMCOT IMCSC IMCSCH IMEXP IMLN
     IMLOG10 IMLOG2 IMREAL IMSEC IMSECH IMSIN IMSINH IMSQRT IMTAN INFO INT
     ISBLANK ISERR ISERROR ISEVEN ISLOGICAL ISNA ISNONTEXT ISNUMBER ISODD
     ISOWEEKNUM ISREF ISTEXT LEN LENB LN LOG10 LOWER MDETERM MINUTE MINVERSE
     MONTH MUNIT N NORM.S.INV NORMSDIST NORMSINV NOT OCT2DEC ODD PHI PHONETIC
     PROPER RADIANS ROWS SEC SECH SECOND SIGN SIN SINH SQRT SQRTPI T TAN
     TANH TIMEVALUE TRANSPOSE TRIM TYPE UNICHAR UNICODE UPPER VALUE YEAR`,
  2: `ARRAYTOTEXT ATAN2 BESSELI BESSELJ BESSELK BESSELY BIN2HEX BIN2OCT BITAND
     BITLSHIFT BITOR BITRSHIFT BITXOR BYCOL BYROW CEILING CEILING.PRECISE
     CHIDIST CHIINV CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST CHITEST
     COMBIN COMBINA CORREL COUNTIF COVAR COVARIANCE.P COVARIANCE.S DAYS
     DEC2BIN DEC2HEX DEC2OCT DECIMAL DELTA DOLLAR DOLLARDE DOLLARFR EDATE
     EFFECT EOMONTH ERF EXACT F.TEST FLOOR FLOOR.PRECISE FREQUENCY FTEST
     FVSCHEDULE GESTEP HEX2BIN HEX2OCT IFERROR IFNA IMDIV IMPOWER IMSUB
     INDIRECT INTERCEPT IRR ISO.CEILING LARGE LEFT LEFTB LOG MMULT MOD
     MROUND NOMINAL NORM.S.DIST OCT2BIN OCT2HEX PEARSON PERCENTILE
     PERCENTILE.EXC PERCENTILE.INC PERCENTOF PERMUT PERMUTATIONA POWER
     QUARTILE QUARTILE.EXC QUARTILE.INC QUOTIENT RANDBETWEEN REPT RIGHT
     RIGHTB ROMAN ROUND ROUNDDOWN ROUNDUP RSQ SLOPE SMALL STEYX SUMX2MY2
     SUMX2PY2 SUMXMY2 T.DIST.2T T.DIST.RT T.INV T.INV.2T TEXT TINV TRIMMEAN
     TRUNC VALUETOTEXT WEEKDAY WEEKNUM`,
  3: `AVERAGEIF BASE BINOM.INV CEILING.MATH CHISQ.DIST COMPLEX CONFIDENCE
     CONFIDENCE.NORM CONFIDENCE.T CONVERT CRITBINOM DATE DATEDIF DAVERAGE
     DAYS360 DCOUNT DCOUNTA DGET DMAX DMIN DPRODUCT DROP DSTDEV DSTDEVP DSUM
     DVAR DVARP EXPON.DIST EXPONDIST F.DIST.RT F.INV F.INV.RT FDIST FILTER
     FIND FINDB FINV FIXED FLOOR.MATH FORECAST FORECAST.LINEAR GAMMA.INV
     GAMMAINV IF LOGINV LOGNORM.INV LOGNORMDIST LOOKUP MAKEARRAY MATCH MID
     MIDB MIRR NEGBINOMDIST NETWORKDAYS NORM.INV NORMINV NUMBERVALUE
     PDURATION PERCENTRANK PERCENTRANK.EXC PERCENTRANK.INC POISSON
     POISSON.DIST RANK RANK.AVG RANK.EQ REDUCE REGEXTEST RRI SCAN SEARCH
     SEARCHB SLN STANDARDIZE SUMIF T.DIST TAKE TBILLEQ TBILLPRICE TBILLYIELD
     TDIST TIME TOCOL TOROW TRIMRANGE UNIQUE WORKDAY WRAPCOLS WRAPROWS XIRR XNPV
     YEARFRAC Z.TEST ZTEST`,
  4: `BINOM.DIST BINOM.DIST.RANGE BINOMDIST COUPDAYBS COUPDAYS COUPDAYSNC
     COUPNCD COUPNUM COUPPCD EXPAND F.DIST FORECAST.ETS.SEASONALITY
     GAMMA.DIST GAMMADIST GROWTH HLOOKUP HYPGEOMDIST INDEX ISPMT LINEST
     LOGEST LOGNORM.DIST NEGBINOM.DIST NETWORKDAYS.INTL NORM.DIST NORMDIST
     PROB REGEXEXTRACT REPLACE REPLACEB SEQUENCE SERIESSUM SORT SUBSTITUTE
     SYD T.TEST TREND TTEST VLOOKUP WEIBULL WEIBULL.DIST WORKDAY.INTL XMATCH`,
  5: `ACCRINTM BETA.INV BETADIST BETAINV DB DDB DISC FV HYPGEOM.DIST IMAGE
     INTRATE NPER OFFSET PMT PRICEDISC PV RANDARRAY RECEIVED REGEXREPLACE
     YIELDDISC`,
  6: `BETA.DIST CUMIPMT CUMPRINC DURATION FORECAST.ETS FORECAST.ETS.STAT IPMT
     MDURATION PPMT PRICEMAT RATE TEXTAFTER TEXTBEFORE TEXTSPLIT XLOOKUP
     YIELDMAT`,
  7: `AMORDEGRC AMORLINC FORECAST.ETS.CONFINT PRICE VDB YIELD`,
  8: `ACCRINT GROUPBY ODDLPRICE ODDLYIELD`,
  9: `ODDFPRICE ODDFYIELD`,
  11: `PIVOTBY`,
});

/**
 * @param {String} key Upper-case function name.
 * @returns {Number} 0 when the function itself answers a call without
 *   arguments (SUM() = 0, AVERAGE() = #DIV/0!).
 */
export function requiredArguments(key) {
  return REQUIRED_ARGUMENTS.get(key) ?? 0;
}

/**
 * @param {String} key Upper-case function name.
 * @returns {Number} Excel refuses to enter a call with more arguments; here
 *   it is #VALUE!.
 */
export function maximumArguments(key) {
  return MAXIMUM_ARGUMENTS.get(canonical(key)) ?? Infinity;
}
