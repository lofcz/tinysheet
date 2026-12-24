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
 * - `requiredArguments(key)`: how many arguments a call needs. Excel refuses
 *   to enter a formula with fewer; here it is #VALUE!.
 */
import LEGACY_FUNCTION_NAMES from "../functions/legacy";

const ALL = true;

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
  `SUM AVERAGE AVERAGEA COUNT COUNTA COUNTBLANK MAX MAXA MIN MINA PRODUCT
   SUMSQ MEDIAN MODE MODE.SNGL MODE.MULT MODESNGL MODEMULT STDEV STDEV.S
   STDEV.P STDEVS STDEVP STDEVA STDEVPA VAR VAR.S VAR.P VARS VARP VARA VARPA
   AVEDEV DEVSQ GEOMEAN HARMEAN KURT SKEW SKEW.P SKEWP GCD LCM IMSUM
   IMPRODUCT AND OR XOR CONCAT MULTINOMIAL SUMPRODUCT SUMX2MY2 SUMX2PY2
   SUMXMY2 CORREL COVAR COVARIANCE.P COVARIANCE.S COVARIANCEP COVARIANCES
   PEARSON RSQ SLOPE INTERCEPT STEYX MMULT MDETERM MINVERSE MUNIT TRANSPOSE
   FREQUENCY LINEST LOGEST TREND GROWTH PERCENTOF SUBTOTAL AGGREGATE
   GROUPBY PIVOTBY FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY
   FORECAST.ETS.STAT`,
  ALL
);

// Lookup, dynamic-array and self-lifting functions.
define(
  `XLOOKUP XMATCH MATCH VLOOKUP HLOOKUP LOOKUP INDEX FILTER SORT SORTBY
   UNIQUE SEQUENCE RANDARRAY TAKE DROP EXPAND TOCOL TOROW WRAPROWS WRAPCOLS
   CHOOSEROWS CHOOSECOLS HSTACK VSTACK TRIMRANGE ARRAYTOTEXT TEXTJOIN`,
  ALL
);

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
define("COUNTIF", list(0));
define("TEXTBEFORE TEXTAFTER", list(1));
define("TEXTSPLIT", list(1, 2, 5));
define("FORECAST FORECAST.LINEAR XNPV", list(1, 2));
define("SUMIF AVERAGEIF", list(0, 2));
define("SUMIFS AVERAGEIFS MAXIFS MINIFS", SUMIFS_LIKE);
define("COUNTIFS", COUNTIFS_LIKE);
define("NPV", from(1));
define("SERIESSUM", list(3));
define("NETWORKDAYS WORKDAY", list(2));
define("NETWORKDAYS.INTL NETWORKDAYSINTL WORKDAY.INTL WORKDAYINTL", list(3));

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

const SPREAD_UNION = new Set(
  names(
    `SUM AVERAGE AVERAGEA COUNT COUNTA COUNTBLANK MAX MAXA MIN MINA PRODUCT
     SUMSQ MEDIAN MODE MODE.SNGL MODE.MULT STDEV STDEV.S STDEV.P STDEVP
     STDEVA STDEVPA VAR VAR.S VAR.P VARP VARA VARPA AVEDEV DEVSQ GEOMEAN
     HARMEAN KURT SKEW SKEW.P AND OR XOR GCD LCM CONCAT SUBTOTAL`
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

/**
 * What a function receives for an argument written empty. The aggregates read
 * a 0 (AVERAGE(1,,3) = 4/3, MAX(,-5) = 0, COUNT(1,,2) = 3, AND(,TRUE) =
 * FALSE), ISBLANK a blank; the others get `undefined` and apply the default
 * of the parameter.
 *
 * @param {String} key Upper-case function name.
 * @returns {0|null|undefined}
 */
export function missingArgument(key) {
  if (key === "ISBLANK") {
    return null;
  }

  return MISSING_IS_ZERO.has(canonical(key)) ? 0 : void 0;
}

const FLATTEN_UNION = new Set(
  names(
    `LARGE SMALL RANK RANK.EQ RANK.AVG PERCENTILE PERCENTILE.INC
     PERCENTILE.EXC QUARTILE QUARTILE.INC QUARTILE.EXC PERCENTRANK
     PERCENTRANK.INC PERCENTRANK.EXC TRIMMEAN FREQUENCY AGGREGATE`
  )
);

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
const SPAN_STACK = { TOCOL: 0, TOROW: 0 };

/**
 * How a 3-D reference (`Jan:Mar!A1:B2`) reaches a parameter: "spread" as one
 * argument per sheet, "flatten" as a single row of all values, "stack" as one
 * array with the sheets below each other; null when the function takes none.
 *
 * @param {String} key Upper-case function name.
 * @param {Number} index
 * @returns {"spread"|"flatten"|"stack"|null}
 */
export function spanPolicy(key, index) {
  const name = canonical(key);

  if (SPAN_SPREAD.has(name) || index >= SPAN_SPREAD_FROM[name]) {
    return "spread";
  }
  if (SPAN_FLATTEN[name] === index) {
    return "flatten";
  }

  return SPAN_STACK[name] === index ? "stack" : null;
}

const WRAP_ALL = new Set(
  names(
    `SUM AVERAGE AVERAGEA COUNT MAX MAXA MIN MINA PRODUCT SUMSQ MEDIAN MODE
     MODE.SNGL MODE.MULT STDEV STDEV.S STDEV.P STDEVP STDEVA STDEVPA VAR
     VAR.S VAR.P VARP VARA VARPA`
  )
);

const WRAP_FROM = { SUBTOTAL: 1, NPV: 1, AGGREGATE: 2 };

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
  const start = WRAP_FROM[name];

  return start !== void 0 && index >= start;
}

const REQUIRED_ARGUMENTS = new Map(
  Object.entries({
    1: `AND ARABIC ARRAYTOTEXT ASC BAHTTEXT BIN2DEC BIN2HEX BIN2OCT CEILING.MATH
     CEILING.PRECISE CHAR CODE DATEVALUE DAY DBCS DEC2BIN DEC2HEX DEC2OCT DEVSQ
     DOLLAR ENCODEURL ERF ERF.PRECISE ERFC ERFC.PRECISE FACT FLOOR.MATH
     FLOOR.PRECISE GAMMA GAMMALN GAMMALN.PRECISE GAUSS GCD GEOMEAN GROWTH
     HARMEAN HEX2BIN HEX2DEC HEX2OCT HOUR HSTACK IMABS IMAGINARY IMARGUMENT
     IMCONJUGATE IMCOS IMCOSH IMCOT IMEXP IMLN IMLOG10 IMLOG2 IMPRODUCT IMREAL
     IMSEC IMSECH IMSIN IMSINH IMSQRT IMSUM IMTAN INT IRR ISO.CEILING
     ISOWEEKNUM JIS KURT LCM LEFTB LENB LINEST LOGEST LOWER MDETERM MINUTE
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
    3: `ACCRINTM AGGREGATE AVERAGEIFS BETA.INV BETADIST BETAINV BINOM.DIST.RANGE
     BINOM.INV CHISQ.DIST CONFIDENCE CONFIDENCE.NORM CONFIDENCE.T CONVERT
     COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD COUPNUM COUPPCD CRITBINOM DATE
     DATEDIF DAVERAGE DCOUNT DCOUNTA DGET DMAX DMIN DPRODUCT DSTDEV DSTDEVP
     DSUM DVAR DVARP EUROCONVERT EXPON.DIST EXPONDIST F.DIST.RT F.INV F.INV.RT
     FDIST FINV FORECAST FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.STAT
     FORECAST.LINEAR GAMMA.INV GAMMAINV LOGINV LOGNORM.INV LOGNORMDIST
     LOGNORMINV MAXIFS MID MIDB MINIFS NEGBINOMDIST NORM.INV NORMINV NPER
     POISSON POISSON.DIST POISSONDIST RATE REGEXREPLACE SLN SUMIFS T.DIST
     TBILLEQ TBILLPRICE TBILLYIELD TDIST TEXTJOIN TIME XLOOKUP XNPV`,
    4: `BETA.DIST BINOM.DIST BINOMDIST DB DDB DISC F.DIST GAMMA.DIST GAMMADIST
     HYPGEOMDIST INTRATE ISPMT LOGNORM.DIST NEGBINOM.DIST NORM.DIST NORMDIST
     PRICEDISC RECEIVED REPLACE REPLACEB SERIESSUM T.TEST TTEST WEIBULL
     WEIBULL.DIST WEIBULLDIST YIELDDISC`,
    5: `DURATION HYPGEOM.DIST MDURATION PRICEMAT VDB YIELDMAT`,
    6: `ACCRINT AMORDEGRC AMORLINC CUMIPMT CUMPRINC PRICE YIELD`,
    7: `ODDLPRICE ODDLYIELD`,
    8: `ODDFPRICE ODDFYIELD`,
  }).flatMap(([count, nameList]) =>
    names(nameList).map((name) => [name, Number(count)])
  )
);

/**
 * @param {String} key Upper-case function name.
 * @returns {Number} 0 when the function itself answers a call without
 *   arguments (SUM() = 0, AVERAGE() = #DIV/0!).
 */
export function requiredArguments(key) {
  return REQUIRED_ARGUMENTS.get(key) ?? 0;
}
