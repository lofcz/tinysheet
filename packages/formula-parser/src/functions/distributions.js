// Probability distributions with full double precision, in the tails and for
// large parameters. See ./index.js for the calling convention and
// ./special-functions.js for the numerics.
//
// Student's t, BETA.DIST and the tests built on them live in
// ./statistical.js.

import { ERROR_DIV_ZERO, ERROR_NOT_AVAILABLE, ERROR_NUM } from "../error";
import {
  collectNumbers,
  fail,
  optNumber,
  toBoolean,
  toNumber,
  withArity,
} from "./math-stats";
import {
  betaQuantile,
  betaTails,
  binomialDensity,
  gammaFunction,
  gammaQuantile,
  gammaTails,
  logGamma,
  normalCdf,
  normalDensity,
  normalQuantile,
  poissonDensity,
} from "./special-functions";

const MAX_DEGREES = 1e10;

function check(condition) {
  if (!condition) fail(ERROR_NUM);
}

const int = (v) => Math.trunc(toNumber(v));

function degrees(v) {
  const df = int(v);
  check(df >= 1 && df <= MAX_DEGREES);
  return df;
}

function finite(x) {
  check(Number.isFinite(x));
  return x;
}

/* -------------------------------------------------------------------------- */
/* Normal and lognormal                                                       */
/* -------------------------------------------------------------------------- */

function normDist(xArg, meanArg, sdArg, cumulative) {
  const x = toNumber(xArg);
  const mean = toNumber(meanArg);
  const sd = toNumber(sdArg);
  check(sd > 0);
  const z = (x - mean) / sd;
  return toBoolean(cumulative) ? normalCdf(z) : normalDensity(z) / sd;
}

function normInv(pArg, meanArg, sdArg) {
  const p = toNumber(pArg);
  const mean = toNumber(meanArg);
  const sd = toNumber(sdArg);
  check(p > 0 && p < 1 && sd > 0);
  return mean + sd * normalQuantile(p);
}

function normSDist(zArg, cumulative) {
  const z = toNumber(zArg);
  return toBoolean(cumulative) ? normalCdf(z) : normalDensity(z);
}

function lognormDist(xArg, meanArg, sdArg, cumulative) {
  const x = toNumber(xArg);
  const mean = toNumber(meanArg);
  const sd = toNumber(sdArg);
  check(x > 0 && sd > 0);
  const z = (Math.log(x) - mean) / sd;
  return toBoolean(cumulative) ? normalCdf(z) : normalDensity(z) / (x * sd);
}

function confidenceNorm(alphaArg, sdArg, sizeArg) {
  const alpha = toNumber(alphaArg);
  const sd = toNumber(sdArg);
  const size = int(sizeArg);
  check(alpha > 0 && alpha < 1 && sd > 0 && size >= 1);
  return (-normalQuantile(alpha / 2) * sd) / Math.sqrt(size);
}

function zTest(array, xArg, sigmaArg) {
  const values = collectNumbers([Array.isArray(array) ? array : [[array]]]);
  const n = values.length;
  if (!n) fail(ERROR_NOT_AVAILABLE);
  const x = toNumber(xArg);
  const mean = values.reduce((a, v) => a + v, 0) / n;
  let sigma = optNumber(sigmaArg, null);
  if (sigma === null) {
    if (n === 1) fail(ERROR_DIV_ZERO);
    sigma = Math.sqrt(
      values.reduce((a, v) => a + (v - mean) ** 2, 0) / (n - 1)
    );
  } else check(sigma >= 0);
  if (sigma === 0) fail(ERROR_DIV_ZERO);
  return normalCdf((x - mean) / (sigma / Math.sqrt(n)));
}

/* -------------------------------------------------------------------------- */
/* Gamma, chi-squared, exponential, Weibull                                   */
/* -------------------------------------------------------------------------- */

function gammaDensity(x, a, scale) {
  if (x === 0) {
    check(a >= 1);
    return a === 1 ? 1 / scale : 0;
  }
  const z = x / scale;
  return a < 1
    ? (poissonDensity(a, z) * a) / x
    : poissonDensity(a - 1, z) / scale;
}

function gammaDist(xArg, alphaArg, betaArg, cumulative) {
  const x = toNumber(xArg);
  const alpha = toNumber(alphaArg);
  const beta = toNumber(betaArg);
  check(x >= 0 && alpha > 0 && beta > 0);
  return toBoolean(cumulative)
    ? gammaTails(alpha, x / beta).lower
    : gammaDensity(x, alpha, beta);
}

function gammaInv(pArg, alphaArg, betaArg) {
  const p = toNumber(pArg);
  const alpha = toNumber(alphaArg);
  const beta = toNumber(betaArg);
  check(p >= 0 && p < 1 && alpha > 0 && beta > 0);
  return gammaQuantile(p, alpha, false) * beta;
}

function chisqDist(xArg, dfArg, cumulative) {
  const x = toNumber(xArg);
  const df = degrees(dfArg);
  check(x >= 0);
  return toBoolean(cumulative)
    ? gammaTails(df / 2, x / 2).lower
    : gammaDensity(x, df / 2, 2);
}

function chisqDistRt(xArg, dfArg) {
  const x = toNumber(xArg);
  const df = degrees(dfArg);
  check(x >= 0);
  return gammaTails(df / 2, x / 2).upper;
}

function chisqInv(pArg, dfArg) {
  const p = toNumber(pArg);
  check(p >= 0 && p < 1);
  return 2 * gammaQuantile(p, degrees(dfArg) / 2, false);
}

function chisqInvRt(pArg, dfArg) {
  const p = toNumber(pArg);
  check(p > 0 && p <= 1);
  return 2 * gammaQuantile(p, degrees(dfArg) / 2, true);
}

function exponDist(xArg, lambdaArg, cumulative) {
  const x = toNumber(xArg);
  const lambda = toNumber(lambdaArg);
  check(x >= 0 && lambda > 0);
  return toBoolean(cumulative)
    ? -Math.expm1(-lambda * x)
    : lambda * Math.exp(-lambda * x);
}

function weibullDist(xArg, alphaArg, betaArg, cumulative) {
  const x = toNumber(xArg);
  const alpha = toNumber(alphaArg);
  const beta = toNumber(betaArg);
  check(x >= 0 && alpha > 0 && beta > 0);
  const power = (x / beta) ** alpha;
  return toBoolean(cumulative)
    ? -Math.expm1(-power)
    : finite((alpha / beta) * (x / beta) ** (alpha - 1) * Math.exp(-power));
}

/* -------------------------------------------------------------------------- */
/* Beta and F                                                                 */
/* -------------------------------------------------------------------------- */

/** Density of the beta distribution on [0, 1]; y = 1 - x. */
export function betaDensity(x, y, a, b) {
  if ((x === 0 && a < 1) || (y === 0 && b < 1)) return Infinity;
  if (a < 1 && b < 1) {
    return (binomialDensity(a, a + b, x, y) * a * b) / ((a + b) * x * y);
  }
  if (a < 1) return (a / x) * binomialDensity(a, a + b - 1, x, y);
  if (b < 1) return (b / y) * binomialDensity(a - 1, a - 1 + b, x, y);
  return (a + b - 1) * binomialDensity(a - 1, a + b - 2, x, y);
}

function betaInv(pArg, alphaArg, betaArg, lower, upper) {
  const p = toNumber(pArg);
  const alpha = toNumber(alphaArg);
  const beta = toNumber(betaArg);
  const a = optNumber(lower, 0);
  const b = optNumber(upper, 1);
  check(p > 0 && p <= 1 && alpha > 0 && beta > 0 && a < b);
  const { x, y } = betaQuantile(p, alpha, beta, false);
  return x < 0.5 ? a + x * (b - a) : b - y * (b - a);
}

function fTails(x, d1, d2) {
  const scaled = d1 * x;
  return betaTails(scaled / (d2 + scaled), d2 / (d2 + scaled), d1 / 2, d2 / 2);
}

function fDist(xArg, d1Arg, d2Arg, cumulative) {
  const x = toNumber(xArg);
  const d1 = degrees(d1Arg);
  const d2 = degrees(d2Arg);
  check(x >= 0);
  if (toBoolean(cumulative)) return fTails(x, d1, d2).lower;
  const total = d2 + d1 * x;
  const density = betaDensity((d1 * x) / total, d2 / total, d1 / 2, d2 / 2);
  return finite((density * d1 * d2) / total / total);
}

function fDistRt(xArg, d1Arg, d2Arg) {
  const x = toNumber(xArg);
  const d1 = degrees(d1Arg);
  const d2 = degrees(d2Arg);
  check(x >= 0);
  return fTails(x, d1, d2).upper;
}

function fQuantile(p, d1, d2, upper) {
  const { x, y } = betaQuantile(p, d1 / 2, d2 / 2, upper);
  return finite((d2 * x) / (d1 * y));
}

function fInv(pArg, d1Arg, d2Arg) {
  const p = toNumber(pArg);
  check(p >= 0 && p <= 1);
  return fQuantile(p, degrees(d1Arg), degrees(d2Arg), false);
}

function fInvRt(pArg, d1Arg, d2Arg) {
  const p = toNumber(pArg);
  check(p > 0 && p <= 1);
  return fQuantile(p, degrees(d1Arg), degrees(d2Arg), true);
}

/* -------------------------------------------------------------------------- */
/* Discrete distributions                                                     */
/* -------------------------------------------------------------------------- */

/** P(X <= k) and P(X > k) of a binomial distribution. */
function binomialTails(k, n, p) {
  if (k < 0) return { lower: 0, upper: 1 };
  if (k >= n) return { lower: 1, upper: 0 };
  return betaTails(1 - p, p, n - k, k + 1);
}

function binomDist(kArg, nArg, pArg, cumulative) {
  const k = int(kArg);
  const n = int(nArg);
  const p = toNumber(pArg);
  check(k >= 0 && k <= n && p >= 0 && p <= 1);
  return toBoolean(cumulative)
    ? binomialTails(k, n, p).lower
    : binomialDensity(k, n, p, 1 - p);
}

function binomDistRange(nArg, pArg, fromArg, toArg) {
  const n = int(nArg);
  const p = toNumber(pArg);
  const from = int(fromArg);
  const to = Math.trunc(optNumber(toArg, from));
  check(p >= 0 && p <= 1 && from >= 0 && from <= to && to <= n);
  if (to - from < 1000) {
    let sum = 0;
    for (let k = from; k <= to; k++) sum += binomialDensity(k, n, p, 1 - p);
    return Math.min(1, sum);
  }
  const below = binomialTails(from - 1, n, p);
  const upTo = binomialTails(to, n, p);
  return from > n * p ? below.upper - upTo.upper : upTo.lower - below.lower;
}

function binomInv(nArg, pArg, alphaArg) {
  const n = int(nArg);
  const p = toNumber(pArg);
  const alpha = toNumber(alphaArg);
  check(n >= 0 && p >= 0 && p <= 1 && alpha >= 0 && alpha <= 1);
  // A probability that equals alpha in exact arithmetic may be one rounding
  // step below it.
  const target = alpha * (1 - 1e-14);
  let lo = 0;
  let hi = n;
  while (lo < hi) {
    const mid = Math.floor((lo + hi) / 2);
    if (binomialTails(mid, n, p).lower >= target) hi = mid;
    else lo = mid + 1;
  }
  return lo;
}

function negbinomDist(failuresArg, successesArg, pArg, cumulative) {
  const f = int(failuresArg);
  const s = int(successesArg);
  const p = toNumber(pArg);
  check(f >= 0 && s >= 1 && p >= 0 && p <= 1);
  return toBoolean(cumulative)
    ? betaTails(p, 1 - p, s, f + 1).lower
    : (s / (s + f)) * binomialDensity(s, s + f, p, 1 - p);
}

function hypergeomDensity(k, n, successes, population) {
  const others = population - successes;
  if (k < 0 || k > successes || n - k < 0 || n - k > others) return 0;
  if (n === 0) return k === 0 ? 1 : 0;
  const p = n / population;
  const q = (population - n) / population;
  return (
    (binomialDensity(k, successes, p, q) *
      binomialDensity(n - k, others, p, q)) /
    binomialDensity(n, population, p, q)
  );
}

/** Sum of the densities at k, k-1, ... (the tail away from the mean). */
function hypergeomLower(k, n, successes, population) {
  let term = hypergeomDensity(k, n, successes, population);
  let sum = term;
  for (let i = k; i > 0 && term > sum * 1e-17; i--) {
    term *=
      ((i / (n - i + 1)) * (population - successes - n + i)) /
      (successes - i + 1);
    sum += term;
  }
  return sum;
}

function hypergeomDist(kArg, nArg, successesArg, populationArg, cumulative) {
  const k = int(kArg);
  const n = int(nArg);
  const successes = int(successesArg);
  const population = int(populationArg);
  check(
    population > 0 &&
      n > 0 &&
      n <= population &&
      successes > 0 &&
      successes <= population &&
      k >= Math.max(0, n - population + successes) &&
      k <= Math.min(n, successes)
  );
  if (!toBoolean(cumulative)) {
    return hypergeomDensity(k, n, successes, population);
  }
  if (k * population <= n * successes) {
    return hypergeomLower(k, n, successes, population);
  }
  // P(X > k), counted by the members that are not successes.
  const above =
    k === Math.min(n, successes)
      ? 0
      : hypergeomLower(n - k - 1, n, population - successes, population);
  return 1 - above;
}

function poissonDist(kArg, meanArg, cumulative) {
  const k = int(kArg);
  const mean = toNumber(meanArg);
  check(k >= 0 && mean >= 0);
  return toBoolean(cumulative)
    ? gammaTails(k + 1, mean).upper
    : poissonDensity(k, mean);
}

/* -------------------------------------------------------------------------- */
/* Gamma function                                                             */
/* -------------------------------------------------------------------------- */

function gammaln(xArg) {
  const x = toNumber(xArg);
  check(x > 0);
  return logGamma(x);
}

const FUNCTIONS = withArity(
  {
    "NORM.DIST": normDist,
    "NORM.INV": normInv,
    "NORM.S.DIST": normSDist,
    "NORM.S.INV": (p) => normInv(p, 0, 1),
    GAUSS: (z) => normalCdf(toNumber(z)) - 0.5,
    PHI: (x) => normalDensity(toNumber(x)),
    "LOGNORM.DIST": lognormDist,
    "LOGNORM.INV": (p, mean, sd) => finite(Math.exp(normInv(p, mean, sd))),
    "CONFIDENCE.NORM": confidenceNorm,
    "Z.TEST": zTest,
    "GAMMA.DIST": gammaDist,
    "GAMMA.INV": gammaInv,
    "CHISQ.DIST": chisqDist,
    "CHISQ.DIST.RT": chisqDistRt,
    "CHISQ.INV": chisqInv,
    "CHISQ.INV.RT": chisqInvRt,
    "EXPON.DIST": exponDist,
    "WEIBULL.DIST": weibullDist,
    "BETA.INV": betaInv,
    "F.DIST": fDist,
    "F.DIST.RT": fDistRt,
    "F.INV": fInv,
    "F.INV.RT": fInvRt,
    "BINOM.DIST": binomDist,
    "BINOM.DIST.RANGE": binomDistRange,
    "BINOM.INV": binomInv,
    "NEGBINOM.DIST": negbinomDist,
    "HYPGEOM.DIST": hypergeomDist,
    "POISSON.DIST": poissonDist,
    GAMMA: (x) => finite(gammaFunction(toNumber(x))),
    GAMMALN: gammaln,
    "GAMMALN.PRECISE": gammaln,
  },
  {
    "NORM.DIST": 4,
    "NORM.INV": 3,
    "NORM.S.DIST": 2,
    "NORM.S.INV": 1,
    GAUSS: 1,
    PHI: 1,
    "LOGNORM.DIST": 4,
    "LOGNORM.INV": 3,
    "CONFIDENCE.NORM": 3,
    "Z.TEST": 2,
    "GAMMA.DIST": 4,
    "GAMMA.INV": 3,
    "CHISQ.DIST": 3,
    "CHISQ.DIST.RT": 2,
    "CHISQ.INV": 2,
    "CHISQ.INV.RT": 2,
    "EXPON.DIST": 3,
    "WEIBULL.DIST": 4,
    "BETA.INV": 3,
    "F.DIST": 4,
    "F.DIST.RT": 3,
    "F.INV": 3,
    "F.INV.RT": 3,
    "BINOM.DIST": 4,
    "BINOM.DIST.RANGE": 3,
    "BINOM.INV": 3,
    "NEGBINOM.DIST": 4,
    "HYPGEOM.DIST": 5,
    "POISSON.DIST": 3,
    GAMMA: 1,
    GAMMALN: 1,
    "GAMMALN.PRECISE": 1,
  }
);

export default {
  ...FUNCTIONS,
  NORMDIST: FUNCTIONS["NORM.DIST"],
  NORMINV: FUNCTIONS["NORM.INV"],
  NORMSINV: FUNCTIONS["NORM.S.INV"],
  LOGINV: FUNCTIONS["LOGNORM.INV"],
  ZTEST: FUNCTIONS["Z.TEST"],
  GAMMADIST: FUNCTIONS["GAMMA.DIST"],
  GAMMAINV: FUNCTIONS["GAMMA.INV"],
  EXPONDIST: FUNCTIONS["EXPON.DIST"],
  BETAINV: FUNCTIONS["BETA.INV"],
  BINOMDIST: FUNCTIONS["BINOM.DIST"],
  CRITBINOM: FUNCTIONS["BINOM.INV"],
  ...withArity(
    {
      // Excel's own form is the density; `cumulative` is accepted as well.
      NEGBINOMDIST: (f, s, p, cumulative = false) =>
        negbinomDist(f, s, p, cumulative),
      HYPGEOMDIST: (k, n, successes, population, cumulative = false) =>
        hypergeomDist(k, n, successes, population, cumulative),
    },
    { NEGBINOMDIST: 3, HYPGEOMDIST: 4 }
  ),
};
