// Financial functions missing from phase 1: VDB, AMORLINC, AMORDEGRC,
// ODDFPRICE, ODDFYIELD, ODDLPRICE, ODDLYIELD.
// See ./index.js for the calling convention.
//
// VDB follows the published algorithm (the one LibreOffice documents as
// Excel-compatible). The odd-period bond functions implement Microsoft's
// quasi-coupon formulas: the odd period is split into quasi-coupon periods
// (NC), each contributing DCi/NLi to the odd coupon and Ai/NLi to the accrued
// interest; ODDFYIELD solves ODDFPRICE for the yield numerically. Where the
// documentation is silent or differs from Excel 16 (AMORDEGRC's periods, the
// day counts of the odd periods), the results of Excel are followed.

import { ERROR_NOT_AVAILABLE, ERROR_NUM, ERROR_VALUE } from "../error";
import {
  MAX_SERIAL,
  clean15,
  daysInMonth,
  fail,
  optNumber,
  scalar,
  serialFromYMD,
  toBoolean,
  toNumber,
  ymdFromSerial,
} from "./math-stats";
import { functionByName } from "./eta";

/**
 * Argument of the functions Excel took over from the Analysis ToolPak: a
 * logical value or an empty text is no number.
 */
function strictNumber(v) {
  const x = scalar(v);
  if (typeof x === "boolean" || x === "") fail(ERROR_VALUE);
  return toNumber(x);
}

/** An argument of such a function that is written but left empty is #N/A. */
function withRequired(fn, count) {
  return (...args) => {
    if (args.length < count) fail(ERROR_VALUE);
    for (let i = 0; i < count; i++) {
      if (args[i] === undefined) fail(ERROR_NOT_AVAILABLE);
    }
    return fn(...args);
  };
}

function required(...values) {
  values.forEach((v) => {
    if (v === undefined) fail(ERROR_VALUE);
  });
}

function day(v) {
  const n = Math.floor(strictNumber(v));
  if (n < 0 || n > MAX_SERIAL) fail(ERROR_NUM);
  return n;
}

function basisArg(v) {
  const b = v === undefined ? 0 : Math.floor(strictNumber(v));
  if (b < 0 || b > 4) fail(ERROR_NUM);
  return b;
}

function frequencyArg(v) {
  const f = Math.trunc(strictNumber(v));
  if (![1, 2, 4].includes(f)) fail(ERROR_NUM);
  return f;
}

/* -------------------------------------------------------------------------- */
/* VDB                                                                        */
/* -------------------------------------------------------------------------- */

function ddbPeriod(cost, salvage, life, period, factor) {
  let rate = factor / life;
  let oldValue;
  if (rate >= 1) {
    rate = 1;
    oldValue = period === 1 ? cost : 0;
  } else {
    oldValue = cost * (1 - rate) ** (period - 1);
  }
  const newValue = cost * (1 - rate) ** period;
  const ddb = newValue < salvage ? oldValue - salvage : oldValue - newValue;
  return ddb < 0 ? 0 : ddb;
}

// VDB adds up period by period; a longer life is not evaluated.
const MAX_PERIODS = 1000000;

// Depreciation over [0, period] switching to straight line when larger.
function interVdb(cost, salvage, life, life1, period, factor) {
  let vdb = 0;
  const intEnd = Math.ceil(period);
  let remaining = cost - salvage;
  let nowSln = false;
  let sln = 0;
  for (let i = 1; i <= intEnd; i++) {
    let term;
    if (!nowSln) {
      const ddb = ddbPeriod(cost, salvage, life, i, factor);
      sln = remaining / (life1 - (i - 1));
      if (sln > ddb) {
        term = sln;
        nowSln = true;
      } else {
        term = ddb;
        remaining -= ddb;
      }
    } else {
      term = sln;
    }
    if (i === intEnd) term *= period + 1 - intEnd;
    vdb += term;
  }
  return vdb;
}

function near(a, b) {
  return Math.abs(a - b) < 1e-12 * Math.max(1, Math.abs(a));
}

function VDB(
  costArg,
  salvageArg,
  lifeArg,
  startArg,
  endArg,
  factorArg,
  noSwitchArg
) {
  required(costArg, salvageArg, lifeArg, startArg, endArg);
  let cost = toNumber(costArg);
  const salvage = toNumber(salvageArg);
  const life = toNumber(lifeArg);
  const start = toNumber(startArg);
  const end = toNumber(endArg);
  const factor = optNumber(factorArg, 2);
  const noSwitch =
    noSwitchArg === undefined || noSwitchArg === null
      ? false
      : toBoolean(noSwitchArg);
  if (
    start < 0 ||
    end < start ||
    end > life ||
    cost < 0 ||
    salvage < 0 ||
    factor <= 0 ||
    life <= 0 ||
    end > MAX_PERIODS
  ) {
    fail(ERROR_NUM);
  }
  const intStart = Math.floor(start);
  const intEnd = Math.ceil(end);
  if (noSwitch) {
    let vdb = 0;
    for (let i = intStart + 1; i <= intEnd; i++) {
      let term = ddbPeriod(cost, salvage, life, i, factor);
      if (i === intStart + 1) term *= Math.min(end, intStart + 1) - start;
      else if (i === intEnd) term *= end + 1 - intEnd;
      vdb += term;
    }
    return vdb;
  }
  let part = 0;
  if (!near(start, intStart)) {
    const value = cost - interVdb(cost, salvage, life, life, intStart, factor);
    part +=
      (start - intStart) *
      interVdb(value, salvage, life, life - intStart, 1, factor);
  }
  if (!near(end, intEnd)) {
    const tempStart = intEnd - 1;
    const value = cost - interVdb(cost, salvage, life, life, tempStart, factor);
    part +=
      (intEnd - end) *
      interVdb(
        value,
        salvage,
        life,
        life - tempStart,
        intEnd - tempStart,
        factor
      );
  }
  cost -= interVdb(cost, salvage, life, life, intStart, factor);
  return (
    interVdb(cost, salvage, life, life - intStart, intEnd - intStart, factor) -
    part
  );
}

/* -------------------------------------------------------------------------- */
/* DB                                                                         */
/* -------------------------------------------------------------------------- */

// Fixed-declining balance with Excel's 3-decimal rate and partial first and
// last (life + 1) years.
function DB(costArg, salvageArg, lifeArg, periodArg, monthArg) {
  required(costArg, salvageArg, lifeArg, periodArg);
  const cost = toNumber(costArg);
  const salvage = toNumber(salvageArg);
  const life = toNumber(lifeArg);
  const period = Math.trunc(toNumber(periodArg));
  const month = Math.trunc(optNumber(monthArg, 12));
  if (
    cost < 0 ||
    salvage < 0 ||
    life <= 0 ||
    period < 1 ||
    month < 1 ||
    month > 12 ||
    period > life + (month === 12 ? 0 : 1)
  ) {
    fail(ERROR_NUM);
  }
  if (cost === 0) return 0;
  const rate = Math.round((1 - (salvage / cost) ** (1 / life)) * 1000) / 1000;
  const first = cost * rate * (month / 12);
  if (period === 1) return first;
  const depreciation = (cost - first) * (1 - rate) ** (period - 2) * rate;
  return period === Math.floor(life) + 1
    ? (depreciation * (12 - month)) / 12
    : depreciation;
}

/* -------------------------------------------------------------------------- */
/* AMORLINC / AMORDEGRC                                                       */
/* -------------------------------------------------------------------------- */

function amorArgs(cost, purchased, firstPeriod, salvage, period, rate, basis) {
  const args = {
    cost: strictNumber(cost),
    purchased: day(purchased),
    first: day(firstPeriod),
    salvage: strictNumber(salvage),
    period: strictNumber(period),
    rate: strictNumber(rate),
    basis: basisArg(basis),
  };
  if (
    args.cost <= 0 ||
    args.salvage < 0 ||
    args.salvage > args.cost ||
    args.period < 0 ||
    args.rate <= 0 ||
    args.basis === 2 ||
    args.purchased > args.first
  ) {
    fail(ERROR_NUM);
  }
  // Bought on 29 February, an asset is counted from the 28th.
  const [, month, dayOfMonth] = ymdFromSerial(args.purchased);
  const leapDay = args.basis % 2 === 1 && month === 2 && dayOfMonth === 29;
  // Bought on the last day of the first period, it is charged a whole period.
  args.yearFrac =
    functionByName("YEARFRAC")(
      args.purchased - (leapDay ? 1 : 0),
      args.first,
      args.basis
    ) || 1;
  return args;
}

/** First-period charge: at most what there is to depreciate. */
function firstCharge({ cost, salvage, yearFrac }, rate) {
  const charge = yearFrac * rate * cost;
  return Math.min(
    Number.isFinite(charge) ? charge : rate * cost,
    cost - salvage
  );
}

function AMORLINC(...params) {
  const args = amorArgs(...params);
  const { cost, salvage, period, rate } = args;
  const oneRate = cost * rate;
  const firstRate = firstCharge(args, rate);
  const left = cost - salvage - firstRate;
  const fullPeriods = Math.floor(left / oneRate);
  if (period === 0) return firstRate;
  if (period <= fullPeriods) return oneRate;
  if (period === fullPeriods + 1) return left - oneRate * fullPeriods;
  return 0;
}

/** Rounded to a whole number after cleaning to 15 digits, as Excel does. */
function roundHalfUp(x) {
  const clean = Math.abs(clean15(x));
  return Math.sign(x) * (clean < 1e15 ? Math.floor(clean + 0.5) : clean);
}

function AMORDEGRC(...params) {
  const args = amorArgs(...params);
  const { cost, salvage, period } = args;
  const life = clean15(1 / args.rate);
  if (life <= 2) fail(ERROR_NUM);
  let coefficient = 2.5;
  if (life <= 4) coefficient = 1.5;
  else if (life <= 6) coefficient = 2;
  const rate = args.rate * coefficient;
  let charge = roundHalfUp(firstCharge(args, rate));
  if (period === 0) return charge;
  // The rate grows to 50% in the last but one period and 100% in the last.
  const last = Math.ceil(life) - 1;
  const wanted = Math.trunc(period);
  if (wanted < 1 || wanted > last) return 0;
  let book = cost - charge;
  for (let n = 1; n <= wanted; n++) {
    if (book < salvage || charge === 0) return 0;
    if (n < last) {
      charge = roundHalfUp(book * (n === last - 1 ? 0.5 : rate));
      book -= charge;
    }
  }
  return charge;
}

/* -------------------------------------------------------------------------- */
/* Odd-period bonds                                                           */
/* -------------------------------------------------------------------------- */

function isLastOfFeb(serial) {
  const [y, m, d] = ymdFromSerial(serial);
  return m === 2 && d === daysInMonth(y, 2);
}

/** Days between two serials under a day-count basis. */
function dayCount(start, end, basis) {
  if (basis !== 0 && basis !== 4) return end - start;
  const [y1, m1, day1] = ymdFromSerial(start);
  const [y2, m2, day2] = ymdFromSerial(end);
  let d1 = day1;
  let d2 = day2;
  if (basis === 0) {
    if (isLastOfFeb(start) && isLastOfFeb(end)) d2 = 30;
    if (isLastOfFeb(start)) d1 = 30;
    if (d2 === 31 && d1 >= 30) d2 = 30;
    if (d1 === 31) d1 = 30;
  } else {
    d1 = Math.min(d1, 30);
    d2 = Math.min(d2, 30);
  }
  return (y2 - y1) * 360 + (m2 - m1) * 30 + (d2 - d1);
}

function isEndOfMonth(serial) {
  const [y, m, d] = ymdFromSerial(serial);
  return d === daysInMonth(y, m);
}

/**
 * Date `k` periods of 12/f months from `anchor`; with `endOfMonth` the last
 * day of its month.
 */
function couponDate(anchor, f, k, endOfMonth) {
  const [y, m, d] = ymdFromSerial(anchor);
  const t = m + k * (12 / f);
  const yy = y + Math.floor((t - 1) / 12);
  const mm = ((((t - 1) % 12) + 12) % 12) + 1;
  const dim = daysInMonth(yy, mm);
  return serialFromYMD(yy, mm, endOfMonth ? dim : Math.min(d, dim));
}

/**
 * Days of [from, to] as a fraction of the quasi-coupon period [start, end] of
 * `length` days; a whole period is 1 whatever its days add up to.
 */
function share(from, to, start, end, length, basis) {
  const a = Math.max(from, start);
  const b = Math.min(to, end);
  if (b <= a) return 0;
  return a === start && b === end ? 1 : dayCount(a, b, basis) / length;
}

/** Everything ODDFPRICE needs apart from rate and yield. */
function oddFirst(settlement, maturity, issue, firstCoupon, frequency, basis) {
  const s = day(settlement);
  const m = day(maturity);
  const iss = day(issue);
  const fc = day(firstCoupon);
  const f = frequencyArg(frequency);
  const b = basisArg(basis);
  if (!(m > fc && fc > s && s > iss)) fail(ERROR_NUM);
  // Regular coupons after the first one, counted back from maturity; the
  // first coupon has to be one of their dates.
  const maturityAtEnd = isEndOfMonth(m);
  let n = 0;
  let date = m;
  while (date > fc) date = couponDate(m, f, -++n, maturityAtEnd);
  if (date !== fc) fail(ERROR_NUM);

  const lengthOf = (start, end) => {
    if (b === 1) return end - start;
    return (b === 3 ? 365 : 360) / f;
  };
  const firstAtEnd = isEndOfMonth(fc);
  const regularStart = couponDate(fc, f, -1, firstAtEnd);
  const short = regularStart <= iss;
  let dcSum = 0;
  let aSum = 0;
  if (short) {
    const length = lengthOf(regularStart, fc);
    dcSum = dayCount(iss, fc, b) / length;
    aSum = dayCount(iss, s, b) / length;
  } else {
    // Quasi-coupon periods covering the long first period. Each start is
    // taken from the date after it, so a day lost to a short month stays
    // lost.
    for (let end = fc; end > iss;) {
      const start = couponDate(end, f, -1, false);
      const length = lengthOf(start, end);
      dcSum += share(iss, fc, start, end, length, b);
      aSum += share(iss, s, start, end, length, b);
      end = start;
    }
  }
  // Settlement to first coupon: whole periods and the rest of one.
  let nq = 0;
  let end = fc;
  let start = regularStart;
  while (start > s) {
    nq++;
    end = start;
    start = couponDate(fc, f, -nq - 1, firstAtEnd);
  }
  const length = lengthOf(start, end);
  const dsc = b === 0 || b === 4 ? length - dayCount(start, s, b) : end - s;
  // Excel counts one period more to a first coupon at a month end when the
  // settlement is neither at one nor in the days a shorter month cut off.
  if (
    !short &&
    firstAtEnd &&
    maturityAtEnd &&
    !isEndOfMonth(s) &&
    !(nq > 0 && s >= couponDate(fc, f, -nq, false))
  ) {
    nq++;
  }
  return { f, dcSum, aSum, nq, dsc, e: length, n };
}

function oddFirstPrice(o, rate, yld, redemption) {
  const coupon = (100 * rate) / o.f;
  const base = 1 + yld / o.f;
  const t0 = o.nq + o.dsc / o.e;
  let price = (coupon * o.dcSum) / base ** t0;
  for (let k = 1; k <= o.n; k++) price += coupon / base ** (t0 + k);
  price += redemption / base ** (t0 + o.n);
  return price - coupon * o.aSum;
}

function ODDFPRICE(
  settlement,
  maturity,
  issue,
  firstCoupon,
  rate,
  yld,
  redemption,
  frequency,
  basis
) {
  const o = oddFirst(
    settlement,
    maturity,
    issue,
    firstCoupon,
    frequency,
    basis
  );
  const r = strictNumber(rate);
  const y = strictNumber(yld);
  const red = strictNumber(redemption);
  if (r < 0 || y < 0 || red <= 0) fail(ERROR_NUM);
  return oddFirstPrice(o, r, y, red);
}

function ODDFYIELD(
  settlement,
  maturity,
  issue,
  firstCoupon,
  rate,
  price,
  redemption,
  frequency,
  basis
) {
  const o = oddFirst(
    settlement,
    maturity,
    issue,
    firstCoupon,
    frequency,
    basis
  );
  const r = strictNumber(rate);
  const pr = strictNumber(price);
  const red = strictNumber(redemption);
  if (r < 0 || pr <= 0 || red <= 0) fail(ERROR_NUM);
  // Price decreases with the yield: bracket, then bisect/secant.
  let lo = -o.f + 1e-9;
  let hi = 1;
  while (oddFirstPrice(o, r, hi, red) > pr) {
    hi *= 2;
    if (hi > 1e6) fail(ERROR_NUM);
  }
  for (let i = 0; i < 300; i++) {
    const mid = (lo + hi) / 2;
    if (oddFirstPrice(o, r, mid, red) > pr) lo = mid;
    else hi = mid;
    if (hi - lo < 1e-15) break;
  }
  return (lo + hi) / 2;
}

function oddLast(settlement, maturity, lastInterest, frequency, basis) {
  const s = day(settlement);
  const m = day(maturity);
  const li = day(lastInterest);
  const f = frequencyArg(frequency);
  const b = basisArg(basis);
  if (!(m > s && s > li)) fail(ERROR_NUM);
  let dcSum = 0;
  let aSum = 0;
  let dscSum = 0;
  for (let start = li; start < m;) {
    const end = couponDate(start, f, 1, false);
    // Excel uses the actual days for the bases 2 and 3 as well.
    const length = b === 0 || b === 4 ? 360 / f : end - start;
    dcSum += share(li, m, start, end, length, b);
    aSum += share(li, s, start, end, length, b);
    dscSum += share(s, m, start, end, length, b);
    start = end;
  }
  return { f, dcSum, aSum, dscSum };
}

function ODDLPRICE(
  settlement,
  maturity,
  lastInterest,
  rate,
  yld,
  redemption,
  frequency,
  basis
) {
  const o = oddLast(settlement, maturity, lastInterest, frequency, basis);
  const r = strictNumber(rate);
  const y = strictNumber(yld);
  const red = strictNumber(redemption);
  if (r < 0 || y < 0 || red <= 0) fail(ERROR_NUM);
  const coupon = (100 * r) / o.f;
  return (
    (red + coupon * o.dcSum) / (1 + (y / o.f) * o.dscSum) - coupon * o.aSum
  );
}

function ODDLYIELD(
  settlement,
  maturity,
  lastInterest,
  rate,
  price,
  redemption,
  frequency,
  basis
) {
  const o = oddLast(settlement, maturity, lastInterest, frequency, basis);
  const r = strictNumber(rate);
  const pr = strictNumber(price);
  const red = strictNumber(redemption);
  if (r < 0 || pr <= 0 || red <= 0) fail(ERROR_NUM);
  const coupon = (100 * r) / o.f;
  if (o.dscSum === 0) return 0;
  const paid = pr + coupon * o.aSum;
  return ((red + coupon * o.dcSum - paid) / paid) * (o.f / o.dscSum);
}

export default {
  DB,
  VDB,
  AMORLINC: withRequired(AMORLINC, 6),
  AMORDEGRC: withRequired(AMORDEGRC, 6),
  ODDFPRICE: withRequired(ODDFPRICE, 8),
  ODDFYIELD: withRequired(ODDFYIELD, 8),
  ODDLPRICE: withRequired(ODDLPRICE, 7),
  ODDLYIELD: withRequired(ODDLYIELD, 7),
};
