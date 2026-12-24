// See ./index.js for the calling convention.
//
// Date & financial functions with Excel-exact semantics.
//
// Dates are Excel serial numbers in the 1900 date system (serial 1 is
// 1900-01-01, serial 60 is Excel's fictitious 1900-02-29). That is how the
// sheet stores date cells, so every date function here accepts serial numbers
// or date text ("2020-03-15", "3/15/2020", "15-Mar-2020", ...) and returns
// serial numbers (formulajs returns JavaScript Date objects instead).
//
// Bond functions follow Excel's day-count bases:
//   0 = US (NASD) 30/360, 1 = actual/actual, 2 = actual/360,
//   3 = actual/365, 4 = European 30/360.

import { ERROR_DIV_ZERO, ERROR_NUM, ERROR_VALUE } from "../error";
import {
  MAX_SERIAL,
  collectNumbers,
  dateToSerial,
  fail,
  flatten,
  isErrorValue,
  optNumber,
  parseDateTimeParts,
  scalar,
  serialFromYMD,
  strictNumber,
  toBoolean,
  toError,
  toNumber,
  weekdayOf,
  withArity,
  ymdFromSerial,
} from "./math-stats";

/* -------------------------------------------------------------------------- */
/* Argument helpers                                                           */
/* -------------------------------------------------------------------------- */

function checkDate(n) {
  if (n < 0 || n >= MAX_SERIAL + 1) fail(ERROR_NUM);
  return n;
}

/** A date/time argument as a serial number (fraction = time of day). */
function dateArg(v) {
  return checkDate(toNumber(v));
}

/** A date argument truncated to whole days. */
function dayArg(v) {
  return Math.floor(dateArg(v));
}

/** Seconds since midnight, an exact half second rounded to the even one. */
function secondsOf(serial) {
  const seconds = (serial - Math.floor(serial)) * 86400;
  const rounded = Math.round(seconds);
  return rounded - seconds === 0.5 && rounded % 2 === 1 ? rounded - 1 : rounded;
}

/** The day of a serial rounded to the second: 23:59:59.5 is the next day. */
function roundedDayArg(v) {
  const n = dateArg(v);
  return checkDate(Math.floor(n) + (secondsOf(n) === 86400 ? 1 : 0));
}

/** Seconds since midnight (0 to 86399) of a date/time argument. */
function timeArg(v) {
  roundedDayArg(v);
  return secondsOf(dateArg(v)) % 86400;
}

function strictDay(v) {
  return Math.floor(checkDate(strictNumber(v)));
}

function strictInt(v) {
  return Math.trunc(strictNumber(v));
}

function intArg(v) {
  return Math.trunc(toNumber(v));
}

function checkSerial(n) {
  if (n < 0 || n > MAX_SERIAL) fail(ERROR_NUM);
  return n;
}

function gregorianDaysInMonth(y, m) {
  return new Date(Date.UTC(y, m, 0)).getUTCDate();
}

/**
 * Whole months later (or earlier), the day limited to the length of the month.
 * February 1900 has 28 days here: only serial 60 itself is a 29 February.
 */
function addMonths([y, m, d], months) {
  const target = m + months - 1;
  const ty = y + Math.floor(target / 12);
  const tm = (((target % 12) + 12) % 12) + 1;
  return [ty, tm, Math.min(d, gregorianDaysInMonth(ty, tm))];
}

function endOfMonth([y, m]) {
  return [y, m, gregorianDaysInMonth(y, m)];
}

function isEndOfMonth([y, m, d]) {
  if (y === 1900 && m === 2) return d === 29;
  return d === gregorianDaysInMonth(y, m);
}

function isEndOfFebruary([y, m, d]) {
  return m === 2 && d === gregorianDaysInMonth(y, 2);
}

function toSerial([y, m, d]) {
  return serialFromYMD(y, m, d);
}

/** Serial of a date moved by a number of months; #NUM! outside 1900-9999. */
function monthsFrom(start, months, move) {
  if (Math.abs(months) > 9999 * 12) fail(ERROR_NUM);
  const date = move(addMonths(ymdFromSerial(start), months));
  if (date[0] < 1900 || date[0] > 9999) fail(ERROR_NUM);
  return toSerial(date);
}

function textArg(v) {
  const x = scalar(v);
  if (isErrorValue(x)) throw toError(x);
  if (typeof x !== "string") fail(ERROR_VALUE);
  return x;
}

/* -------------------------------------------------------------------------- */
/* Day counting                                                               */
/* -------------------------------------------------------------------------- */

function days30E(start, end) {
  const day = (d) => Math.min(d, 30);
  return (
    360 * (end[0] - start[0]) +
    30 * (end[1] - start[1]) +
    day(end[2]) -
    day(start[2])
  );
}

/** DAYS360: US (NASD) method when `us`, else the European method. */
function days360(start, end, us) {
  const from = ymdFromSerial(start);
  const to = ymdFromSerial(end);
  if (!us) return days30E(from, to);
  const d1 = isEndOfMonth(from) ? 30 : from[2];
  const d2 = to[2] === 31 && d1 === 30 ? 30 : to[2];
  return 360 * (to[0] - from[0]) + 30 * (to[1] - from[1]) + d2 - d1;
}

/**
 * Days between two dates by the US 30/360 rule of YEARFRAC and the bond
 * functions, which differs from DAYS360 around the end of a month.
 */
function days30US(start, end) {
  let d1 = start[2];
  let d2 = end[2];
  if (d1 >= 30) {
    d1 = 30;
    if (d2 === 31) d2 = 30;
  } else if (isEndOfFebruary(start)) {
    d1 = 30;
    if (isEndOfFebruary(end)) d2 = 30;
  }
  return 360 * (end[0] - start[0]) + 30 * (end[1] - start[1]) + d2 - d1;
}

function isGregorianLeapYear(y) {
  return gregorianDaysInMonth(y, 2) === 29;
}

/** Year length of basis 1 for a span of dates. */
function actualYearLength([sy, sm, sd], [ey, em, ed]) {
  const withinYear =
    sy === ey || (ey === sy + 1 && (sm > em || (sm === em && sd >= ed)));
  if (withinYear) {
    const hasLeapDay =
      (isGregorianLeapYear(sy) && sm <= 2) ||
      (isGregorianLeapYear(ey) && em >= 3) ||
      (em === 2 && ed === 29);
    return hasLeapDay ? 366 : 365;
  }
  const leapYears = (y) =>
    Math.floor(y / 4) - Math.floor(y / 100) + Math.floor(y / 400);
  const years = ey - sy + 1;
  return (years * 365 + leapYears(ey) - leapYears(sy - 1)) / years;
}

/** Excel's YEARFRAC for whole-day serials, basis 0-4. */
function yearFrac(start, end, basis) {
  const s = Math.min(start, end);
  const e = Math.max(start, end);
  const from = ymdFromSerial(s);
  const to = ymdFromSerial(e);
  switch (basis) {
    case 0:
      return days30US(from, to) / 360;
    case 1:
      return (e - s) / actualYearLength(from, to);
    case 2:
      return (e - s) / 360;
    case 3:
      return (e - s) / 365;
    default:
      return days30E(from, to) / 360;
  }
}

function basisArg(v) {
  const b = v === undefined ? 0 : strictNumber(v);
  if (b < 0 || b >= 5) fail(ERROR_NUM);
  return Math.trunc(b);
}

/* -------------------------------------------------------------------------- */
/* Weekends & holidays                                                        */
/* -------------------------------------------------------------------------- */

/**
 * isWeekend[dow] (0 = Sunday) for a NETWORKDAYS.INTL/WORKDAY.INTL code. An
 * error given as the weekend is replaced by `errorCode`.
 */
function weekendMask(v, errorCode) {
  const x = scalar(v);
  const mask = [false, false, false, false, false, false, false];
  if (x === undefined) {
    mask[0] = true;
    mask[6] = true;
    return mask;
  }
  if (isErrorValue(x)) fail(errorCode);
  if (typeof x === "string") {
    if (!/^[01]{7}$/.test(x)) fail(ERROR_VALUE);
    for (let i = 0; i < 7; i++) mask[(i + 1) % 7] = x[i] === "1"; // Mon..Sun
    return mask;
  }
  const code = Math.trunc(toNumber(x));
  if (code >= 1 && code <= 7) {
    mask[(6 + code - 1) % 7] = true;
    mask[(code - 1) % 7] = true;
  } else if (code >= 11 && code <= 17) {
    mask[code - 11] = true;
  } else {
    fail(ERROR_NUM);
  }
  return mask;
}

/** Serials of the holidays that do not fall on a weekend, each once. */
function holidaySet(v, mask) {
  const set = new Set();
  if (v === undefined) return set;
  flatten(v).forEach((h) => {
    if (h === null || h === undefined) return;
    const day = strictDay(h);
    if (!mask[weekdayOf(day)]) set.add(day);
  });
  return set;
}

function networkDays(s, e, mask, holidays) {
  const lo = Math.min(s, e);
  const hi = Math.max(s, e);
  const perWeek = mask.filter((w) => !w).length;
  const weeks = Math.floor((hi - lo + 1) / 7);
  let count = weeks * perWeek;
  for (let d = lo + weeks * 7; d <= hi; d++) if (!mask[weekdayOf(d)]) count++;
  holidays.forEach((h) => {
    if (h >= lo && h <= hi) count--;
  });
  return s <= e || count === 0 ? count : -count;
}

function workDay(start, days, weekend, holidayArg) {
  const s = strictDay(start);
  const n = Math.floor(strictNumber(days));
  // Excel looks at the weekend and the holidays only when there is a way to go.
  if (n === 0) return s;
  checkSerial(s + n);
  const mask = weekendMask(weekend, ERROR_NUM);
  const holidays = holidaySet(holidayArg, mask);
  const perWeek = mask.filter((w) => !w).length;
  if (perWeek === 0) fail(ERROR_VALUE);

  const step = n < 0 ? -1 : 1;
  const ahead = [...holidays]
    .filter((h) => (h - s) * step > 0)
    .sort((a, b) => (a - b) * step);
  let passed = 0;
  let left = Math.abs(n);
  let d = s;
  // Whole weeks hold the same number of working days, less the holidays.
  while (left > perWeek) {
    const weeks = Math.floor((left - 1) / perWeek);
    d = checkSerial(d + step * 7 * weeks);
    left -= weeks * perWeek;
    while (passed < ahead.length && (ahead[passed] - d) * step <= 0) {
      passed++;
      left++;
    }
  }
  while (left > 0) {
    d = checkSerial(d + step);
    if (!mask[weekdayOf(d)] && !holidays.has(d)) left--;
  }
  return d;
}

/* -------------------------------------------------------------------------- */
/* Weeks                                                                      */
/* -------------------------------------------------------------------------- */

function isoWeekNum(serial) {
  const n = Math.floor(serial);
  const dowMon = (weekdayOf(n) + 6) % 7; // Monday = 0
  const thursday = n - dowMon + 3;
  if (thursday < 1) return 52; // the last week of 1899
  const [y] = ymdFromSerial(thursday);
  return Math.floor((thursday - serialFromYMD(y, 1, 1)) / 7) + 1;
}

const WEEK_START = {
  1: 0,
  2: 1,
  11: 1,
  12: 2,
  13: 3,
  14: 4,
  15: 5,
  16: 6,
  17: 0,
};

/* -------------------------------------------------------------------------- */
/* Coupons & bonds                                                            */
/* -------------------------------------------------------------------------- */

function frequencyArg(v) {
  const f = strictInt(v);
  if (![1, 2, 4].includes(f)) fail(ERROR_NUM);
  return f;
}

/**
 * Coupon schedule around the settlement date: coupons are paid every 12/f
 * months counting back from maturity (month-end maturities pay month-end).
 */
function couponInfo(s, m, f, b) {
  const settlement = ymdFromSerial(s);
  const maturity = ymdFromSerial(m);
  const step = 12 / f;
  const atMonthEnd = isEndOfMonth(maturity);
  const couponDate = (k) => {
    if (k === 0) return maturity;
    const date = addMonths(maturity, -k * step);
    return atMonthEnd ? endOfMonth(date) : date;
  };
  const months =
    12 * (maturity[0] - settlement[0]) + maturity[1] - settlement[1];
  let N = Math.max(1, Math.floor(months / step));
  while (toSerial(couponDate(N)) > s) N++;
  while (toSerial(couponDate(N - 1)) <= s) N--;

  const previous = couponDate(N);
  const next = couponDate(N - 1);
  const hasPrevious = previous[0] >= 1900;
  const pcd = hasPrevious ? toSerial(previous) : 0;
  const ncd = toSerial(next);
  const from = ymdFromSerial(pcd);

  let A = s - pcd;
  let DSC = ncd - s;
  if (b === 0) {
    // A next coupon on the 31st or at the end of February is on the 30th.
    const end =
      next[2] === 31 || isEndOfFebruary(next) ? [next[0], next[1], 30] : next;
    A = days30US(from, settlement);
    DSC = days30US(from, end) - A;
  } else if (b === 4) {
    A = days30E(from, settlement);
    DSC = days30E(settlement, next);
  }
  let E = 360 / f;
  if (b === 1) E = ncd - pcd;
  else if (b === 3) E = 365 / f;
  return { s, m, f, b, N, pcd, ncd, hasPrevious, A, DSC, E };
}

/**
 * COUPDAYS with basis 1. Excel does not subtract COUPPCD from COUPNCD here:
 * it walks back from maturity date by date, so a day limited by a short month
 * stays limited, and then steps between month ends whatever the maturity was.
 */
function actualDaysInPeriod({ s, m, f }) {
  const step = 12 / f;
  const settlement = ymdFromSerial(s);
  const after = (a, b) => (a[0] - b[0] || a[1] - b[1] || a[2] - b[2]) > 0;
  let next = ymdFromSerial(m);
  for (;;) {
    const earlier = addMonths(next, -step);
    if (!after(earlier, settlement)) break;
    next = earlier;
  }
  for (;;) {
    const earlier = addMonths(next, -step);
    const previous = isEndOfMonth(next) ? endOfMonth(earlier) : earlier;
    if (!after(previous, settlement)) {
      const days = toSerial(next) - toSerial(previous);
      // Before 1900 there is no 29 February 1900 to count.
      return previous[0] < 1900 && toSerial(next) > 60 ? days - 1 : days;
    }
    next = previous;
  }
}

function coupon(settlement, maturity, frequency, basis) {
  const s = strictDay(settlement);
  const m = strictDay(maturity);
  if (s >= m) fail(ERROR_NUM);
  return couponInfo(s, m, frequencyArg(frequency), basisArg(basis));
}

/** Schedule of a priced bond, which needs a coupon date before settlement. */
function bondCoupons(s, m, f, b) {
  if (s >= m) fail(ERROR_NUM);
  const c = couponInfo(s, m, f, b);
  if (!c.hasPrevious || c.pcd < 1) fail(ERROR_NUM);
  // The pricing formulas take the days to the next coupon as the days in the
  // period less the days passed.
  return { ...c, t0: (c.E - c.A) / c.E, accrued: c.A / c.E };
}

function finite(x) {
  return Number.isFinite(x) ? x : fail(ERROR_NUM);
}

/** Present value of the remaining payments and its slope by the yield. */
function discountedPayments({ N, f, t0 }, payment, yld, redemption) {
  const base = 1 + yld / f;
  let value = 0;
  let slope = 0;
  for (let k = 0; k <= N; k++) {
    const periods = k === N ? N - 1 + t0 : k + t0;
    const pv = (k === N ? redemption : payment) / base ** periods;
    value += pv;
    slope -= (periods * pv) / (base * f);
  }
  return [value, slope];
}

function bondPrice(c, rate, yld, redemption) {
  const payment = (100 * rate) / c.f;
  const accrued = payment * c.accrued;
  if (c.N === 1) {
    return (redemption + payment) / (1 + (yld / c.f) * c.t0) - accrued;
  }
  finite((1 + yld / c.f) ** (c.N - 1 + c.t0));
  return discountedPayments(c, payment, yld, redemption)[0] - accrued;
}

/** Yield with one coupon left: simple interest up to maturity. */
function lastCouponYield(c, rate, price, redemption) {
  const { s, m, f, b, A } = c;
  let period = 360 / f;
  let left = m - s;
  if (b === 0) left = days30US(ymdFromSerial(s), ymdFromSerial(m));
  else if (b === 4) left = days30E(ymdFromSerial(s), ymdFromSerial(m));
  else period = c.ncd - c.pcd;
  if (left === 0) return 0;
  const payment = rate / f;
  const cost = price / 100 + (A / period) * payment;
  return ((redemption / 100 + payment - cost) / cost) * ((f * period) / left);
}

/** The yield at which the discounted payments are worth `target`. */
function solveYield(c, rate, target, redemption) {
  const payment = (100 * rate) / c.f;
  const at = (yld) => discountedPayments(c, payment, yld, redemption);
  let y = rate;
  for (let i = 0; i < 50 && y > -c.f; i++) {
    const [value, slope] = at(y);
    const next = y - (value - target) / slope;
    if (!Number.isFinite(next)) break;
    if (Math.abs(next - y) <= 1e-15 * Math.max(1, Math.abs(next))) return next;
    y = next;
  }
  // Far from par Newton's method can leave the range; the value of the
  // payments falls with the yield, so bisect.
  let lo = -c.f;
  let hi = 1;
  while (at(hi)[0] > target) {
    lo = hi;
    hi *= 2;
    finite(hi);
  }
  for (;;) {
    const mid = lo + (hi - lo) / 2;
    if (mid <= lo || mid >= hi) return mid;
    if (at(mid)[0] <= target) hi = mid;
    else lo = mid;
  }
}

/** Macaulay duration over the remaining coupon flows (in years). */
function duration(settlement, maturity, couponRate, yld, frequency, basis) {
  const s = strictDay(settlement);
  const m = strictDay(maturity);
  const rate = strictNumber(couponRate);
  const y = strictNumber(yld);
  const f = frequencyArg(frequency);
  const b = basisArg(basis);
  if (rate < 0 || y < 0) fail(ERROR_NUM);
  const c = bondCoupons(s, m, f, b);
  finite((1 + y / f) ** (c.N - 1 + c.t0));
  const [value, slope] = discountedPayments(c, (100 * rate) / f, y, 100);
  const modified = -slope / value;
  return {
    modified: finite(modified),
    macaulay: finite(modified * (1 + y / f)),
  };
}

/* Accrued interest --------------------------------------------------------- */

/**
 * Coupon periods accrued by ACCRINT. The coupon dates step from the first
 * interest date, each from the one next to it, so a day limited by a short
 * month stays limited.
 */
function accruedPeriods(issue, first, settlement, f, b, fromIssue) {
  if (issue <= 0 || first <= 0) fail(ERROR_NUM);
  const step = 12 / f;
  const firstDate = ymdFromSerial(first);
  const atMonthEnd = first === 59 || (first !== 60 && isEndOfMonth(firstDate));
  const move = (date, direction) => {
    const moved = addMonths(date, direction * step);
    return atMonthEnd ? endOfMonth(moved) : moved;
  };
  const daysBetween = (from, to) => {
    if (b === 0) return days30US(from, to);
    if (b === 4) return days30E(from, to);
    return toSerial(to) - toSerial(from);
  };
  const issueDate = ymdFromSerial(issue);
  const beforeFirst = move(firstDate, -1);

  let start = beforeFirst;
  if (fromIssue && settlement > first) {
    start = firstDate;
    for (
      let next = move(firstDate, 1);
      toSerial(next) < settlement;
      next = move(next, 1)
    ) {
      start = next;
    }
  }
  if (toSerial(start) < 1) fail(ERROR_NUM);

  let period = 360 / f;
  if (b === 1) period = first - Math.max(toSerial(beforeFirst), 0);
  else if (b === 3) period = 365 / f;
  let periods =
    daysBetween(
      toSerial(start) < issue ? issueDate : start,
      ymdFromSerial(settlement)
    ) / period;

  while (toSerial(start) > issue) {
    const end = start;
    start = move(end, -1);
    if (toSerial(start) < 1) return 0;
    if (toSerial(start) >= issue) {
      periods += fromIssue ? 1 : 0;
      continue;
    }
    let length = 365 / f;
    if (b === 1) length = toSerial(end) - toSerial(start);
    else if (b === 4) length = days30E(start, end);
    else if (b !== 3) {
      const day = (date) =>
        date[2] === 31 || isEndOfFebruary(date) ? 30 : date[2];
      length =
        360 * (end[0] - start[0]) +
        30 * (end[1] - start[1]) +
        day(end) -
        day(start);
    }
    periods += daysBetween(issueDate, end) / length;
  }
  return periods;
}

/** calc_method of ACCRINT: TRUE when omitted; text is no logical value. */
function calcMethodArg(v) {
  const x = scalar(v);
  if (x === undefined) return true;
  if (typeof x === "string" && !isErrorValue(x)) fail(ERROR_VALUE);
  return toBoolean(x);
}

/* Discounted securities ---------------------------------------------------- */

/** Arguments of the discount securities; the checks follow the reading. */
function discountArgs(settlement, maturity, amount1, amount2, basis) {
  const b = basisArg(basis);
  const s = strictDay(settlement);
  const m = strictDay(maturity);
  const x = strictNumber(amount1);
  const y = strictNumber(amount2);
  positive(x, y);
  if (s >= m) fail(ERROR_NUM);
  const yf = yearFrac(s, m, b);
  positive(yf);
  return { x, y, yf };
}

/** Arguments and year fractions of PRICEMAT and YIELDMAT. */
function maturityArgs(settlement, maturity, issue, rate, amount, basis) {
  const b = basisArg(basis);
  const s = strictDay(settlement);
  const m = strictDay(maturity);
  const iss = strictDay(issue);
  const r = strictNumber(rate);
  const x = strictNumber(amount);
  if (r < 0 || iss >= s || s >= m) fail(ERROR_NUM);
  // Settlement to maturity is the difference of the other two, and basis 1
  // counts all three in years of issue to settlement.
  const issSet = yearFrac(iss, s, b);
  const issMat =
    b === 1 ? (issSet / (s - iss)) * (m - iss) : yearFrac(iss, m, b);
  const setMat = b === 1 ? (issSet / (s - iss)) * (m - s) : issMat - issSet;
  return { r, x, issSet, issMat, setMat };
}

function tbillArgs(settlement, maturity, amount) {
  const s = strictDay(settlement);
  const m = strictDay(maturity);
  const x = strictNumber(amount);
  const [y, mo, d] = ymdFromSerial(s);
  if (y === 9999 || s >= m || m > serialFromYMD(y + 1, mo, d)) fail(ERROR_NUM);
  positive(x);
  return [m - s, x];
}

function positive(...values) {
  values.forEach((v) => {
    if (v <= 0) fail(ERROR_NUM);
  });
}

/* -------------------------------------------------------------------------- */
/* Functions                                                                  */
/* -------------------------------------------------------------------------- */

const FUNCTIONS = {
  // Construction & conversion
  DATE: (year, month, day) => {
    let y = intArg(year);
    if (y < 0 || y >= 10000) fail(ERROR_NUM);
    if (y < 1900) y += 1900;
    const m = Math.floor(toNumber(month));
    const d = Math.floor(toNumber(day));
    if (m < -32767 || m >= 32767) fail(ERROR_NUM);
    const monthYear = y + Math.floor((m - 1) / 12);
    if (monthYear < 1900 || monthYear > 9999) fail(ERROR_NUM);
    // Excel takes a day out of its range for the largest one.
    return checkSerial(
      serialFromYMD(y, m, d < -32768 || d > 32767 ? 32767 : d)
    );
  },
  DATEVALUE: (text) => {
    const parts = parseDateTimeParts(textArg(text));
    if (parts === undefined) fail(ERROR_VALUE);
    return parts.date;
  },
  TIME: (hour, minute, second) => {
    const [h, m, s] = [hour, minute, second].map((v) =>
      Math.floor(toNumber(v))
    );
    if ([h, m, s].some((n) => Math.abs(n) > 32767)) fail(ERROR_NUM);
    const total = h * 3600 + m * 60 + s;
    if (total < 0) fail(ERROR_NUM);
    return (total % 86400) / 86400;
  },
  TIMEVALUE: (text) => {
    const parts = parseDateTimeParts(textArg(text));
    if (parts === undefined) fail(ERROR_VALUE);
    return parts.time % 1;
  },
  TODAY: () => {
    const now = new Date();
    return serialFromYMD(now.getFullYear(), now.getMonth() + 1, now.getDate());
  },
  NOW: () => dateToSerial(new Date()),

  // Parts
  YEAR: (serial) => ymdFromSerial(roundedDayArg(serial))[0],
  MONTH: (serial) => ymdFromSerial(roundedDayArg(serial))[1],
  DAY: (serial) => ymdFromSerial(roundedDayArg(serial))[2],
  HOUR: (serial) => Math.floor(timeArg(serial) / 3600),
  MINUTE: (serial) => Math.floor(timeArg(serial) / 60) % 60,
  SECOND: (serial) => timeArg(serial) % 60,
  WEEKDAY: (serial, returnType) => {
    const dow = weekdayOf(roundedDayArg(serial));
    const type = Math.trunc(optNumber(returnType, 1));
    if (type === 1) return dow + 1;
    if (type === 2) return ((dow + 6) % 7) + 1;
    if (type === 3) return (dow + 6) % 7;
    if (type >= 11 && type <= 17)
      return ((dow - ((type - 10) % 7) + 7) % 7) + 1;
    return fail(ERROR_NUM);
  },
  WEEKNUM: (serial, returnType) => {
    const n = strictDay(serial);
    const type = returnType === undefined ? 1 : strictInt(returnType);
    if (type === 21) return isoWeekNum(n);
    const start = WEEK_START[type];
    if (start === undefined) fail(ERROR_NUM);
    const jan1 = Math.max(serialFromYMD(ymdFromSerial(n)[0], 1, 1), 1);
    const offset = (weekdayOf(jan1) - start + 7) % 7;
    return Math.floor((n - jan1 + offset) / 7) + 1;
  },
  ISOWEEKNUM: (serial) => isoWeekNum(dayArg(serial)),

  // Arithmetic
  EDATE: (start, months) =>
    monthsFrom(strictDay(start), strictInt(months), (date) => date),
  EOMONTH: (start, months) =>
    monthsFrom(strictDay(start), strictInt(months), endOfMonth),
  DAYS: (end, start) => dayArg(end) - dayArg(start),
  DAYS360: (start, end, method) =>
    days360(
      roundedDayArg(start),
      roundedDayArg(end),
      !(method !== undefined && toBoolean(method))
    ),
  YEARFRAC: (start, end, basis) => {
    const b = basisArg(basis);
    return yearFrac(strictDay(start), strictDay(end), b);
  },
  DATEDIF: (start, end, unit) => {
    const s = dayArg(start);
    const e = dayArg(end);
    if (s > e) fail(ERROR_NUM);
    const [sy, sm, sd] = ymdFromSerial(s);
    const [ey, em, ed] = ymdFromSerial(e);
    let months = (ey - sy) * 12 + em - sm;
    if (ed < sd) months -= 1;
    switch (
      typeof scalar(unit) === "string" ? textArg(unit).toUpperCase() : ""
    ) {
      case "Y":
        return Math.floor(months / 12);
      case "M":
        return months;
      case "D":
        return e - s;
      case "MD":
        return ed >= sd ? ed - sd : e - serialFromYMD(ey, em - 1, sd);
      case "YM":
        return months % 12;
      case "YD": {
        // The end date is moved next to the start date, not the other way.
        const follows = em > sm || (em === sm && ed >= sd);
        return serialFromYMD(follows ? sy : sy + 1, em, ed) - s;
      }
      default:
        return fail(ERROR_NUM);
    }
  },

  // Working days
  NETWORKDAYS: (start, end, holidays) => {
    const s = strictDay(start);
    const e = strictDay(end);
    const mask = weekendMask(undefined);
    return networkDays(s, e, mask, holidaySet(holidays, mask));
  },
  "NETWORKDAYS.INTL": (start, end, weekend, holidays) => {
    const mask = weekendMask(weekend, ERROR_VALUE);
    const s = strictDay(start);
    const e = strictDay(end);
    return networkDays(s, e, mask, holidaySet(holidays, mask));
  },
  WORKDAY: (start, days, holidays) => workDay(start, days, undefined, holidays),
  "WORKDAY.INTL": workDay,

  // Cash flows
  NPV: (rate, ...values) => {
    const r = toNumber(rate);
    if (r === -1) fail(ERROR_DIV_ZERO);
    return collectNumbers(values).reduce(
      (acc, v, i) => acc + v / (1 + r) ** (i + 1),
      0
    );
  },

  // Coupons
  COUPDAYBS: (...args) => coupon(...args).A,
  COUPDAYS: (...args) => {
    const c = coupon(...args);
    return c.b === 1 ? actualDaysInPeriod(c) : c.E;
  },
  COUPDAYSNC: (...args) => coupon(...args).DSC,
  COUPNCD: (...args) => coupon(...args).ncd,
  COUPPCD: (...args) => coupon(...args).pcd,
  COUPNUM: (...args) => {
    const c = coupon(...args);
    return c.hasPrevious && c.pcd >= 1 ? c.N : fail(ERROR_NUM);
  },

  // Coupon bonds
  PRICE: (settlement, maturity, rate, yld, redemption, frequency, basis) => {
    const b = basisArg(basis);
    const s = strictDay(settlement);
    const m = strictDay(maturity);
    const [r, y, red] = [rate, yld, redemption].map(strictNumber);
    const f = frequencyArg(frequency);
    if (r < 0 || y < 0 || red <= 0) fail(ERROR_NUM);
    return finite(bondPrice(bondCoupons(s, m, f, b), r, y, red));
  },
  YIELD: (settlement, maturity, rate, pr, redemption, frequency, basis) => {
    const b = basisArg(basis);
    const s = strictDay(settlement);
    const m = strictDay(maturity);
    const [r, price, red] = [rate, pr, redemption].map(strictNumber);
    const f = frequencyArg(frequency);
    if (r < 0) fail(ERROR_NUM);
    positive(price, red);
    const c = bondCoupons(s, m, f, b);
    if (c.N === 1) return finite(lastCouponYield(c, r, price, red));
    return solveYield(c, r, price + ((100 * r) / f) * c.accrued, red);
  },
  DURATION: (...args) => duration(...args).macaulay,
  MDURATION: (...args) => duration(...args).modified,
  ACCRINT: (
    issue,
    firstInterest,
    settlement,
    rate,
    par,
    frequency,
    basis,
    calcMethod
  ) => {
    const fromIssue = calcMethodArg(calcMethod);
    const [iss, first, s] = [issue, firstInterest, settlement].map(strictDay);
    const r = strictNumber(rate);
    const p = par === undefined ? 1000 : strictNumber(par);
    const f = frequencyArg(frequency);
    const b = basisArg(basis);
    positive(r, p);
    if (iss >= s) fail(ERROR_NUM);
    const interest =
      ((p * r) / f) * accruedPeriods(iss, first, s, f, b, fromIssue);
    return Number.isFinite(interest) ? interest : 0;
  },
  ACCRINTM: (issue, settlement, rate, par, basis) => {
    const iss = strictDay(issue);
    const s = strictDay(settlement);
    const r = strictNumber(rate);
    const p = par === undefined ? 1000 : strictNumber(par);
    const b = basisArg(basis);
    positive(r, p);
    if (iss > s) fail(ERROR_NUM);
    return p * r * yearFrac(iss, s, b);
  },

  // Discounted & at-maturity securities
  PRICEDISC: (...args) => {
    const { x: discount, y: redemption, yf } = discountArgs(...args);
    return redemption - discount * redemption * yf;
  },
  YIELDDISC: (...args) => {
    const { x: price, y: redemption, yf } = discountArgs(...args);
    return (redemption - price) / price / yf;
  },
  DISC: (...args) => {
    const { x: price, y: redemption, yf } = discountArgs(...args);
    return (redemption - price) / redemption / yf;
  },
  INTRATE: (...args) => {
    const { x: investment, y: redemption, yf } = discountArgs(...args);
    return (redemption - investment) / investment / yf;
  },
  RECEIVED: (...args) => {
    const { x: investment, y: discount, yf } = discountArgs(...args);
    const share = 1 - discount * yf;
    positive(share);
    return investment / share;
  },
  PRICEMAT: (...args) => {
    const { r, x: yld, issSet, issMat, setMat } = maturityArgs(...args);
    if (yld < 0) fail(ERROR_NUM);
    return ((1 + issMat * r) / (1 + setMat * yld) - issSet * r) * 100;
  },
  YIELDMAT: (...args) => {
    const { r, x: price, issSet, issMat, setMat } = maturityArgs(...args);
    positive(price);
    const paid = price / 100 + issSet * r;
    return (1 + issMat * r - paid) / paid / setMat;
  },

  // Treasury bills
  TBILLPRICE: (...args) => {
    const [days, discount] = tbillArgs(...args);
    const price = 100 * (1 - (discount * days) / 360);
    positive(price);
    return price;
  },
  TBILLYIELD: (...args) => {
    const [days, price] = tbillArgs(...args);
    return ((100 - price) / price) * (360 / days);
  },
  TBILLEQ: (...args) => {
    const [days, discount] = tbillArgs(...args);
    const price = 100 - (100 * discount * days) / 360;
    positive(price);
    if (days <= 182) return (365 * discount) / (360 - discount * days);
    const t = Math.min(days, 365) / 365;
    return (
      (-2 * t + 2 * Math.sqrt(t * t - (2 * t - 1) * (1 - 100 / price))) /
      (2 * t - 1)
    );
  },
};

export default withArity(FUNCTIONS, {
  DATE: 3,
  DATEVALUE: 1,
  TIME: 3,
  TIMEVALUE: 1,
  YEAR: 1,
  MONTH: 1,
  DAY: 1,
  HOUR: 1,
  MINUTE: 1,
  SECOND: 1,
  WEEKDAY: 1,
  WEEKNUM: 1,
  ISOWEEKNUM: 1,
  EDATE: 2,
  EOMONTH: 2,
  DAYS: 2,
  DAYS360: 2,
  YEARFRAC: 2,
  DATEDIF: 3,
  NETWORKDAYS: 2,
  "NETWORKDAYS.INTL": 2,
  WORKDAY: 2,
  "WORKDAY.INTL": 2,
  NPV: 2,
  COUPDAYBS: 3,
  COUPDAYS: 3,
  COUPDAYSNC: 3,
  COUPNCD: 3,
  COUPPCD: 3,
  COUPNUM: 3,
  PRICE: 6,
  YIELD: 6,
  DURATION: 5,
  MDURATION: 5,
  ACCRINT: 6,
  ACCRINTM: 3,
  PRICEDISC: 4,
  YIELDDISC: 4,
  DISC: 4,
  INTRATE: 4,
  RECEIVED: 4,
  PRICEMAT: 5,
  YIELDMAT: 5,
  TBILLPRICE: 3,
  TBILLYIELD: 3,
  TBILLEQ: 3,
});
