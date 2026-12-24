/**
 * Typed-input recognition that mirrors what Excel does when text is typed into
 * a cell: numbers, thousands separators, currency, percentages, scientific
 * notation, mixed fractions, dates, times, booleans and errors.
 *
 * The rules are those of the inputs numfmt recorded in Excel with American,
 * British and Icelandic settings (the last with a decimal comma and dates with
 * points, as in Czech, Slovak and Polish). On purpose more is read in three
 * cases: currencies other than the one of the system, English month names in
 * every locale, and a name of the day before a date.
 *
 * Everything here is a pure function of its input so it can be unit-tested
 * without a workbook.
 */

import _ from "lodash";
// @ts-ignore
import SSF from "./ssf";

export type ParsedInput =
  | { type: "number"; v: number; fa: string }
  | { type: "date"; v: number; fa: string }
  | { type: "boolean"; v: boolean }
  | { type: "error"; v: string }
  | { type: "text"; v: string };

export type ParseOptions = {
  /** Reference date used for inputs without a year (e.g. "3/15"). */
  now?: Date;
  /** Order of day and month in "3/4/2024" (default: the locale's). */
  dayFirst?: boolean;
  /** Whether "24.12.2026" is a date (default: the locale's). */
  datePoints?: boolean;
};

export const GENERAL = "General";

const ERROR_VALUES = [
  "#NULL!",
  "#DIV/0!",
  "#VALUE!",
  "#REF!",
  "#NAME?",
  "#NUM!",
  "#N/A",
  "#GETTING_DATA",
  "#SPILL!",
  "#CALC!",
];

/** Excel keeps 15 significant digits; the rest are zeroed (truncated). */
const MAX_DIGITS = 15;

const CURRENCY_SYMBOLS = "$€£¥₹₩₽¢";

const MONTHS_EN = [
  ["jan", "january"],
  ["feb", "february"],
  ["mar", "march"],
  ["apr", "april"],
  ["may", "may"],
  ["jun", "june"],
  ["jul", "july"],
  ["aug", "august"],
  ["sep", "september"],
  ["oct", "october"],
  ["nov", "november"],
  ["dec", "december"],
];

const WEEKDAYS_EN = [
  "sun",
  "sunday",
  "mon",
  "monday",
  "tue",
  "tues",
  "tuesday",
  "wed",
  "wednesday",
  "thu",
  "thur",
  "thurs",
  "thursday",
  "fri",
  "friday",
  "sat",
  "saturday",
];

/** Czech, Slovak and Polish months as written after a day and on their own. */
const MONTHS_LOCAL = [
  ["ledna", "leden", "januára", "január", "stycznia", "styczeń"],
  ["února", "únor", "februára", "február", "lutego", "luty"],
  ["března", "březen", "marca", "marec", "marzec"],
  ["dubna", "duben", "apríla", "apríl", "kwietnia", "kwiecień"],
  ["května", "květen", "mája", "máj", "maja", "maj"],
  ["června", "červen", "júna", "jún", "czerwca", "czerwiec"],
  ["července", "červenec", "júla", "júl", "lipca", "lipiec"],
  ["srpna", "srpen", "augusta", "sierpnia", "sierpień"],
  ["září", "septembra", "września", "wrzesień"],
  ["října", "říjen", "októbra", "október", "października", "październik"],
  ["listopadu", "novembra", "listopada"],
  ["prosince", "prosinec", "decembra", "grudnia", "grudzień"],
];

let extraMonthNames: string[][] = [];

export type InputSeparators = {
  decimal: string;
  group: string;
  /** "." where dates are written 24.12.2026 (default: with a decimal comma). */
  date?: string;
  /** Day before month in 3/4/2026 (default: with a decimal comma). */
  dayFirst?: boolean;
};

/** Locale separators of typed values (see format.ts setNumberSeparators). */
let separators: InputSeparators = { decimal: ".", group: "," };

export function setInputSeparators(seps: InputSeparators) {
  separators = {
    ...seps,
    decimal: seps.decimal || ".",
    group: seps.group ?? ",",
  };
}

export function getInputSeparators(): InputSeparators {
  return { ...separators };
}

/** Whether numbers and dates are typed as in the United States. */
export function readsLikeUnitedStates() {
  const { decimal, group } = separators;
  return decimal === "." && group === "," && !dayFirst() && !pointsInDates();
}

/** The short date of the settings as a format code, null for m/d/yyyy. */
export function shortDateFormat(locale?: string): string | null {
  const separator = separators.date ?? (pointsInDates() ? "." : "/");
  let order = dayFirst() ? ["day", "month", "year"] : ["month", "day", "year"];
  let between = separator;
  if (locale) {
    const parts = new Intl.DateTimeFormat(locale, {
      calendar: "gregory",
      numberingSystem: "latn",
    }).formatToParts(new Date(2026, 11, 24));
    order = parts.map((p) => p.type as string).filter((p) => p !== "literal");
    between = parts.find((p) => p.type === "literal")?.value.trim() || "/";
  }
  const codes: Record<string, string> =
    order[0] === "year"
      ? { day: "dd", month: "mm", year: "yyyy" }
      : { day: "d", month: "m", year: "yyyy" };
  const code = order.map((part) => codes[part]).join(between);
  return code === "m/d/yyyy" ? null : code;
}

function dayFirst() {
  return separators.dayFirst ?? separators.decimal === ",";
}

/** Whether points part the day, month and year of a date. */
function pointsInDates() {
  return (separators.date ?? (separators.decimal === "," ? "." : "/")) === ".";
}

/** Currency words written after the number ("12 000 Kč"). */
const CURRENCY_WORDS = /^(?:Kč|CZK|EUR|USD|zł|PLN)/i;

/**
 * Register additional (localised) month names that typed input should
 * recognise, e.g. `[["janv.", "janvier"], ...]` (12 entries, any casing).
 */
export function setInputMonthNames(names: string[][] | null | undefined) {
  extraMonthNames = (names || []).map((l) =>
    (l || []).map((n) => String(n).toLowerCase())
  );
}

function monthFromName(name: string): number {
  const n = name.toLowerCase().replace(/\.$/, "");
  for (let i = 0; i < 12; i += 1) {
    const [short, long] = MONTHS_EN[i];
    // "Octob" is enough
    if (n.length >= 3 && (n.startsWith(short) ? long.startsWith(n) : false))
      return i + 1;
    const extra = extraMonthNames[i];
    if (dayFirst() && MONTHS_LOCAL[i].includes(n)) return i + 1;
    if (extra && (extra.includes(n) || extra.includes(`${n}.`))) return i + 1;
  }
  return 0;
}

/* ------------------------------------------------------------------ */
/* Serial dates (1900 date system, including the Lotus 29-Feb-1900 bug) */
/* ------------------------------------------------------------------ */

function isLeapYear(y: number) {
  if (y === 1900) return true; // Excel's intentional Lotus bug
  return (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0;
}

function daysInMonth(y: number, m: number) {
  return [31, isLeapYear(y) ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][
    m - 1
  ];
}

export function isValidDate(y: number, m: number, d: number) {
  return (
    Number.isInteger(y) &&
    Number.isInteger(m) &&
    Number.isInteger(d) &&
    y >= 1900 &&
    y <= 9999 &&
    m >= 1 &&
    m <= 12 &&
    d >= 1 &&
    d <= daysInMonth(y, m)
  );
}

/** Excel serial number for a calendar date (1 = 1900-01-01, 60 = 1900-02-29). */
export function dateToSerial(y: number, m: number, d: number): number {
  if (y === 1900 && m === 2 && d === 29) return 60;
  const days = Math.round(
    (Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 31)) / 86400000
  );
  // Serials after 28-Feb-1900 are shifted by the phantom 29-Feb-1900.
  return days >= 60 ? days + 1 : days;
}

/** Excel's two-digit year window: 00-29 → 2000s, 30-99 → 1900s. */
function expandYear(y: string): number {
  const n = parseInt(y, 10);
  if (y.length <= 2) return n < 30 ? 2000 + n : 1900 + n;
  return n;
}

/* ------------------------------------------------------------------ */
/* Numbers                                                             */
/* ------------------------------------------------------------------ */

/** Zero out digits beyond the 15th significant digit (Excel truncates). */
function truncateDigits(intPart: string, fracPart: string) {
  const all = intPart + fracPart;
  const firstSig = all.search(/[1-9]/);
  if (firstSig < 0 || all.length - firstSig <= MAX_DIGITS) {
    return [intPart, fracPart];
  }
  const keep = firstSig + MAX_DIGITS;
  const truncated = all.slice(0, keep) + "0".repeat(all.length - keep);
  return [
    truncated.slice(0, intPart.length),
    truncated.slice(intPart.length).replace(/0+$/, ""),
  ];
}

type NumberParts = {
  value: number;
  hasDecimal: boolean;
  hasThousands: boolean;
  hasExponent: boolean;
  length: number;
};

const escapeRegExp = (s: string) => s.replace(/[\\^$.*+?()[\]{}|]/g, "\\$&");

/** Spaces that part thousands where the locale does it with a space. */
const SPACES = "[ \u00a0\u202f']";

let numberPattern: { key: string; whole: RegExp; rest: RegExp } | null = null;

/** Patterns of the whole part of a number and of what follows it. */
function numberPatterns() {
  const { decimal, group } = separators;
  const key = `${decimal}${group}`;
  if (numberPattern?.key !== key) {
    const point = escapeRegExp(decimal);
    const forms: string[] = [];
    if (group === "," || group === ".") {
      // as in Excel "1234,567" has thousands, "0,123" and "1,23" have not
      const g = escapeRegExp(group);
      forms.push(`(?!0+${g})\\d+(?:${g}\\d{3,})+(?![\\d${g}])`);
    } else if (group) forms.push(`\\d+(?:${SPACES}\\d{3})+(?!\\d)`);
    // "1.234,5" is clear without the point being the separator, "1.234" is not
    if (decimal === "," && group !== ".")
      forms.push(
        "\\d{1,3}(?:\\.\\d{3})+(?=,)",
        "\\d{1,3}(?:\\.\\d{3}){2,}(?!\\d)"
      );
    forms.push("\\d*");
    numberPattern = {
      key,
      whole: new RegExp(`^(?:${forms.join("|")})`),
      rest: new RegExp(`^(${point}(\\d*))?(?:[eE]([+-]?\\d+))?`),
    };
  }
  return numberPattern;
}

/** The number at the start of a text. */
function readNumber(s: string): NumberParts | null {
  const { whole, rest } = numberPatterns();
  const written = whole.exec(s)![0];
  const [tail, point, decimals = "", exponent] = rest.exec(
    s.slice(written.length)
  )!;
  const digits = written.replace(/\D/g, "");
  if (digits === "" && decimals === "") return null;
  const [intPart, fracPart] = truncateDigits(digits || "0", decimals);
  const value = Number(
    `${intPart}${fracPart ? `.${fracPart}` : ""}${
      exponent === undefined ? "" : `e${exponent}`
    }`
  );
  if (!Number.isFinite(value)) return null;
  return {
    value,
    hasDecimal: point !== undefined,
    // "1234 567" is a number, but its space is no thousands separator
    hasThousands: /^\d{1,3}\D/.test(written) || /\d[.,]\d/.test(written),
    hasExponent: exponent !== undefined,
    length: written.length + tail.length,
  };
}

/** The currency at the start of a text. */
function currencyAt(s: string, words: boolean) {
  if (CURRENCY_SYMBOLS.includes(s[0])) return s[0];
  return (words && CURRENCY_WORDS.exec(s)?.[0]) || "";
}

function currencyFormat(symbol: string, trailing: boolean, decimals: boolean) {
  const num = decimals ? "#,##0.00" : "#,##0";
  const quoted = `"${symbol}"`;
  // currency words are written apart from the number ("12 000 Kč")
  if (symbol.length > 1)
    return trailing ? `${num} ${quoted}` : `${quoted} ${num}`;
  if (trailing && dayFirst()) return `${num} ${quoted}`;
  return trailing ? `${num}${quoted}` : `${quoted}${num}`;
}

function parseNumber(input: string): ParsedInput | null {
  let s = input;
  let sign = "";
  let paren = 0;
  let percent = false;
  let currency = "";
  let currencyTrailing = false;

  // signs, a currency, % and spaces stand before the number in any order
  for (; s; s = s.slice(1)) {
    const c = s[0];
    const symbol = currencyAt(s, false);
    if (c === "-" || c === "+") {
      if (sign || (c === "-" && paren)) return null;
      sign = c;
    } else if (c === "(") {
      if (paren || sign === "-") return null;
      paren = 1;
    } else if (c === "%") {
      if (percent) return null;
      percent = true;
    } else if (symbol) {
      if (currency) return null;
      currency = symbol;
    } else if (c !== " ") break;
  }

  // "1 3/16"; a plain "1/2" is a date
  const mixed = /^(\d+) +(\d+)\/(\d+)/.exec(s);
  const parts = mixed ? readNumber(mixed[1]) : readNumber(s);
  if (!parts) return null;
  let { value } = parts;
  if (mixed) {
    const denominator = Number(mixed[3]);
    if (denominator === 0 || mixed[3].length > 3) return null;
    value += Number(mixed[2]) / denominator;
  }
  s = s.slice(mixed ? mixed[0].length : parts.length);
  // "5 %" and "12 000 Kč" may have the hard space of the locale
  const spaced = !/^[.,]?$/.test(separators.group);

  while (s) {
    const c = s[0];
    const symbol = currencyAt(s, true);
    let { length } = c;
    if (c === ")") {
      if (paren !== 1) return null;
      paren = 2;
    } else if (c === "%") {
      if (percent) return null;
      percent = true;
    } else if (symbol) {
      if (currency) return null;
      currency = symbol;
      currencyTrailing = true;
      length = symbol.length;
    } else if (c === "-" && !sign && !paren) {
      // "3-"
      sign = c;
    } else if (c !== " " && !(spaced && /[\u00a0\u202f]/.test(c) && s[1]))
      return null;
    s = s.slice(length);
  }
  if (paren === 1 || (paren && sign === "+") || (percent && currency))
    return null;

  if (percent) value = Number((value / 100).toPrecision(MAX_DIGITS));
  if (sign === "-" || paren) value = -value;
  if (Object.is(value, -0)) value = 0;

  let fa = GENERAL;
  if (parts.hasExponent) fa = "0.00E+00";
  else if (mixed) {
    // two digits are the most a typed fraction asks for
    const q = "?".repeat(Math.min(mixed[3].length, 2));
    fa = `# ${q}/${q}`;
  } else if (currency) {
    fa = currencyFormat(currency, currencyTrailing, parts.hasDecimal);
  } else if (percent) fa = parts.hasDecimal ? "0.00%" : "0%";
  else if (parts.hasThousands) fa = parts.hasDecimal ? "#,##0.00" : "#,##0";
  return { type: "number", v: value, fa };
}

/* ------------------------------------------------------------------ */
/* Times                                                               */
/* ------------------------------------------------------------------ */

type TimeParts = { value: number; fa: string };

const HALF_DAY = /^(?:[ap]m?|dop|odp)[.:]?$/i;

function parseTime(text: string, afterDate = false): TimeParts | null {
  let s = text;
  if (separators.decimal === ",") {
    // the point of an ISO time stamp is no decimal point here: Excel leaves
    // out the fraction after a date and reads the time alone as text
    if (/:\d+\.\d/.test(s)) {
      if (!afterDate) return null;
      s = s.replace(/(:\d+:\d+)\.\d+$/, "$1");
    }
    s = s.replace(/(:\d{1,2}),(?=\d|$)/, "$1.");
  }
  const m =
    /^(\d{1,4})(?:(:)(?:(\d{1,2})(?::(\d{1,2})?)?)?)?(\.\d*)?(?: +([a-z]+[.:]?))?$/i.exec(
      s
    );
  if (!m) return null;
  const [, hours, colon, minutes, seconds, fraction, half] = m;
  if (!colon && (seconds !== undefined || fraction || !half)) return null;
  if (half && (!HALF_DAY.test(half) || fraction)) return null;
  let h = parseInt(hours, 10);
  let min = Number(minutes ?? 0);
  let sec = Number(seconds ?? 0);
  // "1:23.5" is minutes and seconds
  const short = !!fraction && fraction.length > 1 && seconds === undefined;
  if (short) [h, min, sec] = [0, h, min];
  if (sec > 59 && (min > 59 || h > 23)) return null;
  if (min > 59 && h > 23) return null;
  const over = min > 59 || sec > 59;
  const inSeconds =
    h * 3600 +
    min * 60 +
    sec +
    Math.round(Number(`0${fraction ?? ""}`) * 1000) / 1000;
  const value = inSeconds / 86400;
  if (half) {
    if (h > 12 || over) return null;
    const pm = /^[po]/i.test(half);
    const shift = (pm ? 12 : 0) - (h === 12 ? 12 : 0);
    return {
      value: (inSeconds + shift * 3600) / 86400,
      fa: seconds === undefined ? "h:mm AM/PM" : "h:mm:ss AM/PM",
    };
  }
  // "0:90" is a number of 90 minutes, without a format of its own
  if (over) return { value, fa: GENERAL };
  if (fraction && fraction.length > 1) return { value, fa: "mm:ss.0" };
  if (h > 23) return { value, fa: "[h]:mm:ss" };
  return { value, fa: seconds === undefined ? "h:mm" : "h:mm:ss" };
}

/* ------------------------------------------------------------------ */
/* Dates                                                               */
/* ------------------------------------------------------------------ */

type DateParts = { serial: number; fa: string };

function makeDate(
  y: number,
  mo: number,
  d: number,
  fa: string
): DateParts | null {
  if (!isValidDate(y, mo, d)) return null;
  return { serial: dateToSerial(y, mo, d), fa };
}

/** How numbers of a date are ordered and whether points part them. */
type DateStyle = { order: boolean; points: boolean };

/** A date in pieces: digits, letters, and what stands between them. */
function datePieces(s: string): string[] {
  return s.match(/\d+|[ .,/-]+|[^\d .,/-]+/g) ?? [];
}

const isYear = (s: string) => /^(?:\d{1,2}|\d{4})$/.test(s);
const isDay = (s: string) => /^\d{1,2}$/.test(s);

function parseDatePart(
  input: string,
  now: Date,
  style: DateStyle
): DateParts | null {
  const pieces = datePieces(input);
  // the name of the day goes: "Friday, March 15, 2024"
  if (
    WEEKDAYS_EN.includes(pieces[0]?.toLowerCase()) &&
    /^[.,]? +$/.test(pieces[1] ?? "")
  )
    pieces.splice(0, 2);
  // "24. 12." and "Sept. 2", where the point belongs to the name
  const { order, points } = style;
  const closed =
    points &&
    pieces.length === 4 &&
    pieces[1].includes(".") &&
    /^\. *$/.test(pieces[3]);
  if (closed) pieces.pop();
  const [a, b, c, d, e] = pieces;
  const curYear = now.getFullYear();

  const isSeparator = (s: string) => {
    const t = s.trim();
    return t === "/" || t === "-" || (points && t === ".");
  };
  const aroundName = (s: string) => /^ +$/.test(s) || isSeparator(s);

  if (pieces.length === 5) {
    // year first in every locale: 2024-03-15, 2024/3/15
    if (/^\d{4}$/.test(a)) {
      if (!isSeparator(b) || !isDay(c) || !isSeparator(d) || !isDay(e))
        return null;
      const mark = b.trim();
      const fa = { "-": "yyyy-mm-dd", ".": "yyyy.m.d" }[mark] ?? "yyyy/m/d";
      return makeDate(+a, +c, +e, fa);
    }
    if (!isYear(e)) return null;
    const year = expandYear(e);
    if (isDay(a) && isDay(c)) {
      if (!isSeparator(b) || !isSeparator(d)) return null;
      if (!order) return makeDate(year, +a, +c, "m/d/yyyy");
      return makeDate(year, +c, +a, b.trim() === "." ? "d.m.yyyy" : "d/m/yyyy");
    }
    // Mar 15, 2024
    if (isDay(c) && /^,? +$/.test(b) && /^, +$/.test(d))
      return makeDate(year, monthFromName(a), +c, "d-mmm-yy");
    // 15 March 2024, 15-Mar-24
    const comma = (s: string) => order && /^, +$/.test(s);
    if (isDay(a) && (aroundName(b) || comma(b)) && (aroundName(d) || comma(d)))
      return makeDate(year, monthFromName(c), +a, "d-mmm-yy");
    return null;
  }

  // 15March2024
  if (pieces.length === 3 && isDay(a) && isYear(c) && !/[ .,/-]/.test(b))
    return makeDate(expandYear(c), monthFromName(b), +a, "d-mmm-yy");

  const first = a;
  let second = c;
  if (pieces.length === 2 && !/^[ .,/-]/.test(b)) second = b;
  else if (pieces.length !== 3) return null;
  else if (isDay(a) && isDay(c)) {
    if (!isSeparator(b)) return null;
    const [day, month] = order ? [a, c] : [c, a];
    const pointed = b.trim() === ".";
    if (isValidDate(curYear, +month, +day))
      return makeDate(curYear, +month, +day, pointed ? "d.m." : "d-mmm");
    // no such day: month and year; the year 0 is read month first only
    if (closed || (order && +c === 0)) return null;
    return makeDate(expandYear(c), +a, 1, "mmm-yy");
  } else if (isDay(a) && isYear(c))
    return isSeparator(b) && !closed ? makeDate(+c, +a, 1, "mmm-yy") : null;
  else if (!aroundName(b)) {
    const dotted = extraMonthNames.some((l) =>
      l.includes(`${a}.`.toLowerCase())
    );
    if (!(dotted && /^\. *$/.test(b))) return null;
  }
  if (isDay(first))
    return makeDate(curYear, monthFromName(second), +first, "d-mmm");
  // Mar-15 is a day, but March 2015 where the day comes first
  const month = monthFromName(first);
  if (!month || !isYear(second)) return null;
  if (!order && isDay(second) && isValidDate(curYear, month, +second))
    return makeDate(curYear, month, +second, "d-mmm");
  return makeDate(expandYear(second), month, 1, "mmm-yy");
}

const LONGEST_TIME = 40;

/** A date and a time after it; elapsed times and fractions have no date. */
function withTime(date: DateParts, time: TimeParts): ParsedInput {
  const v = date.serial + time.value;
  if (time.fa === "mm:ss.0") return { type: "date", v, fa: time.fa };
  if (time.fa === "[h]:mm:ss" || time.fa === GENERAL)
    return { type: "number", v, fa: GENERAL };
  return { type: "date", v, fa: `${date.fa} ${time.fa}` };
}

function parseDateTime(
  s: string,
  now: Date,
  style: DateStyle
): ParsedInput | null {
  const time = parseTime(s);
  if (time) {
    const type = time.fa === GENERAL ? "number" : "date";
    return { type, v: time.value, fa: time.fa };
  }

  const date = parseDatePart(s, now, style);
  if (date) return { type: "date", v: date.serial, fa: date.fa };

  // Date followed by a time ("2024-03-15 13:45", "3/15/2024 9:30 PM",
  // "2024-03-15T13:45:10"). Try every split point from the right.
  const splitRe = /[\sT]+/g;
  let match: RegExpExecArray | null;
  const splits: [number, number][] = [];
  // eslint-disable-next-line no-cond-assign
  while ((match = splitRe.exec(s))) {
    splits.push([match.index, match.index + match[0].length]);
  }
  for (let i = splits.length - 1; i >= 0; i -= 1) {
    const [a, b] = splits[i];
    if (s.length - b > LONGEST_TIME) break;
    const dPart = s.slice(0, a);
    const tPart = s.slice(b);
    const t = parseTime(tPart, true);
    if (t) {
      const d = parseDatePart(dPart, now, style);
      if (d) return withTime(d, t);
    }
  }
  return null;
}

/* ------------------------------------------------------------------ */
/* Entry point                                                         */
/* ------------------------------------------------------------------ */

/**
 * Interpret typed text the way Excel does for a cell formatted as General.
 * A leading apostrophe is *not* handled here (callers strip it and force
 * text), neither is a leading "=" (formulas).
 */
export function parseInput(
  raw: string | number | boolean,
  opts: ParseOptions = {}
): ParsedInput {
  if (typeof raw === "number") {
    return { type: "number", v: raw, fa: GENERAL };
  }
  if (typeof raw === "boolean") {
    return { type: "boolean", v: raw };
  }
  const text = String(raw);
  // only plain spaces around a value are left out
  const s = _.trim(text, " ");
  if (s === "") return { type: "text", v: text };

  const num = parseNumber(s);
  if (num) return num;
  // only a number can have a space before it
  if (text[0] === " ") return { type: "text", v: text };

  const upper = s.toUpperCase();
  if (upper === "TRUE") return { type: "boolean", v: true };
  if (upper === "FALSE") return { type: "boolean", v: false };
  if (ERROR_VALUES.includes(upper)) return { type: "error", v: upper };

  const dt = parseDateTime(s, opts.now || new Date(), {
    order: opts.dayFirst ?? dayFirst(),
    points: opts.datePoints ?? pointsInDates(),
  });
  if (dt) return dt;

  return { type: "text", v: text };
}

/* ------------------------------------------------------------------ */
/* Format-code helpers                                                 */
/* ------------------------------------------------------------------ */

/** What the first section of a format code shows. */
function describe(fa: string | null | undefined): {
  date: boolean;
  time: boolean;
  percent: boolean;
  dayFirst?: boolean;
} {
  return SSF.describe(fa || GENERAL);
}

export function isGeneralFormat(fa: string | null | undefined) {
  return !fa || fa.trim().toLowerCase() === "general";
}

export function isTextFormat(fa: string | null | undefined) {
  return fa === "@";
}

export function isPercentFormat(fa: string | null | undefined) {
  return describe(fa).percent;
}

/** Whether the first section of a format shows date parts (y, d, m-as-month). */
export function formatHasDate(fa: string | null | undefined) {
  return describe(fa).date;
}

/** Whether the first section of a format shows time parts. */
export function formatHasTime(fa: string | null | undefined) {
  return describe(fa).time;
}

/** How a cell with a format shows dates, as far as the format tells it. */
function formatDateStyle(fa: string | null | undefined): ParseOptions {
  const { dayFirst: first } = describe(fa);
  const points =
    first &&
    SSF.firstSection(fa)?.tokens.some(
      (x: { t: string; v?: string }) => x.t === "lit" && x.v?.[0] === "."
    );
  return first && points
    ? { dayFirst: first, datePoints: true }
    : { dayFirst: first };
}

export type TypedCellValue = {
  v: number | string | boolean;
  /** Number format code to store in ct.fa. */
  fa: string;
  /** Cell type to store in ct.t. */
  t: "n" | "d" | "b" | "e" | "g" | "s";
};

/**
 * Apply Excel's rules for typing into a cell that may already carry a
 * number format:
 *
 * - General cells take the format implied by the input ("$5" → currency).
 * - Text (@) cells keep everything as text.
 * - Other formats are kept, except that a date/time typed into a date/time
 *   format of a different kind (time into a date-only format, or a date into
 *   a time-only format) switches to the recognised format.
 * - Percent cells use automatic percent entry: typing 5 stores 0.05 (numbers
 *   whose magnitude is below 1 are taken as-is, so 0.5 stays 50%).
 * - Text typed into a formatted cell keeps the format (its text section, if
 *   any, still applies).
 */
export function resolveTypedInput(
  raw: string | number | boolean,
  currentFa?: string | null,
  opts: ParseOptions = {}
): TypedCellValue {
  if (isTextFormat(currentFa)) {
    return { v: String(raw), fa: "@", t: "s" };
  }
  // a cell is edited as it is shown, so its format tells 3/4 from 4/3
  const parsed = parseInput(raw, {
    ...formatDateStyle(currentFa),
    ...opts,
  });
  const keep = !isGeneralFormat(currentFa);
  const cur = currentFa as string;

  switch (parsed.type) {
    case "boolean":
      return { v: parsed.v, fa: keep ? cur : GENERAL, t: "b" };
    case "error":
      return { v: parsed.v, fa: keep ? cur : GENERAL, t: "e" };
    case "text":
      return { v: parsed.v, fa: keep ? cur : GENERAL, t: "g" };
    default:
      break;
  }

  if (!keep) {
    return {
      v: parsed.v,
      fa: parsed.fa,
      t: parsed.type === "date" ? "d" : "n",
    };
  }

  const curIsDate = formatHasDate(cur) || formatHasTime(cur);
  let { v } = parsed;
  let fa = cur;

  if (parsed.type === "date" && curIsDate) {
    const typedTimeOnly = v < 1 && !formatHasDate(parsed.fa);
    const typedHasDate = formatHasDate(parsed.fa);
    if (
      (typedTimeOnly && !formatHasTime(cur)) ||
      (typedHasDate && !formatHasDate(cur))
    ) {
      fa = parsed.fa;
    }
  } else if (
    typeof raw === "string" &&
    parsed.type === "number" &&
    isPercentFormat(cur) &&
    !isPercentFormat(parsed.fa)
  ) {
    // Automatic percent entry (typed text only, not programmatic numbers).
    if (Math.abs(v) >= 1) v = Number((v / 100).toPrecision(MAX_DIGITS));
  }

  return { v, fa, t: formatHasDate(fa) || formatHasTime(fa) ? "d" : "n" };
}
