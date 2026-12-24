/**
 * What core asks the number format engine (utils.numberFormat of formulajs,
 * which TEXT uses too), with the names and separators set for the workbook.
 */
import { utils } from "@lofcz/formulajs";
import { formatWan, isWanFormat } from "./wanFormat";

const {
  chooseSection,
  describeFormat,
  formatGeneral,
  formatNumber,
  parseSection,
  readFormat,
  splitSections,
} = utils.numberFormat;

/* Text of a cell that a number format shows as the number it spells */
const NUMERIC_TEXT = /^\s*[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?\s*$/;

/** What Excel shows for a date the calendar does not have. */
const NO_DATE = "#####";

const DEFAULT_SEPARATORS = { decimal: ".", group: "," };

/** Replaced and not changed, so that a formula parser can keep it. */
let settings = { separators: DEFAULT_SEPARATORS };

/**
 * What Excel stores as formats 14 and 22 is the short date of the system,
 * whatever its code says; null shows the American code.
 */
let shortDate = null;

const codeOf = (code) =>
  shortDate && /^m\/d\/yyyy(?: h:mm)?$/i.test(code)
    ? shortDate + code.slice("m/d/yyyy".length)
    : code;

function serialOf(date, date1904) {
  const day = Date.UTC(
    date.getFullYear(),
    date.getMonth(),
    date.getDate(),
    date.getHours(),
    date.getMinutes(),
    date.getSeconds(),
    date.getMilliseconds()
  );
  const serial = (day - Date.UTC(1899, 11, 31)) / 86400000;
  if (date1904) return serial - 1461;
  return serial >= 60 ? serial + 1 : serial;
}

/** "9:30" or "9:30 PM" as a part of a day, null for another text. */
function timeOf(text) {
  const m = /^(\d{1,2}):(\d{1,2})(?:\s?(AM|PM))?$/i.exec(text);
  if (!m) return null;
  let hours = Number(m[1]);
  const minutes = Number(m[2]);
  if (minutes > 59 || (m[3] ? hours < 1 || hours > 12 : hours > 23))
    return null;
  if (m[3]) hours = (hours % 12) + (/pm/i.test(m[3]) ? 12 : 0);
  return (hours * 60 + minutes) / 1440;
}

/** The number a text stands for in the format, else null. */
function numberIn(format, text) {
  // "00123" in a text cell stays as it is
  if (format.textOnly) return null;
  if (NUMERIC_TEXT.test(text)) return Number(text);
  return format.numbers[0].kind === "date" ? timeOf(text) : null;
}

const isPlainGeneral = (section) =>
  section?.kind === "general" && section.tokens.length === 1;

/**
 * A value shown with a format code, null for a date the calendar does not
 * have; throws when the code is not valid.
 */
function text(code, value, options = {}) {
  if (isWanFormat(code)) return formatWan(code, value);
  let v = value;
  let fmt = codeOf(code);
  if (v instanceof Date) {
    v = serialOf(v, options.date1904);
    if (/^general$/i.test(code)) fmt = "m/d/yy";
  }
  if (v === "" || v === null || v === undefined) return "";
  const read = readFormat(fmt);
  if (typeof v === "string") {
    const n = numberIn(read, v);
    // General shows a text as it is, also "1.50"
    if (n !== null && isPlainGeneral(chooseSection(read.numbers, n)?.section))
      return v;
    if (n !== null) v = n;
  } else if (typeof v === "number" && !Number.isFinite(v)) v = String(v);
  return formatNumber(fmt, v, { ...settings, ...options });
}

/** The first section of a code; null when it is not valid. */
function firstSection(code) {
  try {
    return parseSection(splitSections(codeOf(code))[0]);
  } catch {
    return null;
  }
}

/** The section that shows a value; null when no condition is met. */
function sectionFor(code, value) {
  const read = readFormat(codeOf(code));
  const n = typeof value === "string" ? numberIn(read, value) : value;
  return typeof n === "number"
    ? (chooseSection(read.numbers, n)?.section ?? null)
    : read.text;
}

export default {
  text,
  format: (code, value, options) => text(code, value, options) ?? NO_DATE,
  firstSection,
  sectionFor,
  describe: (code) => describeFormat(codeOf(code)),
  isValid: utils.numberFormat.isValid,
  split: splitSections,
  general: (value) => formatGeneral(value, { separators: settings.separators }),
  /** Whether any section of a code shows a date or a time. */
  is_date(code) {
    try {
      return splitSections(code).some((s) => parseSection(s).kind === "date");
    } catch {
      return false;
    }
  },
  /** Months [initial, short, long] and days [short, long] of the workbook. */
  set_names(names) {
    settings = { ...settings };
    if (names?.months?.length === 12) settings.months = names.months;
    if (names?.days?.length === 7) settings.days = names.days;
    if (names?.locale !== undefined)
      settings.locale = names.locale || undefined;
  },
  set_separators(separators) {
    settings = {
      ...settings,
      separators: {
        decimal: separators?.decimal || DEFAULT_SEPARATORS.decimal,
        group: separators?.group ?? DEFAULT_SEPARATORS.group,
      },
    };
  },
  set_short_date(code) {
    shortDate = code;
  },
  get_separators: () => ({ ...settings.separators }),
  settings: () => settings,
};
