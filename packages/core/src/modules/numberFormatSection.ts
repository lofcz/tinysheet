/**
 * One section of a number format code: reading it into tokens and showing a
 * value with it (ECMA-376 Part 1, 18.8.31, with Excel's behaviour where the
 * specification is silent).
 *
 * Numbers are laid out from their 15 significant decimal digits, never from
 * binary arithmetic, so scaling (percent, thousands) and rounding are exact.
 */

type DatePart = "y" | "m" | "d" | "h" | "s" | "e" | "b" | "g";

export type SectionToken =
  | { t: "lit"; v: string }
  /** 0, # or ? */
  | { t: "ph"; v: string }
  /** a digit 1-9: a literal, or part of a fixed denominator */
  | { t: "digit"; v: string }
  | { t: "dot" }
  | { t: "comma" }
  | { t: "percent" }
  | { t: "slash" }
  | { t: "exp"; plus: boolean }
  | { t: "general" }
  | { t: "text" }
  | { t: "date"; part: DatePart; len: number }
  | { t: "elapsed"; part: "h" | "m" | "s"; len: number }
  /** fractional seconds, len digits */
  | { t: "fraction"; len: number }
  | { t: "ampm"; v: string }
  /** B1 (Gregorian) and B2 (Hijri) calendars */
  | { t: "calendar"; hijri: boolean }
  /** not valid in a format code */
  | { t: "bad"; v: string };

export type SectionCondition = { op: string; limit: number };

export type FormatSection = {
  source: string;
  tokens: SectionToken[];
  condition: SectionCondition | null;
  kind:
    | "date"
    | "general"
    | "fraction"
    | "scientific"
    | "number"
    | "text"
    | "literal";
  /** first thing in the code that Excel does not accept */
  error: string | null;
};

export type SectionEnv = {
  /** [initial, short, long] of the 12 months */
  months: string[][];
  /** [short, long] of the 7 days, Sunday first */
  days: string[][];
  separators: { decimal: string; group: string };
  date1904: boolean;
  general: (v: number) => string;
  /** calendar date of a whole serial number, null outside Excel's range */
  calendar: (
    serial: number,
    hijri: boolean
  ) => { y: number; m: number; d: number; weekday: number } | null;
};

const CONDITION_RE =
  /^\[(<=|>=|<>|<|>|=)\s*([-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?)\s*\]$/;
/**
 * Characters shown as they are without quotes or a backslash: punctuation and
 * the letters and signs of common currencies. Any other one is not valid.
 */
const LITERALS = new Set(
  "Ω¤฿Bsr₵₡₫ƒFtR.₭k£₤Lm₥₦₱PQSp৲৳$/〒₮₩¥NT￥zł₴₪៛руб€₹＄,-+():!^&'~{}<>=acfijloquvwxednAh?￡KMOGDCVEHWUbZXгн "
);

/** The value a condition can be read from the brackets of a section. */
function lex(source: string) {
  const tokens: SectionToken[] = [];
  let condition: SectionCondition | null = null;
  let digitsSeen = false;
  const n = source.length;
  let i = 0;
  while (i < n) {
    const c = source[i];
    if (c === '"') {
      let end = source.indexOf('"', i + 1);
      if (end < 0) end = n;
      tokens.push({ t: "lit", v: source.slice(i + 1, end) });
      i = end + 1;
    } else if (c === "\\" || c === "_" || c === "*") {
      const next = String.fromCodePoint(source.codePointAt(i + 1) ?? 32);
      if (c === "\\" && i + 1 < n) tokens.push({ t: "lit", v: next });
      // the space as wide as the next character; a fill shows nothing here
      if (c === "_") tokens.push({ t: "lit", v: " " });
      i += 1 + next.length;
    } else if (c === "[") {
      const end = source.indexOf("]", i);
      if (end < 0) {
        tokens.push({ t: "bad", v: source.slice(i) });
        break;
      }
      const block = source.slice(i, end + 1);
      const elapsed = /^\[(h+|m+|s+)\]$/i.exec(block);
      const limit = CONDITION_RE.exec(block);
      if (elapsed) {
        const len = elapsed[1].length;
        const part = elapsed[1][0].toLowerCase() as "h" | "m" | "s";
        tokens.push(
          len <= 2 ? { t: "elapsed", part, len } : { t: "bad", v: block }
        );
      } else if (limit) {
        condition = condition ?? { op: limit[1], limit: Number(limit[2]) };
      } else if (block[1] === "$") {
        const symbol = block.slice(2, -1).split("-")[0];
        if (symbol) tokens.push({ t: "lit", v: symbol });
      }
      i = end + 1;
    } else if (/^general/i.test(source.slice(i, i + 7))) {
      tokens.push({ t: "general" });
      i += 7;
    } else if (/^am\/pm/i.test(source.slice(i, i + 5))) {
      tokens.push({ t: "ampm", v: "AM/PM" });
      i += 5;
    } else if (/^a\/p/i.test(source.slice(i, i + 3))) {
      tokens.push({ t: "ampm", v: source.slice(i, i + 3) });
      i += 3;
    } else if (source.startsWith("上午/下午", i)) {
      tokens.push({ t: "ampm", v: "上午/下午" });
      i += 5;
    } else if (c === "0" || c === "#" || c === "?") {
      tokens.push({ t: "ph", v: c });
      digitsSeen = true;
      i += 1;
    } else if (/[eE]/.test(c) && digitsSeen && /[-+]/.test(source[i + 1])) {
      tokens.push({ t: "exp", plus: source[i + 1] === "+" });
      i += 2;
    } else if (/[bB]/.test(c) && /[12]/.test(source[i + 1] ?? "")) {
      tokens.push({ t: "calendar", hijri: source[i + 1] === "2" });
      i += 2;
    } else if (/[ymdhsebYMDHSEBg]/.test(c)) {
      const part = c.toLowerCase();
      let end = i + 1;
      while (end < n && source[end].toLowerCase() === part) end += 1;
      tokens.push({ t: "date", part: part as DatePart, len: end - i });
      i = end;
    } else if (c === ".") {
      tokens.push({ t: "dot" });
      i += 1;
    } else if (c === ",") {
      tokens.push({ t: "comma" });
      i += 1;
    } else if (c === "%") {
      tokens.push({ t: "percent" });
      i += 1;
    } else if (c === "/") {
      tokens.push({ t: "slash" });
      i += 1;
    } else if (c === "@") {
      tokens.push({ t: "text" });
      i += 1;
    } else if (c >= "1" && c <= "9") {
      tokens.push({ t: "digit", v: c });
      i += 1;
    } else {
      const char = String.fromCodePoint(source.codePointAt(i)!);
      const ok = c !== "G" && LITERALS.has(char);
      tokens.push(ok ? { t: "lit", v: char } : { t: "bad", v: char });
      i += char.length;
    }
  }
  return { tokens, condition };
}

function isDateToken(token: SectionToken) {
  return (
    token.t === "date" ||
    token.t === "elapsed" ||
    token.t === "ampm" ||
    token.t === "calendar"
  );
}

/** In a date a point followed by zeros is fractions of a second. */
function readFractions(tokens: SectionToken[]): SectionToken[] {
  const out: SectionToken[] = [];
  for (let i = 0; i < tokens.length; i += 1) {
    const token = tokens[i];
    if (token.t === "dot") {
      let len = 0;
      for (;;) {
        const next = tokens[i + 1 + len];
        if (next?.t !== "ph" || next.v !== "0") break;
        len += 1;
      }
      if (len > 0) {
        out.push({ t: "fraction", len });
        i += len;
      } else out.push({ t: "lit", v: "." });
    } else if (token.t === "comma") out.push({ t: "lit", v: "," });
    else if (token.t === "slash") out.push({ t: "lit", v: "/" });
    else if (token.t === "digit") out.push({ t: "lit", v: token.v });
    else out.push(token);
  }
  return out;
}

function dateError(tokens: SectionToken[]): string | null {
  for (let i = 0; i < tokens.length; i += 1) {
    const token = tokens[i];
    switch (token.t) {
      case "date":
        if ((token.part === "h" || token.part === "s") && token.len > 2)
          return token.part.repeat(token.len);
        break;
      case "fraction":
        // Excel keeps milliseconds at most
        if (token.len > 3) return `.${"0".repeat(token.len)}`;
        break;
      case "ph":
        return token.v;
      case "percent":
        return "%";
      case "exp":
        return "E";
      default:
        break;
    }
  }
  return null;
}

/** Index of the slash of a fraction ("# ?/?", "?/8"), or -1. */
function fractionSlash(tokens: SectionToken[]) {
  const slash = tokens.findIndex((x) => x.t === "slash");
  if (slash < 0) return -1;
  const before = tokens.slice(0, slash);
  const after = tokens.slice(slash + 1).find((x) => !isSpace(x));
  if (before.some((x) => x.t === "dot" || x.t === "exp")) return -1;
  let left = slash - 1;
  while (left >= 0 && isSpace(tokens[left])) left -= 1;
  return tokens[left]?.t === "ph" && (after?.t === "ph" || after?.t === "digit")
    ? slash
    : -1;
}

function isSpace(token: SectionToken) {
  return token.t === "lit" && /^ *$/.test(token.v);
}

function compile(source: string): FormatSection {
  const read = lex(source);
  let { tokens } = read;
  const has = (t: SectionToken["t"]) => tokens.some((x) => x.t === t);
  let kind: FormatSection["kind"] = "literal";
  let error: string | null = null;
  if (tokens.some(isDateToken)) {
    kind = "date";
    tokens = readFractions(tokens);
    error = dateError(tokens);
  } else if (has("general")) kind = "general";
  else if (fractionSlash(tokens) >= 0) kind = "fraction";
  else if (has("exp")) kind = "scientific";
  else if (has("ph")) kind = "number";
  else if (has("text")) kind = "text";
  const bad = tokens.find((x) => x.t === "bad");
  if (bad?.t === "bad") error = bad.v;
  return { source, tokens, condition: read.condition, kind, error };
}

/** Codes come from files, so the cache is bounded in count and in size. */
const CACHE_SIZE = 500;
const CACHED_LENGTH = 1000;
const cache = new Map<string, FormatSection>();

export function parseSection(source: string): FormatSection {
  const hit = cache.get(source);
  if (hit) return hit;
  const section = compile(source);
  if (source.length <= CACHED_LENGTH) {
    if (cache.size >= CACHE_SIZE) cache.clear();
    cache.set(source, section);
  }
  return section;
}

/* ------------------------------------------------------------------ */
/* Decimal digits                                                      */
/* ------------------------------------------------------------------ */

/** 0.digits × 10^exp; digits has no leading or trailing zero ("" is 0). */
type Decimal = { digits: string; exp: number };

const SIGNIFICANT = 15;

function toDecimal(v: number): Decimal {
  if (v === 0) return { digits: "", exp: 0 };
  const [mantissa, exp] = Math.abs(v)
    .toExponential(SIGNIFICANT - 1)
    .split("e");
  return {
    digits: mantissa.replace(".", "").replace(/0+$/, ""),
    exp: Number(exp) + 1,
  };
}

/** Rounded half away from zero to that many decimals (may be negative). */
function roundDecimal(x: Decimal, decimals: number): Decimal {
  const keep = x.exp + decimals;
  if (keep >= x.digits.length) return x;
  if (keep < 0 || x.digits === "") return { digits: "", exp: 0 };
  const up = x.digits[keep] >= "5";
  let head = x.digits.slice(0, keep);
  if (!up) {
    head = head.replace(/0+$/, "");
    return { digits: head, exp: head ? x.exp : 0 };
  }
  head = head.replace(/9+$/, "");
  if (head === "") return { digits: "1", exp: x.exp + 1 };
  const last = head.length - 1;
  return {
    digits: head.slice(0, last) + (Number(head[last]) + 1),
    exp: x.exp,
  };
}

function integerDigits(x: Decimal) {
  return x.exp > 0 ? x.digits.slice(0, x.exp).padEnd(x.exp, "0") : "";
}

function fractionDigits(x: Decimal) {
  if (x.digits === "") return "";
  return x.exp > 0
    ? x.digits.slice(x.exp)
    : "0".repeat(Math.max(0, -x.exp)) + x.digits;
}

/* ------------------------------------------------------------------ */
/* Digits in placeholders                                              */
/* ------------------------------------------------------------------ */

function literalText(token: SectionToken): string {
  switch (token.t) {
    case "lit":
    case "digit":
      return token.v;
    case "dot":
      return ".";
    case "slash":
      return "/";
    case "percent":
      return "%";
    default:
      return "";
  }
}

/**
 * Whole-number digits in the placeholders of tokens, right aligned; the
 * first placeholder takes the digits that have no placeholder of their own.
 */
function fillInteger(
  tokens: SectionToken[],
  digits: string,
  group: string | null
): string {
  let left = countPlaceholders(tokens);
  let out = "";
  const separator = (position: number, blank: boolean) => {
    if (group === null || position === 0 || position % 3 !== 0) return "";
    return blank ? " " : group;
  };
  let first = true;
  tokens.forEach((token) => {
    if (token.t !== "ph") {
      out += literalText(token);
      return;
    }
    left -= 1;
    if (first) {
      first = false;
      for (let p = digits.length - 1; p > left; p -= 1)
        out += digits[digits.length - 1 - p] + separator(p, false);
    }
    if (left < digits.length)
      out += digits[digits.length - 1 - left] + separator(left, false);
    else if (token.v === "0") out += "0" + separator(left, false);
    else if (token.v === "?") out += " " + separator(left, true);
  });
  return out;
}

/** Digits after the decimal point in the placeholders of tokens. */
function fillFraction(tokens: SectionToken[], digits: string): string {
  let out = "";
  let k = 0;
  tokens.forEach((x) => {
    if (x.t !== "ph") {
      out += literalText(x);
      return;
    }
    if (k < digits.length) out += digits[k];
    else if (x.v === "?") out += " ";
    else if (x.v === "0") out += "0";
    k += 1;
  });
  return out;
}

function countPlaceholders(tokens: SectionToken[]) {
  return tokens.reduce((n, x) => n + (x.t === "ph" ? 1 : 0), 0);
}

/** Thousands separators and scaling commas of the whole-number part. */
function readCommas(tokens: SectionToken[], point: number) {
  const end = point < 0 ? tokens.length : point;
  let last = -1;
  let lastInteger = -1;
  tokens.forEach((x, i) => {
    if (x.t !== "ph") return;
    last = i;
    if (i < end) lastInteger = i;
  });
  let group = false;
  let thousands = 0;
  const first = tokens.findIndex((x) => x.t === "ph");
  tokens.forEach((x, i) => {
    if (x.t !== "comma") return;
    if (i > last || (i > lastInteger && i < end)) thousands += 1;
    else if (i < end && i > first) group = true;
  });
  return { group, thousands };
}

/* ------------------------------------------------------------------ */
/* Numbers                                                             */
/* ------------------------------------------------------------------ */

function shownNumber(section: FormatSection, v: number, env: SectionEnv) {
  const { tokens } = section;
  const point = tokens.findIndex((x) => x.t === "dot");
  const { group, thousands } = readCommas(tokens, point);
  const percents = tokens.filter((x) => x.t === "percent").length;
  const scaled = toDecimal(v);
  if (scaled.digits) scaled.exp += 2 * percents - 3 * thousands;
  const whole = point < 0 ? tokens : tokens.slice(0, point);
  const rest = point < 0 ? [] : tokens.slice(point + 1);
  const x = roundDecimal(scaled, countPlaceholders(rest));
  const digits = integerDigits(x);
  let text = fillInteger(whole, digits, group ? env.separators.group : null);
  if (point >= 0) {
    // ".00" has no placeholder before the point: the digits go in front of it
    if (countPlaceholders(whole) === 0) text += digits;
    text += env.separators.decimal + fillFraction(rest, fractionDigits(x));
  }
  return { text, zero: x.digits === "" };
}

function shownScientific(section: FormatSection, v: number, env: SectionEnv) {
  const { tokens } = section;
  const e = tokens.findIndex((x) => x.t === "exp");
  const mark = tokens[e] as { t: "exp"; plus: boolean };
  const mantissa = tokens.slice(0, e);
  const point = mantissa.findIndex((x) => x.t === "dot");
  const whole = point < 0 ? mantissa : mantissa.slice(0, point);
  const rest = point < 0 ? [] : mantissa.slice(point + 1);
  const decimals = countPlaceholders(rest);
  // the exponent is a multiple of the whole-number placeholders
  const step = Math.max(1, countPlaceholders(whole));
  const value = toDecimal(v);
  let exponent = 0;
  let x = value;
  if (value.digits) {
    exponent = Math.floor((value.exp - 1) / step) * step;
    x = roundDecimal(
      { digits: value.digits, exp: value.exp - exponent },
      decimals
    );
    if (x.exp > step) {
      exponent += step;
      x = { digits: x.digits, exp: x.exp - step };
    }
  }
  const digits = integerDigits(x);
  let text = fillInteger(whole, digits, null);
  if (point >= 0) {
    if (countPlaceholders(whole) === 0) text += digits;
    text += env.separators.decimal + fillFraction(rest, fractionDigits(x));
  }
  text += "E";
  if (exponent < 0) text += "-";
  else if (mark.plus) text += "+";
  const shown = exponent === 0 ? "" : String(Math.abs(exponent));
  text += fillInteger(tokens.slice(e + 1), shown, null);
  return { text, zero: x.digits === "" };
}

/* ------------------------------------------------------------------ */
/* Fractions                                                           */
/* ------------------------------------------------------------------ */

/**
 * The fraction Excel shows for x >= 0 with a denominator of at most limit:
 * the last convergent of the continued fraction (in doubles) that fits. It is
 * not always the closest one, 1.3 is 1 1/3 in "# ?/?" and not 1 2/7.
 */
export function excelFraction(x: number, limit: number): [number, number] {
  let [p0, q0, p1, q1] = [0, 1, 1, 0];
  let rest = x;
  for (;;) {
    const a = Math.floor(rest);
    const p2 = a * p1 + p0;
    const q2 = a * q1 + q0;
    if (q2 > limit) return [p1, q1];
    if (rest - a < 0.00000005 || q2 === limit) return [p2, q2];
    rest = 1 / (rest - a);
    [p0, q0, p1, q1] = [p1, q1, p2, q2];
  }
}

/** Denominators of up to 7 digits, as many as Excel can hold apart. */
const MAX_DENOMINATOR_DIGITS = 7;

function shownFraction(section: FormatSection, v: number, env: SectionEnv) {
  const { tokens } = section;
  const slash = fractionSlash(tokens);
  let numStart = slash;
  while (numStart > 0 && isSpace(tokens[numStart - 1])) numStart -= 1;
  const numEnd = numStart;
  while (numStart > 0 && tokens[numStart - 1].t === "ph") numStart -= 1;
  let denStart = slash + 1;
  while (isSpace(tokens[denStart])) denStart += 1;
  let denEnd = denStart;
  const fixed = tokens[denStart].t === "digit";
  while (tokens[denEnd]?.t === "ph" || (fixed && tokens[denEnd]?.t === "digit"))
    denEnd += 1;

  const whole = tokens.slice(0, numStart);
  const mixed = countPlaceholders(whole) > 0;
  const group = readCommas(whole, -1).group ? env.separators.group : null;
  const numerator = tokens.slice(numStart, numEnd);
  const denominator = tokens.slice(denStart, denEnd);
  const text = (list: SectionToken[]) => list.map(literalText).join("");

  const x = Number(Math.abs(v).toPrecision(SIGNIFICANT));
  const digitsOf = (n: number) => integerDigits(toDecimal(n));
  let num: number;
  let den: number;
  const denominatorText = denominator
    .map((y) => (y.t === "ph" || y.t === "digit" ? y.v : ""))
    .join("");
  if (fixed) {
    den = Number(denominatorText.replace(/[#?]/g, "0"));
    num = Math.round(Number((x * den).toPrecision(SIGNIFICANT)));
  } else {
    const digits = Math.min(denominator.length, MAX_DENOMINATOR_DIGITS);
    [num, den] = excelFraction(x, 10 ** digits - 1);
  }
  let integer = "";
  if (mixed) {
    integer = digitsOf(Math.floor(num / den));
    num %= den;
  }

  const zero = num === 0 && (!mixed || integer === "");
  const between = text(tokens.slice(numEnd, slash));
  const behind = text(tokens.slice(slash + 1, denStart));
  // "# ?/?????" keeps as much room for the numerator as for the denominator
  const flexible = [...numerator, ...denominator].every(
    (y) => y.t === "ph" && y.v === "?"
  );
  const width = Math.min(
    Math.max(numerator.length, denominator.length),
    MAX_DENOMINATOR_DIGITS
  );
  let out: string;
  if (
    mixed &&
    num === 0 &&
    !numerator.some((y) => y.t === "ph" && y.v === "0")
  ) {
    const blank = fixed
      ? numerator.length + denominatorText.length
      : 2 * (flexible ? width : denominator.length);
    out = " ".repeat(blank + 1 + between.length + behind.length);
  } else {
    const digits = digitsOf(num);
    const shown = fillInteger(numerator, digits, null);
    out = mixed && flexible ? digits.padStart(width) : shown;
    // a fraction always shows its numerator: "?/?" of 0 is "0/1"
    if (num === 0) out = shown.replace(/ $/, "0") || "0";
    out += `${between}/${behind}`;
    if (fixed) out += denominatorText.replace(/[#?]/g, "0");
    else {
      const zeros =
        denominatorText.length - denominatorText.replace(/0/g, "").length;
      const spaces = denominatorText.replace(/#/g, "").length;
      out += String(den)
        .padStart(zeros, "0")
        .padEnd(mixed && flexible ? width : spaces);
    }
  }
  const integerShown =
    integer === "" && num === 0 && mixed
      ? fillInteger(whole, "0", group)
      : fillInteger(whole, integer, group);
  return { text: integerShown + out + text(tokens.slice(denEnd)), zero };
}

/* ------------------------------------------------------------------ */
/* Dates and times                                                     */
/* ------------------------------------------------------------------ */

const SECONDS_PER_DAY = 86400;
/** First serial number after 9999-12-31. */
const MAX_SERIAL = 2958466;

/** v × factor rounded half up on the exact value of the double v >= 0. */
function roundExact(v: number, factor: number): number {
  const product = v * factor;
  const floor = Math.floor(product);
  const rest = product - floor;
  if (rest < 0.4 || rest > 0.6) return Math.round(product);
  // near a tie the product itself is rounded: compare exactly
  let denominator = 1;
  let numerator = v;
  while (!Number.isInteger(numerator)) {
    numerator *= 2;
    denominator *= 2;
  }
  const twice = BigInt(numerator) * BigInt(factor) * BigInt(2);
  return twice >= BigInt(2 * floor + 1) * BigInt(denominator)
    ? floor + 1
    : floor;
}

/** The m of "h:mm" and "mm:ss" is minutes, any other one is a month. */
function isMinutes(tokens: SectionToken[], index: number) {
  for (let i = index - 1; i >= 0; i -= 1) {
    const x = tokens[i];
    if (isDateToken(x)) {
      if ((x.t === "date" || x.t === "elapsed") && x.part === "h") return true;
      break;
    }
  }
  for (let i = index + 1; i < tokens.length; i += 1) {
    const x = tokens[i];
    if (x.t === "fraction") return true;
    if (isDateToken(x))
      return (x.t === "date" || x.t === "elapsed") && x.part === "s";
  }
  return false;
}

function pad(v: number, length: number) {
  return String(v).padStart(length, "0");
}

function shownDate(section: FormatSection, v: number, env: SectionEnv) {
  const { tokens } = section;
  if (v < 0) return "";
  const limit = env.date1904 ? MAX_SERIAL - 1462 : MAX_SERIAL;
  if (v >= limit) return "#####";
  let digits = 0;
  let twelveHours = false;
  let hijri = false;
  tokens.forEach((x) => {
    if (x.t === "fraction") digits = Math.max(digits, x.len);
    if (x.t === "ampm") twelveHours = true;
    if (x.t === "calendar") hijri = x.hijri;
  });
  // the time is rounded once, to the smallest unit shown (seconds at least)
  const perSecond = 10 ** digits;
  const units =
    digits > 0
      ? roundExact(v, SECONDS_PER_DAY * perSecond)
      : // Excel shows 12:00:59.5 as 12:00:59
        Math.ceil(v * SECONDS_PER_DAY - 0.500001);
  const seconds = Math.floor(units / perSecond);
  const subseconds = pad(units % perSecond, digits);
  const serial = Math.floor(seconds / SECONDS_PER_DAY);
  const date = env.calendar(serial + (env.date1904 ? 1462 : 0), hijri);
  if (date === null) return "#####";
  const hours = Math.floor(seconds / 3600) % 24;
  const minutes = Math.floor(seconds / 60) % 60;

  return tokens
    .map((x, i) => {
      switch (x.t) {
        case "fraction":
          return `.${subseconds.slice(0, x.len)}`;
        case "elapsed": {
          const unit = { h: 3600, m: 60, s: 1 }[x.part];
          return pad(Math.floor(seconds / unit), x.len);
        }
        case "ampm":
          return shownHalf(x.v, hours >= 12);
        case "text":
          return env.general(v);
        case "date":
          break;
        default:
          return literalText(x);
      }
      const { part, len } = x;
      switch (part) {
        case "y":
          return len <= 2 ? pad(date.y % 100, 2) : pad(date.y % 10000, 4);
        case "b":
          return len <= 2
            ? pad((date.y + 543) % 100, 2)
            : pad((date.y + 543) % 10000, 4);
        case "e":
          return String(date.y);
        case "m":
          if (len <= 2)
            return pad(isMinutes(tokens, i) ? minutes : date.m, len);
          if (len === 3) return env.months[date.m - 1][1];
          return env.months[date.m - 1][len === 5 ? 0 : 2];
        case "d":
          if (len <= 2) return pad(date.d, len);
          return env.days[date.weekday][len === 3 ? 0 : 1];
        case "h":
          return pad(twelveHours ? ((hours + 11) % 12) + 1 : hours, len);
        case "s":
          return pad(seconds % 60, len);
        default:
          // eras exist in the Japanese calendar only
          return "";
      }
    })
    .join("");
}

function shownHalf(token: string, afternoon: boolean) {
  if (token === "AM/PM") return afternoon ? "PM" : "AM";
  if (token === "上午/下午") return afternoon ? "下午" : "上午";
  // A/P keeps the letters as they are written
  return afternoon ? (token[0] === "a" ? "p" : "P") : token[0];
}

/** What a section shows of a date: its date and time parts, their order. */
export function describeDateSection(section: FormatSection): {
  date: boolean;
  time: boolean;
  /** day before month; undefined when it has not both as numbers */
  dayFirst?: boolean;
} {
  const out: ReturnType<typeof describeDateSection> = {
    date: false,
    time: false,
  };
  if (section.kind !== "date") return out;
  let day = -1;
  let month = -1;
  section.tokens.forEach((x, i) => {
    if (x.t === "elapsed" || x.t === "ampm" || x.t === "fraction")
      out.time = true;
    if (x.t !== "date") return;
    const { part, len } = x;
    const minutes = part === "m" && len <= 2 && isMinutes(section.tokens, i);
    if (part === "h" || part === "s" || minutes) {
      out.time = true;
      return;
    }
    out.date = true;
    if (part === "d" && len <= 2 && day < 0) day = i;
    if (part === "m" && len <= 2 && month < 0) month = i;
  });
  if (day >= 0 && month >= 0) out.dayFirst = day < month;
  return out;
}

/* ------------------------------------------------------------------ */
/* A value in a section                                                */
/* ------------------------------------------------------------------ */

/**
 * A number shown with one section. signed is false when the section is for
 * negative numbers only and so writes the sign itself. Throws when the code
 * is not valid.
 */
export function formatNumberSection(
  section: FormatSection,
  v: number,
  signed: boolean,
  env: SectionEnv
): string {
  if (section.error !== null)
    throw new Error(
      `invalid format code |${section.source}| at ${section.error}`
    );
  const { tokens, kind } = section;
  let shown: { text: string; zero: boolean };
  switch (kind) {
    case "date":
      return shownDate(section, v, env);
    case "literal":
      return tokens.map(literalText).join("");
    case "general":
    case "text": {
      const general = env.general(Math.abs(v));
      const text = tokens
        .map((x) =>
          x.t === "general" || x.t === "text" ? general : literalText(x)
        )
        .join("");
      shown = { text, zero: v === 0 };
      break;
    }
    case "fraction":
      shown = shownFraction(section, v, env);
      break;
    case "scientific":
      shown = shownScientific(section, v, env);
      break;
    default:
      shown = shownNumber(section, v, env);
      break;
  }
  return v < 0 && signed && !shown.zero ? `-${shown.text}` : shown.text;
}

/** Text shown with a text section; other sections leave it as it is. */
export function formatTextSection(section: FormatSection, v: string): string {
  if (section.error !== null)
    throw new Error(
      `invalid format code |${section.source}| at ${section.error}`
    );
  const { kind, tokens } = section;
  if (kind !== "text" && kind !== "literal" && kind !== "general") return v;
  return tokens
    .map((x) => (x.t === "text" || x.t === "general" ? v : literalText(x)))
    .join("");
}

function meets(v: number, { op, limit }: SectionCondition) {
  switch (op) {
    case "=":
      return v === limit;
    case "<>":
      return v !== limit;
    case ">":
      return v > limit;
    case ">=":
      return v >= limit;
    case "<":
      return v < limit;
    default:
      return v <= limit;
  }
}

/** Whether only negative numbers (and zero) meet the condition. */
function onlyNegative({ op, limit }: SectionCondition) {
  return (
    (op[0] === "<" && op !== "<>" && limit <= 0) || (op === "=" && limit < 0)
  );
}

/** Whether every number that fails the condition is negative (or zero). */
function restNegative({ op, limit }: SectionCondition) {
  return op[0] === ">" && limit <= 0;
}

export type ChosenSection = { section: FormatSection; signed: boolean };

/**
 * The section that shows a number: the first one whose condition it meets.
 * Sections without conditions stand for positive, negative and zero. null
 * when there are conditions and the number meets none.
 */
export function chooseNumberSection(
  sections: FormatSection[],
  v: number
): ChosenSection | null {
  const [first, second, third] = sections;
  if (!second) {
    return !first.condition || meets(v, first.condition)
      ? {
          section: first,
          signed: !first.condition || !onlyNegative(first.condition),
        }
      : null;
  }
  if (first.condition) {
    if (meets(v, first.condition))
      return { section: first, signed: !onlyNegative(first.condition) };
  } else if (third ? v > 0 : v >= 0) return { section: first, signed: true };
  if (second.condition) {
    if (meets(v, second.condition))
      return { section: second, signed: !onlyNegative(second.condition) };
  } else if (v < 0 || (!third && first.condition)) {
    const negativeOnly =
      !first.condition || !!third || restNegative(first.condition);
    return { section: second, signed: !negativeOnly };
  }
  // the first section shows negative numbers when the second has a condition
  if (!third && !first.condition && v < 0)
    return { section: first, signed: true };
  return third ? { section: third, signed: true } : null;
}
