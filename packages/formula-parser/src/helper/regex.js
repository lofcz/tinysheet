/**
 * Regular expressions for the REGEX* functions: a PCRE2-flavoured parser and
 * a backtracking matcher that cannot hang. It reads patterns the way Excel
 * compiles them: Unicode-aware \d \w \s \b and POSIX classes, set operations
 * in character classes, and CR, LF or CR LF as line ends.
 *
 * The matcher tries alternatives in the order Perl does. A branch taken at a
 * text position either failed there before or is being explored already, so it
 * is never entered twice: matching is linear in pattern length x text length.
 * Back-references make the outcome depend on what was captured, which rules
 * the shortcut out; those patterns are held by the limit on steps alone, the
 * way PCRE2 has a match limit.
 */

const MAX_STEPS = 1e7;
const MAX_STEPS_WITH_REFERENCES = 1e6;
const MAX_PROGRAM = 70000;
const MAX_NESTING = 250;
const MAX_REPEAT = 65535;
const CACHE_SIZE = 100;

export class RegexError extends Error {}

function syntaxError(message) {
  return new RegexError(message);
}

/* -------------------------------------------------------------------------- */
/* Character sets                                                             */
/* -------------------------------------------------------------------------- */

const VERTICAL = "\\n\\x0b\\f\\r\\x85\\u2028\\u2029";
const HORIZONTAL =
  "\\t \\xa0\\u1680\\u180e\\u2000-\\u200a\\u202f\\u205f\\u3000";
const DIGIT = "\\p{Nd}";
const SPACE = "\\p{Z}" + HORIZONTAL + VERTICAL;
const WORD = "\\p{L}\\p{N}\\p{Mn}\\p{Pc}";
const LINE_END = "\\r\\n";

const VISIBLE = "\\p{L}\\p{M}\\p{N}\\p{P}\\p{S}\\p{Cf}";
const POSIX = {
  alnum: "[\\p{L}\\p{N}]",
  alpha: "\\p{L}",
  ascii: "[\\x00-\\x7f]",
  blank: "[" + HORIZONTAL + "]",
  cntrl: "\\p{Cc}",
  digit: DIGIT,
  graph: "(?![\\u061c\\u180e\\u2066-\\u2069])[" + VISIBLE + "]",
  lower: "\\p{Ll}",
  print: "(?![\\u061c\\u2066-\\u2069])[" + VISIBLE + "\\p{Zs}]",
  punct: "[\\p{P}$+<=>^`|~]",
  space: "[" + SPACE + "]",
  upper: "\\p{Lu}",
  word: "[" + WORD + "]",
  xdigit: "[0-9A-Fa-f\\uff10-\\uff19\\uff21-\\uff26\\uff41-\\uff46]",
};
// PCRE2's own properties; the others go by the names the host knows.
const PROPERTIES = {
  any: "\\p{Any}",
  "l&": "\\p{LC}",
  lc: "\\p{LC}",
  xan: "\\p{L}\\p{N}",
  xps: SPACE,
  xsp: SPACE,
  xuc: "$@`\\xa0-\\ud7ff\\u{e000}-\\u{10ffff}",
  xwd: WORD,
};

function escapeCodePoint(cp) {
  return "\\u{" + cp.toString(16) + "}";
}

/** Test of one character against a pattern for the host's RegExp. */
function charTest(pattern, negated, ignoreCase) {
  const re = new RegExp("^" + pattern + "$", ignoreCase ? "iu" : "u");
  return (ch) => re.test(ch) !== negated;
}

class CharSet {
  constructor(test) {
    this.test = test;
    this.known = new Uint8Array(1024);
    this.others = new Map();
  }

  has(cp) {
    if (cp < 1024) {
      if (this.known[cp] === 0) {
        this.known[cp] = this.test(String.fromCodePoint(cp)) ? 1 : 2;
      }
      return this.known[cp] === 1;
    }
    let found = this.others.get(cp);
    if (found === undefined) {
      found = this.test(String.fromCodePoint(cp));
      this.others.set(cp, found);
    }
    return found;
  }
}

const WORD_CHARS = new CharSet(charTest("[" + WORD + "]", false, false));

/* -------------------------------------------------------------------------- */
/* Parser                                                                     */
/* -------------------------------------------------------------------------- */

const LITERAL_ESCAPES = {
  a: 0x07,
  e: 0x1b,
  f: 0x0c,
  n: 0x0a,
  r: 0x0d,
  t: 0x09,
};
const SET_ESCAPES = {
  d: [DIGIT, false],
  D: [DIGIT, true],
  h: [HORIZONTAL, false],
  H: [HORIZONTAL, true],
  s: [SPACE, false],
  S: [SPACE, true],
  v: [VERTICAL, false],
  V: [VERTICAL, true],
  w: [WORD, false],
  W: [WORD, true],
};
const NAME = "[A-Za-z_\\u0080-\\uffff][\\w\\u0080-\\uffff]*";
const NAME_BEFORE_ANGLE = new RegExp("(" + NAME + ")>", "y");
const NAME_BEFORE_QUOTE = new RegExp("(" + NAME + ")'", "y");
const NAME_BEFORE_BRACE = new RegExp("(" + NAME + ")\\}", "y");
const NAME_BEFORE_PAREN = new RegExp("(" + NAME + ")\\)", "y");
const REPEAT = /\{ *(?:(\d+)(?: *(,) *(\d*))?|(,) *(\d+)) *\}/y;
const INLINE_FLAGS = /(\^?)([imsx]*)(?:-([imsx]+))?([:)])/y;
const POSIX_ITEM = /\[:(\^?)([a-z]+):\]/y;
const POSIX_LIKE = /([:.=])[^\]\\[]*\1\]/y;

class Parser {
  constructor(source, ignoreCase) {
    this.source = source;
    this.at = 0;
    this.flags = { i: ignoreCase, m: false, s: false, x: false, xx: false };
    this.groups = 0;
    this.names = new Map();
    this.references = [];
    this.depth = 0;
    this.quoted = false;
    this.lookarounds = 0;
    // Whether the pattern names CR or LF, see Matcher.advance.
    this.namesLineEnd = false;
  }

  parse() {
    const node = this.alternation();
    if (this.at < this.source.length) {
      throw syntaxError("unmatched )");
    }
    this.references.forEach((ref) => {
      if (ref.name !== undefined) {
        ref.group = this.names.get(ref.name);
      }
      if (!(ref.group >= 1 && ref.group <= this.groups)) {
        throw syntaxError("reference to a missing group");
      }
    });
    return node;
  }

  read(re) {
    re.lastIndex = this.at;
    const m = re.exec(this.source);
    if (m) {
      this.at = re.lastIndex;
    }
    return m;
  }

  accept(text) {
    if (!this.source.startsWith(text, this.at)) {
      return false;
    }
    this.at += text.length;
    return true;
  }

  expect(text) {
    if (!this.accept(text)) {
      throw syntaxError("missing " + text);
    }
  }

  codePoint() {
    const cp = this.source.codePointAt(this.at);
    if (cp === undefined) {
      throw syntaxError("unexpected end of pattern");
    }
    this.at += cp > 0xffff ? 2 : 1;
    return cp;
  }

  /** Skip what stands for nothing: \E, an empty \Q\E, comments, x blanks. */
  skip() {
    for (;;) {
      if (this.quoted) {
        if (!this.accept("\\E")) {
          return;
        }
        this.quoted = false;
      } else if (this.accept("\\Q")) {
        this.quoted = true;
      } else if (this.accept("(?#")) {
        const end = this.source.indexOf(")", this.at);
        if (end < 0) {
          throw syntaxError("missing ) after comment");
        }
        this.at = end + 1;
      } else if (this.flags.x && /[ \t-\r]/.test(this.source[this.at] || "")) {
        this.at += 1;
      } else if (this.flags.x && this.source[this.at] === "#") {
        const end = this.source.indexOf("\n", this.at);
        this.at = end < 0 ? this.source.length : end + 1;
      } else if (!this.accept("\\E")) {
        return;
      }
    }
  }

  /** Set of the characters inside (or outside) a host character class. */
  set(source, negated = false) {
    return {
      type: "set",
      set: new CharSet(charTest("[" + source + "]", negated, this.flags.i)),
    };
  }

  literal(cp) {
    const ch = String.fromCodePoint(cp);
    if (cp === 10 || cp === 13) {
      this.namesLineEnd = true;
    }
    if (this.flags.i && (cp > 0x7f || /[A-Za-z]/.test(ch))) {
      return this.set(escapeCodePoint(cp));
    }
    return { type: "char", cp };
  }

  alternation() {
    const outer = { ...this.flags };
    this.depth += 1;
    if (this.depth > MAX_NESTING) {
      throw syntaxError("parentheses are nested too deeply");
    }
    const options = [this.sequence()];
    while (!this.quoted && this.accept("|")) {
      options.push(this.sequence());
    }
    this.depth -= 1;
    this.flags = outer;
    return options.length === 1 ? options[0] : { type: "either", options };
  }

  sequence() {
    const items = [];
    for (;;) {
      this.skip();
      const ch = this.source[this.at];
      if (ch === undefined || (!this.quoted && (ch === "|" || ch === ")"))) {
        return { type: "sequence", items };
      }
      const atom = this.quoted ? this.literal(this.codePoint()) : this.atom();
      if (atom) {
        items.push(this.quantified(atom));
      }
    }
  }

  quantified(atom) {
    this.skip();
    if (this.quoted) {
      return atom;
    }
    let min;
    let max;
    if (this.accept("*")) {
      min = 0;
      max = Infinity;
    } else if (this.accept("+")) {
      min = 1;
      max = Infinity;
    } else if (this.accept("?")) {
      min = 0;
      max = 1;
    } else {
      const m = this.read(REPEAT);
      if (!m) {
        return atom;
      }
      min = Number(m[1] || 0);
      if (m[4]) max = Number(m[5]);
      else if (!m[2]) max = min;
      else max = m[3] ? Number(m[3]) : Infinity;
      if (min > MAX_REPEAT || (max !== Infinity && max > MAX_REPEAT)) {
        throw syntaxError("number too big in {} quantifier");
      }
      if (min > max) {
        throw syntaxError("numbers out of order in {} quantifier");
      }
    }
    if (atom.type === "keep") {
      throw syntaxError("quantifier does not follow a repeatable item");
    }
    const possessive = this.accept("+");
    const lazy = !possessive && this.accept("?");
    const repeat = { type: "repeat", body: atom, min, max, lazy };
    return possessive ? { type: "atomic", body: repeat } : repeat;
  }

  atom() {
    const cp = this.codePoint();
    switch (String.fromCodePoint(cp)) {
      case "(":
        return this.group();
      case "[":
        return this.characterClass();
      case "\\":
        return this.escape();
      case ".":
        return this.set(this.flags.s ? "" : LINE_END, true);
      case "^":
        return { type: "assert", kind: this.flags.m ? "lineStart" : "start" };
      case "$":
        return { type: "assert", kind: this.flags.m ? "lineEnd" : "lastLine" };
      case "*":
      case "+":
      case "?":
        throw syntaxError("quantifier does not follow a repeatable item");
      case "{":
        if (this.isRepeat(this.at - 1)) {
          throw syntaxError("quantifier does not follow a repeatable item");
        }
        return this.literal(cp);
      default:
        return this.literal(cp);
    }
  }

  group() {
    const wrap = (node) => {
      const isLook = node.type === "look" ? 1 : 0;
      this.lookarounds += isLook;
      node.body = this.alternation();
      this.expect(")");
      this.lookarounds -= isLook;
      return node;
    };
    if (!this.accept("?")) {
      if (this.source[this.at] === "*") {
        throw syntaxError("verbs are not supported");
      }
      return wrap({ type: "capture", group: ++this.groups });
    }
    if (this.accept(":")) return wrap({ type: "group" });
    if (this.accept(">")) return wrap({ type: "atomic" });
    if (this.accept("=")) return wrap({ type: "look" });
    if (this.accept("!")) return wrap({ type: "look", negated: true });
    if (this.accept("<=")) return wrap({ type: "look", behind: true });
    if (this.accept("<!")) {
      return wrap({ type: "look", behind: true, negated: true });
    }
    if (this.accept("P=")) {
      const m = this.read(NAME_BEFORE_PAREN);
      if (!m) throw syntaxError("invalid group name");
      return this.reference({ name: m[1] });
    }
    let name = null;
    if (this.accept("P<") || this.accept("<")) {
      name = this.read(NAME_BEFORE_ANGLE);
    } else if (this.accept("'")) {
      name = this.read(NAME_BEFORE_QUOTE);
    } else {
      return this.inlineFlags(wrap);
    }
    if (!name || this.names.has(name[1])) {
      throw syntaxError("invalid group name");
    }
    this.groups += 1;
    this.names.set(name[1], this.groups);
    return wrap({ type: "capture", group: this.groups });
  }

  inlineFlags(wrap) {
    const m = this.read(INLINE_FLAGS);
    if (!m) {
      throw syntaxError("unrecognized character after (?");
    }
    const outer = this.flags;
    this.flags = m[1]
      ? { i: false, m: false, s: false, x: false, xx: false }
      : { ...outer };
    for (const flag of m[2]) this.flags[flag] = true;
    if (m[2].includes("x")) this.flags.xx = m[2].includes("xx");
    for (const flag of m[3] || "") this.flags[flag] = false;
    this.flags.xx = this.flags.xx && this.flags.x;
    if (m[4] === ")") {
      return null;
    }
    const node = wrap({ type: "group" });
    this.flags = outer;
    return node;
  }

  reference(target) {
    const node = { type: "backref", ...target, ignoreCase: this.flags.i };
    this.references.push(node);
    return node;
  }

  escape() {
    const ch = this.source[this.at];
    if (ch === undefined) {
      throw syntaxError("\\ at end of pattern");
    }
    this.at += 1;
    switch (ch) {
      case "A":
        return { type: "assert", kind: "start" };
      case "z":
        return { type: "assert", kind: "end" };
      case "Z":
        return { type: "assert", kind: "lastLine" };
      case "b":
        return { type: "assert", kind: "word" };
      case "B":
        return { type: "assert", kind: "notWord" };
      case "K":
        if (this.lookarounds > 0) {
          throw syntaxError("\\K is not allowed in lookarounds");
        }
        return { type: "keep" };
      case "N": {
        const m = this.read(/\{U\+([0-9a-fA-F]+)\}/y);
        if (m) {
          return this.literal(checkCodePoint(parseInt(m[1], 16)));
        }
        if (this.source[this.at] === "{" && !this.isRepeat()) {
          throw syntaxError("\\N{name} is not supported");
        }
        return this.set(LINE_END, true);
      }
      case "R":
        return {
          type: "atomic",
          body: {
            type: "either",
            options: [
              {
                type: "sequence",
                items: [
                  { type: "char", cp: 13 },
                  { type: "char", cp: 10 },
                ],
              },
              this.set(VERTICAL),
            ],
          },
        };
      case "g": {
        const m = this.read(/(?:(-?\d+)|\{(-?\d+)\})/y);
        if (m) {
          const n = Number(m[1] || m[2]);
          return this.reference({ group: n < 0 ? this.groups + 1 + n : n });
        }
        return this.namedReference();
      }
      case "k":
        return this.namedReference();
      default:
    }
    const octal = this.octalAt(this.at - 1, /0[0-7]{1,2}|[1-7][0-7]{2}/y);
    if (octal !== null) {
      return this.literal(octal);
    }
    if (ch >= "1" && ch <= "9") {
      return this.reference({ group: Number(ch + this.read(/\d*/y)[0]) });
    }
    this.at -= 1;
    const item = this.escapedItem();
    return item.cp === undefined
      ? this.set(item.source, item.negated)
      : this.literal(item.cp);
  }

  isRepeat(at = this.at) {
    REPEAT.lastIndex = at;
    return REPEAT.test(this.source);
  }

  /** The value of an octal escape, or null without one. */
  octalAt(at, re) {
    re.lastIndex = at;
    const m = re.exec(this.source);
    if (!m) {
      return null;
    }
    this.at = re.lastIndex;
    const cp = parseInt(m[0], 8);
    if (cp > 0o377) {
      throw syntaxError("octal value is greater than \\377");
    }
    return cp;
  }

  namedReference() {
    let m = null;
    if (this.accept("{")) m = this.read(NAME_BEFORE_BRACE);
    else if (this.accept("<")) m = this.read(NAME_BEFORE_ANGLE);
    else if (this.accept("'")) m = this.read(NAME_BEFORE_QUOTE);
    if (!m) {
      throw syntaxError("invalid reference");
    }
    return this.reference({ name: m[1] });
  }

  /** The escapes shared with character classes, after the backslash. */
  escapedItem() {
    const cp = this.codePoint();
    const ch = String.fromCodePoint(cp);
    if (Object.hasOwn(LITERAL_ESCAPES, ch)) {
      return { cp: LITERAL_ESCAPES[ch] };
    }
    if (Object.hasOwn(SET_ESCAPES, ch)) {
      const [source, negated] = SET_ESCAPES[ch];
      return { source, negated };
    }
    let m;
    if (ch === "p" || ch === "P") {
      m = this.read(/(?:([A-Za-z])|\{ *(\^?)([\w=& -]+)\})/y);
      if (!m) {
        throw syntaxError("malformed property");
      }
      const negated = (ch === "P") !== (m[2] === "^");
      return { source: propertySource(m[1] || m[3]), negated };
    }
    if (ch === "x") {
      m = this.read(/(?:\{([0-9a-fA-F]+)\}|([0-9a-fA-F]{0,2}))/y);
      return { cp: checkCodePoint(parseInt(m[1] || m[2] || "0", 16)) };
    }
    if (ch === "c") {
      m = this.read(/[ -~]/y);
      if (!m) {
        throw syntaxError("\\c must be followed by a character");
      }
      return { cp: m[0].toUpperCase().charCodeAt(0) ^ 64 };
    }
    if (ch === "o") {
      m = this.read(/\{([0-7]+)\}/y);
      if (!m) {
        throw syntaxError("malformed \\o");
      }
      return { cp: checkCodePoint(parseInt(m[1], 8)) };
    }
    if (/[0-9A-Za-z]/.test(ch)) {
      throw syntaxError("unrecognized character follows \\");
    }
    return { cp };
  }

  /** A character class, after its opening bracket. */
  characterClass() {
    if (this.accept("[:<:]]")) {
      return { type: "assert", kind: "wordStart" };
    }
    if (this.accept("[:>:]]")) {
      return { type: "assert", kind: "wordEnd" };
    }
    if (this.read(POSIX_LIKE)) {
      throw syntaxError("POSIX syntax is only supported within a class");
    }
    return { type: "set", set: new CharSet(this.classTest()) };
  }

  classTest() {
    this.depth += 1;
    if (this.depth > MAX_NESTING) {
      throw syntaxError("character classes are nested too deeply");
    }
    const ignoreCase = this.flags.i;
    const negated = this.accept("^");
    const operands = [];
    let operator = null;
    // The operand being read: host class source, and tests of nested sets.
    let source = "";
    let tests = [];
    let quoted = false;
    let first = true;

    const closeOperand = () => {
      if (source) {
        tests.push(charTest("[" + source + "]", false, ignoreCase));
      }
      if (tests.length === 0) {
        throw syntaxError("missing operand in character class");
      }
      const parts = tests;
      operands.push(
        parts.length === 1 ? parts[0] : (ch) => parts.some((test) => test(ch))
      );
      source = "";
      tests = [];
    };
    const add = (item) => {
      if (item.test) tests.push(item.test);
      else if (item.cp !== undefined) source += escapeCodePoint(item.cp);
      else if (item.negated) {
        tests.push(charTest("[" + item.source + "]", true, ignoreCase));
      } else source += item.source;
    };
    const next = () => {
      if (!quoted) {
        const posix = this.read(POSIX_ITEM);
        if (posix) {
          if (!Object.hasOwn(POSIX, posix[2])) {
            throw syntaxError("unknown POSIX class name");
          }
          return {
            test: charTest(POSIX[posix[2]], posix[1] === "^", false),
            isType: true,
          };
        }
        if (/^\[[.=:]/.test(this.source.slice(this.at, this.at + 2))) {
          this.at += 1;
          const other = this.read(POSIX_LIKE);
          this.at -= 1;
          if (other) {
            throw syntaxError("unsupported POSIX syntax");
          }
        }
        if (this.accept("[")) {
          return { test: this.classTest() };
        }
        if (this.accept("\\")) {
          if (this.accept("b")) return { cp: 8 };
          const octal = this.octalAt(this.at, /0[0-7]{1,2}|[1-7][0-7]{0,2}/y);
          if (octal !== null) return { cp: octal };
          const item = this.escapedItem();
          return item.cp === undefined ? { ...item, isType: true } : item;
        }
      }
      return { cp: this.codePoint() };
    };
    const skip = () => {
      for (;;) {
        if (quoted) {
          if (!this.accept("\\E")) return;
          quoted = false;
        } else if (this.accept("\\Q")) quoted = true;
        else if (this.flags.xx && /[ \t]/.test(this.source[this.at] || "")) {
          this.at += 1;
        } else if (!this.accept("\\E")) return;
      }
    };
    const operatorAt = () => {
      const ch = this.source[this.at];
      return !quoted &&
        ch !== undefined &&
        "&-|~".includes(ch) &&
        this.source[this.at + 1] === ch
        ? ch
        : null;
    };

    for (;;) {
      skip();
      if (!quoted && !first && this.accept("]")) {
        break;
      }
      const found = operatorAt();
      if (found) {
        this.at += 2;
        if (
          (operator !== null && operator !== found) ||
          this.source[this.at] === found
        ) {
          throw syntaxError("invalid operator in character class");
        }
        operator = found;
        closeOperand();
        first = false;
        continue;
      }
      first = false;
      const item = next();
      skip();
      const follower = this.source[this.at + 1];
      const isRange =
        !quoted &&
        !(item.test && !item.isType) &&
        this.source[this.at] === "-" &&
        operatorAt() === null &&
        follower !== "]" &&
        !(follower === "[" && !this.isPosixAt(this.at + 1));
      if (!isRange) {
        if (item.cp === 10 || item.cp === 13) this.namesLineEnd = true;
        add(item);
        continue;
      }
      this.at += 1;
      skip();
      const end = next();
      if (item.cp === undefined || end.cp === undefined) {
        throw syntaxError("invalid range in character class");
      }
      if (end.cp < item.cp) {
        throw syntaxError("range out of order in character class");
      }
      if ([item.cp, end.cp].some((cp) => cp === 10 || cp === 13)) {
        this.namesLineEnd = true;
      }
      source += escapeCodePoint(item.cp) + "-" + escapeCodePoint(end.cp);
    }
    closeOperand();
    this.depth -= 1;
    return combine(operands, operator, negated);
  }

  isPosixAt(at) {
    POSIX_ITEM.lastIndex = at;
    return POSIX_ITEM.test(this.source);
  }
}

function combine(operands, operator, negated) {
  const [left, ...others] = operands;
  let test = left;
  if (operator === "&") {
    test = (ch) => operands.every((operand) => operand(ch));
  } else if (operator === "-") {
    test = (ch) => left(ch) && !others.some((operand) => operand(ch));
  } else if (operator === "|") {
    test = (ch) => operands.some((operand) => operand(ch));
  } else if (operator === "~") {
    test = (ch) => operands.filter((operand) => operand(ch)).length % 2 === 1;
  }
  return negated ? (ch) => !test(ch) : test;
}

function checkCodePoint(cp) {
  if (cp > 0x10ffff) {
    throw syntaxError("character code point value is too large");
  }
  return cp;
}

/** Host class source of a property; names are read without case or blanks. */
function propertySource(written) {
  const key = written.toLowerCase().replace(/[\s_-]/g, "");
  if (Object.hasOwn(PROPERTIES, key)) {
    return PROPERTIES[key];
  }
  const [prefix, value] = written.includes("=")
    ? written.split("=").map((part) => part.trim())
    : ["", written.trim()];
  const title = value
    .toLowerCase()
    .replace(/[\s-]/g, "_")
    .replace(/(^|_)[a-z]/g, (part) => part.toUpperCase());
  const short = key.length <= 2 ? key[0].toUpperCase() + key.slice(1) : title;
  const names = [...new Set([value, title, short])];
  const candidates = /^scx?$|^script/i.test(prefix)
    ? names.map((name) => prefix + "=" + name)
    : [...names, ...names.map((name) => "Script_Extensions=" + name)];
  const found = candidates.find((candidate) => {
    try {
      return new RegExp("\\p{" + candidate + "}", "u");
    } catch (e) {
      return false;
    }
  });
  if (!found || prefix.length > 6) {
    throw syntaxError("unknown property");
  }
  return "\\p{" + found + "}";
}

/* -------------------------------------------------------------------------- */
/* Compiler                                                                   */
/* -------------------------------------------------------------------------- */

const CHAR = 0; // a: code point
const SET = 1; // a: CharSet
const BRANCH = 2; // a: address tried first, b: address tried next
const JUMP = 3; // a: address
const SAVE = 4; // a: slot
const LEAVE_IF_EMPTY = 5; // a: slot, b: address
const ASSERT = 6; // a: kind
const LOOK = 7; // a: address after the body, b: negated
const ATOMIC = 8; // a: address after the body
const BACKREF = 9; // a: group, b: ignore case
const DONE = 10;
const CAPTURE = 11; // a: group, b: slot of the other end

function canBeEmpty(node) {
  switch (node.type) {
    case "char":
    case "set":
      return false;
    case "sequence":
      return node.items.every(canBeEmpty);
    case "either":
      return node.options.some(canBeEmpty);
    case "repeat":
      return node.min === 0 || canBeEmpty(node.body);
    case "capture":
    case "group":
    case "atomic":
      return canBeEmpty(node.body);
    default:
      return true;
  }
}

class Compiler {
  constructor(groups) {
    this.code = [];
    this.slots = 2 * (groups + 1);
    this.emptyLoops = false;
  }

  emit(op, a, b, backward = false) {
    if (this.code.length >= MAX_PROGRAM) {
      throw syntaxError("regular expression is too large");
    }
    this.code.push({ op, a, b, backward });
    return this.code.length - 1;
  }

  branch(lazy, enter, leave) {
    const at = this.emit(BRANCH);
    this.code[at].a = lazy ? leave : enter;
    this.code[at].b = lazy ? enter : leave;
    return at;
  }

  leaveTo(branches, lazy) {
    branches.forEach((at) => {
      this.code[at][lazy ? "a" : "b"] = this.code.length;
    });
  }

  compile(node, backward) {
    const { code } = this;
    switch (node.type) {
      case "char":
        this.emit(CHAR, node.cp, 0, backward);
        break;
      case "set":
        this.emit(SET, node.set, 0, backward);
        break;
      case "assert":
        this.emit(ASSERT, node.kind);
        break;
      case "keep":
        this.emit(SAVE, 0);
        break;
      case "backref":
        this.emit(BACKREF, node.group, node.ignoreCase, backward);
        break;
      case "group":
        this.compile(node.body, backward);
        break;
      case "capture": {
        const slot = this.slots++;
        this.emit(SAVE, slot);
        this.compile(node.body, backward);
        this.emit(CAPTURE, node.group, slot, backward);
        break;
      }
      case "sequence":
        (backward ? node.items.slice().reverse() : node.items).forEach((item) =>
          this.compile(item, backward)
        );
        break;
      case "either": {
        const jumps = [];
        node.options.forEach((option, i) => {
          if (i === node.options.length - 1) {
            this.compile(option, backward);
            return;
          }
          const at = this.branch(false, code.length + 1);
          this.compile(option, backward);
          jumps.push(this.emit(JUMP));
          code[at].b = code.length;
        });
        jumps.forEach((at) => {
          code[at].a = code.length;
        });
        break;
      }
      case "look":
      case "atomic": {
        const at = this.emit(
          node.type === "look" ? LOOK : ATOMIC,
          0,
          node.negated
        );
        this.compile(node.body, node.type === "look" ? node.behind : backward);
        this.emit(DONE);
        code[at].a = code.length;
        break;
      }
      case "repeat":
        this.repeat(node, backward);
        break;
      default:
    }
  }

  repeat({ body, min, max, lazy }, backward) {
    for (let i = 0; i < min; i++) {
      this.compile(body, backward);
    }
    const branches = [];
    if (max !== Infinity) {
      for (let i = min; i < max; i++) {
        branches.push(this.branch(lazy, this.code.length + 1));
        this.compile(body, backward);
      }
      this.leaveTo(branches, lazy);
      return;
    }
    const loop = this.branch(lazy, this.code.length + 1);
    if (canBeEmpty(body)) {
      // An iteration that consumes nothing is the last one.
      this.emptyLoops = true;
      const slot = this.slots++;
      this.emit(SAVE, slot);
      this.compile(body, backward);
      this.emit(LEAVE_IF_EMPTY, slot, this.code.length + 2);
    } else {
      this.compile(body, backward);
    }
    this.emit(JUMP, loop);
    this.leaveTo([loop], lazy);
  }
}

/* -------------------------------------------------------------------------- */
/* Matcher                                                                    */
/* -------------------------------------------------------------------------- */

function codePointBefore(text, at) {
  const unit = at > 0 ? text.charCodeAt(at - 1) : -1;
  if (unit >= 0xdc00 && unit <= 0xdfff && at > 1) {
    const pair = text.codePointAt(at - 2);
    return pair > 0xffff ? pair : unit;
  }
  return unit;
}

function isLineEndAt(text, at) {
  const c = text.charCodeAt(at);
  return c === 10 || c === 13;
}

function assertion(kind, text, pos) {
  const { length } = text;
  switch (kind) {
    case "start":
      return pos === 0;
    case "end":
      return pos === length;
    case "lineStart":
      return pos === 0 || isLineEndAt(text, pos - 1);
    case "lineEnd":
      return pos === length || isLineEndAt(text, pos);
    case "lastLine":
      return (
        pos === length ||
        (pos === length - 1 && isLineEndAt(text, pos)) ||
        (pos === length - 2 && text.startsWith("\r\n", pos))
      );
    default: {
      const before = codePointBefore(text, pos);
      const isBefore = before >= 0 && WORD_CHARS.has(before);
      const isAfter = pos < length && WORD_CHARS.has(text.codePointAt(pos));
      if (kind === "wordStart") return !isBefore && isAfter;
      if (kind === "wordEnd") return isBefore && !isAfter;
      return (isBefore !== isAfter) === (kind === "word");
    }
  }
}

/** One text being searched; the branches known to fail outlive a match. */
class Matcher {
  constructor(program, text) {
    this.program = program;
    this.text = text;
    this.steps = 0;
    this.limit = program.memoize ? MAX_STEPS : MAX_STEPS_WITH_REFERENCES;
    this.slots = new Array(program.slots).fill(-1);
    // Alternatives left to try, as (address, position, journal length), and
    // slots to restore, as (-1 - slot, value, 0).
    this.stack = [];
    // Branches entered on the way to the current position. With loops whose
    // body can be empty, a branch may have failed only because the loop was
    // being explored already, so all entered branches are kept here and
    // forgotten after a match.
    this.journal = [];
    this.entered = program.memoize ? new Array(program.code.length) : null;
  }

  enter(pc, pos) {
    let blocks = this.entered[pc];
    if (blocks === undefined) {
      blocks = new Array((this.text.length >> 10) + 1);
      this.steps += blocks.length >> 3;
      this.entered[pc] = blocks;
    }
    let bits = blocks[pos >> 10];
    if (bits === undefined) {
      bits = new Int32Array(32);
      this.steps += 8;
      blocks[pos >> 10] = bits;
    }
    const word = (pos >> 5) & 31;
    const mask = 1 << (pos & 31);
    if (bits[word] & mask) {
      return false;
    }
    bits[word] |= mask;
    this.journal.push(pc * (this.text.length + 1) + pos);
    return true;
  }

  forget(from) {
    for (let i = from; i < this.journal.length; i++) {
      const key = this.journal[i];
      const pos = key % (this.text.length + 1);
      const bits =
        this.entered[(key - pos) / (this.text.length + 1)][pos >> 10];
      bits[(pos >> 5) & 31] &= ~(1 << (pos & 31));
    }
    this.journal.length = from;
  }

  save(slot, value) {
    this.stack.push(-1 - slot, this.slots[slot], 0);
    this.slots[slot] = value;
  }

  /** Undo what was done since the stack had this height. */
  unwind(height) {
    const { stack, slots } = this;
    while (stack.length > height) {
      stack.pop();
      const value = stack.pop();
      const pc = stack.pop();
      if (pc < 0) {
        slots[-1 - pc] = value;
      }
    }
  }

  /** Drop the alternatives above this height, keeping the slots to restore. */
  commit(height) {
    const { stack } = this;
    let kept = height;
    for (let i = height; i < stack.length; i += 3) {
      if (stack[i] < 0) {
        stack[kept] = stack[i];
        stack[kept + 1] = stack[i + 1];
        stack[kept + 2] = 0;
        kept += 3;
      }
    }
    stack.length = kept;
  }

  backref(group, ignoreCase, backward, pos) {
    const from = this.slots[2 * group];
    const to = this.slots[2 * group + 1];
    if (from < 0 || to < 0) {
      return -1;
    }
    const at = backward ? pos - (to - from) : pos;
    if (at < 0 || at + (to - from) > this.text.length) {
      return -1;
    }
    this.steps += (to - from) >> 4;
    const captured = this.text.slice(from, to);
    const found = this.text.slice(at, at + (to - from));
    const same = ignoreCase
      ? captured.toLowerCase() === found.toLowerCase()
      : captured === found;
    if (!same) {
      return -1;
    }
    return backward ? at : at + (to - from);
  }

  /** Match the code at an address; the end position, or -1. */
  run(startPc, startPos) {
    const { text, stack, slots, journal } = this;
    const { code, emptyLoops } = this.program;
    const { length } = text;
    const height = stack.length;
    const journaled = journal.length;
    let pc = startPc;
    let pos = startPos;

    for (;;) {
      if (++this.steps > this.limit) {
        throw new RegexError("match limit exceeded");
      }
      const { op, a, b, backward } = code[pc];
      let ok = true;
      switch (op) {
        case CHAR:
        case SET: {
          let cp = -1;
          if (backward) cp = codePointBefore(text, pos);
          else if (pos < length) cp = text.codePointAt(pos);
          ok = cp >= 0 && (op === CHAR ? cp === a : a.has(cp));
          if (ok) {
            const width = cp > 0xffff ? 2 : 1;
            pos += backward ? -width : width;
            pc += 1;
          }
          break;
        }
        case BRANCH: {
          const mark = journal.length;
          ok = this.entered === null || this.enter(pc, pos);
          if (ok) {
            stack.push(b, pos, mark + (this.entered === null ? 0 : 1));
            pc = a;
          }
          break;
        }
        case JUMP:
          pc = a;
          break;
        case SAVE:
          this.save(a, pos);
          pc += 1;
          break;
        case CAPTURE: {
          const other = slots[b];
          this.save(2 * a, backward ? pos : other);
          this.save(2 * a + 1, backward ? other : pos);
          pc += 1;
          break;
        }
        case LEAVE_IF_EMPTY:
          pc = slots[a] === pos ? b : pc + 1;
          break;
        case ASSERT:
          ok = assertion(a, text, pos);
          pc += 1;
          break;
        case LOOK: {
          const before = stack.length;
          const found = this.run(pc + 1, pos) >= 0;
          if (b) {
            this.unwind(before);
          }
          ok = found !== Boolean(b);
          pc = a;
          break;
        }
        case ATOMIC: {
          const end = this.run(pc + 1, pos);
          ok = end >= 0;
          pos = end;
          pc = a;
          break;
        }
        case BACKREF:
          pos = this.backref(a, b, backward, pos);
          ok = pos >= 0;
          pc += 1;
          break;
        default:
          if (this.entered !== null) {
            this.forget(journaled);
          }
          this.commit(height);
          return pos;
      }
      if (ok) {
        continue;
      }
      for (;;) {
        if (stack.length === height) {
          if (!emptyLoops) {
            journal.length = journaled;
          }
          return -1;
        }
        const mark = stack.pop();
        const value = stack.pop();
        const address = stack.pop();
        if (address >= 0) {
          if (!emptyLoops) {
            journal.length = mark;
          }
          pc = address;
          pos = value;
          break;
        }
        slots[-1 - address] = value;
      }
    }
  }

  /**
   * The next position to match at. A CR LF is one step, unless the pattern
   * names one of the two.
   */
  advance(pos) {
    const { text } = this;
    if (!this.program.namesLineEnd && text.startsWith("\r\n", pos)) {
      return pos + 2;
    }
    return pos + (text.codePointAt(pos) > 0xffff ? 2 : 1);
  }

  /** The first match at or after a position, or null. */
  exec(from) {
    const { text, slots } = this;
    const { groups, names } = this.program;
    let start = from;
    while (start <= text.length) {
      slots.fill(-1);
      this.steps += slots.length >> 3;
      slots[0] = start;
      const end = this.run(0, start);
      this.stack.length = 0;
      if (end >= 0) {
        const match = [text.slice(slots[0], end)];
        for (let g = 1; g <= groups; g++) {
          const at = slots[2 * g];
          match.push(
            at >= 0 && slots[2 * g + 1] >= 0
              ? text.slice(at, slots[2 * g + 1])
              : undefined
          );
        }
        match.index = slots[0];
        match.end = end;
        match.names = names;
        return match;
      }
      start = this.advance(start);
    }
    return null;
  }
}

/* -------------------------------------------------------------------------- */
/* Public API                                                                 */
/* -------------------------------------------------------------------------- */

const cache = new Map();

/**
 * Compile a PCRE2-flavoured pattern. A syntax error, and a search that
 * exceeds the match limit, throw a RegexError.
 *
 * A match is an array like RegExp.prototype.exec returns, with `index`,
 * `end` and `names` (group name to group number).
 *
 * @param {String} source
 * @param {Boolean} ignoreCase
 * @returns {{exec: function(String): Array|null, matchAll: function(String): Array[]}}
 */
export function compilePattern(source, ignoreCase) {
  const key = (ignoreCase ? "i" : "-") + source;
  let regex = cache.get(key);
  if (regex) {
    return regex;
  }
  const parser = new Parser(source, ignoreCase);
  const tree = parser.parse();
  const compiler = new Compiler(parser.groups);
  compiler.compile(tree, false);
  compiler.emit(DONE);
  const program = {
    code: compiler.code,
    slots: compiler.slots,
    emptyLoops: compiler.emptyLoops,
    memoize: parser.references.length === 0,
    groups: parser.groups,
    names: parser.names,
    namesLineEnd: parser.namesLineEnd,
  };
  regex = {
    exec: (text) => new Matcher(program, text).exec(0),
    matchAll(text) {
      const matcher = new Matcher(program, text);
      const matches = [];
      let from = 0;
      while (from <= text.length) {
        const match = matcher.exec(from);
        if (!match) {
          break;
        }
        matches.push(match);
        from =
          match.end === match.index ? matcher.advance(match.end) : match.end;
      }
      return matches;
    },
  };
  if (cache.size >= CACHE_SIZE) {
    cache.delete(cache.keys().next().value);
  }
  cache.set(key, regex);
  return regex;
}
