/**
 * Formula tokens (Chevrotain).
 *
 * Token order matters: Chevrotain picks the first pattern that matches, so
 * function names come before cell references (`LOG10(`), references before
 * strings (`'My Sheet'!A1` vs `'text'`) and numbers (`1:3`).
 */
import { createToken, createTokenInstance, Lexer } from "chevrotain";
import { NAME, NAME_CHAR, SHEET_NAME, SIMPLE_SHEET_NAME } from "../helper/cell";

export const SHEET_PREFIX = `(?:${SHEET_NAME}!)?`;

// A reference must not be the prefix of a longer identifier (`ABC1x`, `A1_b`).
const END_OF_REF = `(?![${NAME_CHAR}(!])`;
const COL = "[A-Za-z]{1,3}";
const ROW = "[0-9]{1,7}";

export const WhiteSpace = createToken({
  name: "WhiteSpace",
  pattern: /\s+/,
  group: Lexer.SKIPPED,
});

export const FunctionName = createToken({
  name: "FunctionName",
  pattern: new RegExp(`${NAME}(?=\\()`),
});

// What Excel writes for a deleted target: `Sheet1!#REF!` (the cells are
// gone), `#REF!$A$1:$B$2` (the sheet is gone).
const CELL = `\\$?${COL}\\$?${ROW}`;

export const DeletedReference = createToken({
  name: "DeletedReference",
  pattern: new RegExp(
    `${SHEET_NAME}!#REF!|#REF!(?:${CELL}(?::${CELL})?|\\$?${COL}:\\$?${COL}|\\$?${ROW}:\\$?${ROW})${END_OF_REF}`
  ),
});

// `Jan:Mar!A1`, `'Jan 2026:Dec 2026'!B2:B5`: the same cells of every sheet
// from the first to the second (3-D reference, sheet-range in [MS-XLSX]
// 2.2.2). Excel quotes a pair whose first name looks like a cell, so
// `Q1:Q4!A1` starts with the cell Q1.
const SIMPLE_SPAN = `(?!${COL}${ROW}:)${SIMPLE_SHEET_NAME}:${SIMPLE_SHEET_NAME}`;
const QUOTED_SPAN = "'(?:[^':]|'')+:(?:[^':]|'')+'";

export const SheetSpan = createToken({
  name: "SheetSpan",
  pattern: new RegExp(
    `(?:${SIMPLE_SPAN}|${QUOTED_SPAN})!(?:#REF!|(?:${CELL}(?::${CELL})?|\\$?${COL}:\\$?${COL}|\\$?${ROW}:\\$?${ROW})${END_OF_REF})`
  ),
});

export const ColumnRange = createToken({
  name: "ColumnRange",
  pattern: new RegExp(
    `${SHEET_PREFIX}\\$?${COL}:${SHEET_PREFIX}\\$?${COL}${END_OF_REF}`
  ),
});

export const RowRange = createToken({
  name: "RowRange",
  pattern: new RegExp(
    `${SHEET_PREFIX}\\$?${ROW}:${SHEET_PREFIX}\\$?${ROW}(?![${NAME_CHAR}(!:])`
  ),
});

export const CellReference = createToken({
  name: "CellReference",
  pattern: Lexer.NA,
});

export const AbsoluteCell = createToken({
  name: "AbsoluteCell",
  pattern: new RegExp(`${SHEET_PREFIX}\\$${COL}\\$${ROW}${END_OF_REF}`),
  categories: [CellReference],
});

export const MixedCell = createToken({
  name: "MixedCell",
  pattern: new RegExp(
    `${SHEET_PREFIX}(?:\\$${COL}${ROW}|${COL}\\$${ROW})${END_OF_REF}`
  ),
  categories: [CellReference],
});

export const RelativeCell = createToken({
  name: "RelativeCell",
  pattern: new RegExp(`${SHEET_PREFIX}${COL}${ROW}${END_OF_REF}`),
  categories: [CellReference],
});

// `Sheet1!Total`: a name defined for one sheet, looked up by the host.
export const SheetName = createToken({
  name: "SheetName",
  pattern: new RegExp(`${SHEET_NAME}!${NAME}`),
});

// Excel strings double quotes to escape them ("say ""hi"""). Single-quoted
// strings are a legacy extension of this parser; doubled quotes are read as
// in a quoted sheet name, so that both consume the same run of text.
export const StringLiteral = createToken({
  name: "StringLiteral",
  pattern: /"(?:""|[^"])*"|'(?:\\'|''|[^'])*'/,
});

// The errors of Excel end where their name ends (`#N/A/2` is a division);
// anything else that looks like an error is one unknown literal.
export const ErrorLiteral = createToken({
  name: "ErrorLiteral",
  pattern:
    /#(?:DIV\/0!|N\/A(?![A-Z0-9_!?])|NAME\?|(?:NULL|NUM|REF|VALUE|SPILL|CALC)!)|#[A-Z0-9/_]+[!?]?/,
});

// `A1#`, the whole spill of the formula in A1. It follows its reference
// directly; anywhere else a # starts an error.
export const SpillOperator = createToken({
  name: "SpillOperator",
  pattern: (text, offset, matched) => {
    const last = matched[matched.length - 1];

    return text[offset] === "#" &&
      last !== void 0 &&
      last.startOffset + last.image.length === offset &&
      REFERENCE_END.has(last.tokenType)
      ? ["#"]
      : null;
  },
  line_breaks: false,
  start_chars_hint: ["#"],
});

// Legacy `SUM([1,2,3])` argument list.
export const ArrayLiteral = createToken({
  name: "ArrayLiteral",
  pattern: /\[[^\]]*]/,
});

export const NumberLiteral = createToken({
  name: "NumberLiteral",
  pattern: /(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?/,
});

export const CompareOperator = createToken({
  name: "CompareOperator",
  pattern: Lexer.NA,
});
export const AdditiveOperator = createToken({
  name: "AdditiveOperator",
  pattern: Lexer.NA,
});
export const MultiplicativeOperator = createToken({
  name: "MultiplicativeOperator",
  pattern: Lexer.NA,
});

export const OpNe = createToken({
  name: "OpNe",
  pattern: /<>/,
  categories: [CompareOperator],
});
export const OpLe = createToken({
  name: "OpLe",
  pattern: /<=/,
  categories: [CompareOperator],
});
export const OpGe = createToken({
  name: "OpGe",
  pattern: />=/,
  categories: [CompareOperator],
});
export const OpEq = createToken({
  name: "OpEq",
  pattern: /=/,
  categories: [CompareOperator],
});
export const OpLt = createToken({
  name: "OpLt",
  pattern: /</,
  categories: [CompareOperator],
});
export const OpGt = createToken({
  name: "OpGt",
  pattern: />/,
  categories: [CompareOperator],
});
export const OpPlus = createToken({
  name: "OpPlus",
  pattern: /\+/,
  categories: [AdditiveOperator],
});
export const OpMinus = createToken({
  name: "OpMinus",
  pattern: /-/,
  categories: [AdditiveOperator],
});
export const OpMul = createToken({
  name: "OpMul",
  pattern: /\*/,
  categories: [MultiplicativeOperator],
});
export const OpDiv = createToken({
  name: "OpDiv",
  pattern: /\//,
  categories: [MultiplicativeOperator],
});
export const OpPow = createToken({ name: "OpPow", pattern: /\^/ });
export const OpConcat = createToken({ name: "OpConcat", pattern: /&/ });
export const OpPercent = createToken({ name: "OpPercent", pattern: /%/ });
export const At = createToken({ name: "At", pattern: /@/ });
export const LParen = createToken({ name: "LParen", pattern: /\(/ });
export const RParen = createToken({ name: "RParen", pattern: /\)/ });
export const LCurly = createToken({ name: "LCurly", pattern: /\{/ });
export const RCurly = createToken({ name: "RCurly", pattern: /\}/ });
export const Colon = createToken({ name: "Colon", pattern: /:/ });
export const Semicolon = createToken({ name: "Semicolon", pattern: /;/ });
export const Comma = createToken({ name: "Comma", pattern: /,/ });

export const Variable = createToken({
  name: "Variable",
  pattern: new RegExp(NAME),
});

// Range intersection (a space between two references); never produced by
// the lexer itself, inserted by `tokenize` below.
export const Intersect = createToken({
  name: "Intersect",
  pattern: Lexer.NA,
});

export const allTokens = [
  WhiteSpace,
  FunctionName,
  SheetSpan,
  DeletedReference,
  ColumnRange,
  RowRange,
  AbsoluteCell,
  MixedCell,
  RelativeCell,
  SheetName,
  StringLiteral,
  SpillOperator,
  ErrorLiteral,
  ArrayLiteral,
  NumberLiteral,
  OpNe,
  OpLe,
  OpGe,
  OpEq,
  OpLt,
  OpGt,
  OpPlus,
  OpMinus,
  OpMul,
  OpDiv,
  OpPow,
  OpConcat,
  OpPercent,
  At,
  LParen,
  RParen,
  LCurly,
  RCurly,
  Colon,
  Semicolon,
  Comma,
  Variable,
  Intersect,
  CellReference,
  CompareOperator,
  AdditiveOperator,
  MultiplicativeOperator,
];

const FormulaLexer = new Lexer(allTokens, {
  positionTracking: "onlyOffset",
  ensureOptimizations: false,
  recoveryEnabled: false,
});

const REFERENCE_END = new Set([
  AbsoluteCell,
  MixedCell,
  RelativeCell,
  ColumnRange,
  RowRange,
  SheetSpan,
  DeletedReference,
  Variable,
  SheetName,
  RParen,
  SpillOperator,
]);
const REFERENCE_START = new Set([
  AbsoluteCell,
  MixedCell,
  RelativeCell,
  ColumnRange,
  RowRange,
  SheetSpan,
  DeletedReference,
  Variable,
  SheetName,
  LParen,
  FunctionName,
]);

/**
 * Tokenize a formula. Whitespace between two reference-like tokens becomes
 * an `Intersect` token (`A1:C3 B2:D4`).
 *
 * @param {String} input
 * @returns {Array} Chevrotain tokens.
 */
export function tokenize(input) {
  const result = FormulaLexer.tokenize(input);

  if (result.errors.length > 0) {
    throw new Error(result.errors[0].message || "Lexer error");
  }
  const tokens = result.tokens;
  let output = null;

  for (let i = 1; i < tokens.length; i++) {
    const prev = tokens[i - 1];
    const next = tokens[i];

    const prevEnd = prev.startOffset + prev.image.length;

    if (
      next.startOffset > prevEnd &&
      REFERENCE_END.has(prev.tokenType) &&
      REFERENCE_START.has(next.tokenType) &&
      // `SUM (1,2)` is a call.
      !(next.tokenType === LParen && prev.tokenType === Variable)
    ) {
      if (!output) {
        output = tokens.slice(0, i);
      }
      output.push(
        createTokenInstance(
          Intersect,
          " ",
          prevEnd,
          next.startOffset - 1,
          NaN,
          NaN,
          NaN,
          NaN
        )
      );
    }
    if (output) {
      output.push(next);
    }
  }

  return output || tokens;
}
