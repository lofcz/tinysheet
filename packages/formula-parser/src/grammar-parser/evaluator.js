/**
 * AST evaluator.
 *
 * Talks to the host (parser.js) through `owner.yy`:
 *   cellValue(label), rangeValue(startLabel, endLabel),
 *   wholeRangeValue(kind, sheetName, start, startAbsolute, end, endAbsolute),
 *   callVariable(name), callFunction(name, params, refs), throwError(image),
 *   hasFunction(name), getFunction(name), getLambdaVariable(name),
 *   getOptions().
 *
 * Errors: formula errors are thrown as `Error`s and abort the evaluation
 * (the first error wins), except where Excel treats them as values: LET
 * bindings, LAMBDA arguments, array elements, IFERROR/IFNA and the
 * information functions in ERROR_TOLERANT receive error values.
 *
 * References: reference-valued expressions evaluate to an internal
 * `Reference` (one or more areas) that is read ("dereferenced") only where a
 * value is needed. Besides literal references, `A1:INDEX(B:B,5)` (range
 * operator), `B1:B5 A3:D3` (intersection), `(A1:A2,C1:C2)` (union), INDEX,
 * CHOOSE, IF, IFS, SWITCH and LET results, and OFFSET/INDIRECT used as range
 * operands are references, as are host results made with `createReference`
 * (../helper/reference.js) and variables or range operands the host resolves
 * through `yy.resolveReference` (the parser's "resolveReference" event).
 * Function arguments that are references reach `callFunction` as values
 * plus a `refs` descriptor; references never leak out of the evaluator.
 *
 * Lazy special forms: LET, LAMBDA, ISOMITTED, IF, IFS, IFERROR, IFNA,
 * CHOOSE and SWITCH evaluate only the arguments they need; INDEX, ROW,
 * COLUMN, ROWS, COLUMNS, ISREF, AREAS, OFFSET and INDIRECT are evaluated
 * here when their argument is a reference the evaluator can resolve (other
 * arguments, e.g. a host's reference markers, go through `callFunction`).
 * Special forms do not emit the `callFunction` event; a function registered
 * with `Parser#setFunction` under the same name takes precedence over them.
 * Such a host function can declare `returnsReference` (its `createReference`
 * results make it reference-capable: `ROWS(MYOFFSET(...))`, `INDEX(...)`)
 * and `referenceParams` (parameters that receive a reference argument
 * unread, as a `createReference` descriptor: ISFORMULA, CELL, OFFSET's base).
 *
 * Array lifting: a built-in function receiving an array where it expects a
 * scalar is called once per element (see ./function-traits.js).
 */
import { createLambda, isLambda } from "../functions/lambda";
import { etaLambda } from "../functions/eta";
import CUSTOM_FUNCTIONS from "../functions";
import SUPPORTED_FORMULAS from "../supported-formulas";
import {
  binaryOperation,
  finalSum,
  negate,
  percent,
} from "../evaluate-by-operator/excel-operators";
import {
  compare,
  errorCode,
  fail,
  isErrorString,
  normalizeNumber,
  toBoolean,
  toErrorValue,
  toNumber,
} from "../helper/value";
import {
  broadcast,
  checkArraySize,
  columnCount,
  firstElement,
  map2D,
  to2D,
} from "../helper/array";
import { toLabel } from "../helper/cell";
import {
  createReference,
  isReference,
  rememberCells,
} from "../helper/reference";
import { deriveShared, FOLD_RESULTS } from "../helper/shared-range";
import {
  MISSING,
  MAX_COLUMN_INDEX,
  MAX_ROW_INDEX,
  bindingName,
  isReferenceNode,
} from "./ast";
import {
  builtinArrayParams,
  givesElement,
  maximumArguments,
  missingArgument,
  normalizeArrayParams,
  readsCells,
  referenceOnly,
  refusesRange,
  sizedByRange,
  takesError,
  spanPolicy,
  unionPolicy,
  wrapsReference,
} from "./function-traits";

// The value of an argument that was left empty: an omitted LAMBDA parameter,
// IF(TRUE,,1), LET(a,,a). It passes through names, LET, LAMBDA, IF, CHOOSE,
// IFERROR and IFNA (ISOMITTED sees it) and is blank to everything else; a
// formula that ends in it is 0.
const OMITTED = Symbol("omitted");
const NOT_FOUND = Symbol("notFound");
const FALLBACK = Symbol("fallback");
const MAX_LAMBDA_DEPTH = 256;
// Safety nets for formulas whose cost is exponential in their length: a
// LAMBDA that calls itself twice, a chain of intersected unions.
const MAX_LAMBDA_CALLS = 2 ** 24;
const MAX_AREAS = 8192;
const NA = toErrorValue("N/A");

const BUILTIN_FUNCTIONS = new Set(
  SUPPORTED_FORMULAS.map((n) => n.toUpperCase())
);

/**
 * Functions whose arguments may be error values instead of aborting the
 * formula. Custom functions can opt in with `fn.acceptsErrors = true`.
 */
export const ERROR_TOLERANT = new Set([
  "ISERROR",
  "ISREF",
  "ISERR",
  "ISNA",
  "ERROR.TYPE",
  "TYPE",
  "ISBLANK",
  "ISLOGICAL",
  "ISNUMBER",
  "ISTEXT",
  "ISNONTEXT",
  "COUNT",
  "COUNTA",
  "VALUETOTEXT",
]);

// Calls that may evaluate to a reference (when not shadowed or overridden).
const REFERENCE_CALLS = new Set([
  "INDEX",
  "CHOOSE",
  "IF",
  "IFS",
  "SWITCH",
  "LET",
  "OFFSET",
  "INDIRECT",
  "SINGLE",
]);

/**
 * A reference value: one or more areas ({sheetName, r1, c1, r2, c2}).
 * `node` is the literal reference node it came from, read through the
 * original labels so hosts see `$` markers and sheet names as written.
 *
 * `span` marks a 3-D reference: {sheetName, endSheetName, rect}, without
 * areas until `pushSpan` asks the host for the sheets. Only the functions of
 * `spanPolicy` take one: any other function or reference operator is #VALUE!
 * and using it as a value (`Jan:Mar!A1*2`) #REF!, as in Excel.
 */
class Reference {
  constructor(areas, node = null, span = null) {
    if (areas.length > MAX_AREAS) {
      fail("NUM");
    }
    this.areas = areas;
    this.node = node;
    this.span = span;
    this.hasValue = false;
    this.value = void 0;
  }
}

// LAMBDAs made here take and return `Reference`s, so ROW(r) or SUMIF(r,...)
// in a body see the range the LAMBDA was called with. Called from anywhere
// else (MAP, a host) they deal in values only.
const REFERENCE_CALL = new WeakMap();

function lookup(scope, key) {
  while (scope) {
    const value = scope.vars.get(key);

    if (value !== void 0 || scope.vars.has(key)) {
      return value;
    }
    scope = scope.parent;
  }

  return NOT_FOUND;
}

function normalizeRange(value) {
  if (!Array.isArray(value)) {
    return isErrorString(value) ? toErrorValue(value) : value;
  }

  return deriveShared(value, "cells", cellValues);
}

// Error texts are error values and blank cells null: `undefined` in an array
// is a missing element (MAP(A1:A2,LAMBDA(x,IF(TRUE,,x)))).
function cellValues(value) {
  let copy = null;

  for (let i = 0; i < value.length; i++) {
    const row = value[i];

    if (!Array.isArray(row)) {
      if (row === void 0 || isErrorString(row)) {
        copy = copy || value.slice();
        copy[i] = row === void 0 ? null : toErrorValue(row);
      }
      continue;
    }
    let rowCopy = null;

    for (let j = 0; j < row.length; j++) {
      const cell = row[j];

      if (cell === void 0 || isErrorString(cell)) {
        rowCopy = rowCopy || row.slice();
        rowCopy[j] = cell === void 0 ? null : toErrorValue(cell);
      }
    }
    if (rowCopy) {
      copy = copy || value.slice();
      copy[i] = rowCopy;
    }
  }

  return copy || value;
}

function quoteSheet(sheetName) {
  return sheetName == null ? "" : `'${String(sheetName).replace(/'/g, "''")}'!`;
}

function cellLabel(sheetName, row, column) {
  return quoteSheet(sheetName) + toLabel({ index: row }, { index: column });
}

/**
 * Plain description of a reference: 0-based inclusive indexes, -1 marks a
 * whole row/column span (as in the callRangeValue contract).
 */
export function referenceInfo(rect) {
  const wholeColumns = rect.r1 === 0 && rect.r2 === MAX_ROW_INDEX;
  const wholeRows = rect.c1 === 0 && rect.c2 === MAX_COLUMN_INDEX;

  return {
    sheetName: rect.sheetName,
    startRow: wholeColumns ? -1 : rect.r1,
    startColumn: wholeRows ? -1 : rect.c1,
    endRow: wholeColumns ? -1 : rect.r2,
    endColumn: wholeRows ? -1 : rect.c2,
  };
}

function spanInfo({ sheetName, endSheetName, rect }) {
  return { ...referenceInfo(rect), sheetName, endSheetName };
}

function isTolerant(key) {
  if (ERROR_TOLERANT.has(key)) {
    return true;
  }
  const custom = CUSTOM_FUNCTIONS[key];

  return !!(custom && custom.acceptsErrors);
}

function safeScalar(fn) {
  return (...args) => {
    try {
      return fn(...args);
    } catch (ex) {
      return toErrorValue(ex);
    }
  };
}

function singleElement(value) {
  return Array.isArray(value) && value.length === 1 && value[0]?.length === 1
    ? value[0][0]
    : value;
}

/**
 * Formula results: 15-significant-digit noise removed, -0 → 0, non-finite
 * numbers → #NUM! and missing values → 0 (also inside arrays).
 */
function normalizeResult(value) {
  if (typeof value === "number") {
    return normalizeNumber(value);
  }
  if (value === void 0) {
    return 0;
  }
  if (!Array.isArray(value)) {
    return value;
  }
  let copy = null;

  for (let i = 0; i < value.length; i++) {
    const row = value[i];

    if (Array.isArray(row)) {
      let rowCopy = null;

      for (let j = 0; j < row.length; j++) {
        if (typeof row[j] === "number" || row[j] === void 0) {
          const number = normalizeResult(row[j]);

          if (!Object.is(number, row[j])) {
            rowCopy = rowCopy || row.slice();
            rowCopy[j] = number;
          }
        }
      }
      if (rowCopy) {
        copy = copy || value.slice();
        copy[i] = rowCopy;
      }
    } else if (typeof row === "number") {
      const number = normalizeNumber(row);

      if (!Object.is(number, row)) {
        copy = copy || value.slice();
        copy[i] = number;
      }
    }
  }

  return copy || value;
}

// Functions get `undefined` for an argument left empty (EDATE(,1) is #N/A)
// and null for a blank value, which hosts may return as `undefined`
// (EDATE(A1,1) with A1 empty is 31).
function blankAsNull(value) {
  return value === void 0 ? null : value;
}

// Function results: overflowed numbers (Infinity / NaN) are #NUM!.
function checkResult(value) {
  if (typeof value === "number" && !isFinite(value)) {
    fail("NUM");
  }

  return value;
}

function elementResult(value) {
  const scalar = Array.isArray(value) ? firstElement(value) : value;

  return typeof scalar === "number" && !isFinite(scalar)
    ? toErrorValue("NUM")
    : scalar;
}

// Per-element `refs` of a lifted call: lifted reference args point at the cell.
function elementRefs(refs, positions, grids, i, j) {
  if (refs.length === 0) {
    return refs;
  }
  let copy = null;

  for (let p = 0; p < positions.length; p++) {
    const ref = refs[positions[p]];

    if (ref && ref.startRow >= 0 && ref.startColumn >= 0) {
      const grid = grids[p];
      const r = grid.rows === 1 ? 0 : i;
      const c = grid.cols === 1 ? 0 : j;

      copy = copy || refs.slice();
      copy[positions[p]] = {
        sheetName: ref.sheetName,
        startRow: ref.startRow + r,
        startColumn: ref.startColumn + c,
        endRow: ref.startRow + r,
        endColumn: ref.startColumn + c,
      };
    }
  }

  return copy || refs;
}

export default class Evaluator {
  constructor(owner) {
    this.owner = owner;
    this.yy = owner.yy;
    this.depth = 0;
    this.lambdaCalls = 0;
  }

  /**
   * Evaluate a root node with fresh state. A host function may evaluate
   * another formula with the same parser, so the state of the formula that
   * called it is put back.
   */
  evaluateRoot(node) {
    const { depth, lambdaCalls } = this;

    this.yy = this.owner.yy;
    this.depth = 0;
    this.lambdaCalls = 0;
    try {
      if (
        node.type === "binary" &&
        !node.grouped &&
        (node.op === "+" || node.op === "-")
      ) {
        const left = this.evaluate(node.left, null);

        return normalizeResult(
          finalSum(node.op, left, this.evaluate(node.right, null))
        );
      }
      const value = this.evaluateAny(node, null, false);

      const result = value === OMITTED ? 0 : this.deref(value);

      return normalizeResult(
        node.type === "call" && givesElement(node.key)
          ? singleElement(result)
          : result
      );
    } finally {
      this.depth = depth;
      this.lambdaCalls = lambdaCalls;
    }
  }

  /**
   * Evaluate a node to a value (references are read).
   */
  evaluate(node, scope) {
    switch (node.type) {
      case "number":
        return isFinite(node.value) ? node.value : fail("NUM");
      case "string":
        return node.value;
      case "binary": {
        const left = this.evaluate(node.left, scope);
        const right = this.evaluate(node.right, scope);

        return binaryOperation(node.op, left, right);
      }
      case "cell":
        return this.evaluateCell(node, scope);
      case "range":
      case "wholeRange":
        return this.readNode(node);
      case "call":
      case "name":
      case "invoke":
      case "implicit":
      case "plus":
      case "intersect":
      case "union":
      case "rangeRef":
      case "sheetSpan":
        return this.deref(this.evaluateAny(node, scope, false));
      case "negate":
        return negate(this.evaluate(node.value, scope));
      case "percent":
        return percent(this.evaluate(node.value, scope));
      case "array":
        return node.rows.map((row) => row.slice());
      case "error":
        return this.yy.throwError(node.image);
      case "refError":
        return fail("REF");
      case "missing":
        return void 0;
      default:
        // legacyArray outside of a function call and unknown nodes.
        return fail("ERROR");
    }
  }

  /**
   * Evaluate, returning an error value instead of throwing.
   */
  evaluateSafe(node, scope) {
    try {
      return this.evaluate(node, scope);
    } catch (ex) {
      return toErrorValue(ex);
    }
  }

  /**
   * Evaluate, throwing when the result is an error value.
   */
  evaluateStrict(node, scope) {
    const value = this.evaluate(node, scope);

    if (value instanceof Error) {
      throw value;
    }

    return value;
  }

  /**
   * Evaluate a node, keeping references as `Reference` values and an empty
   * argument as `OMITTED`.
   *
   * @param {Object} node
   * @param {Object|null} scope
   * @param {Boolean} refMode The caller needs a reference (range operand,
   *   ROW argument, ...): OFFSET/INDIRECT are then resolved here.
   */
  evaluateAny(node, scope, refMode) {
    switch (node.type) {
      case "cell":
        if (scope && node.key) {
          const bound = lookup(scope, node.key);

          if (bound !== NOT_FOUND) {
            return bound;
          }
        }

        return new Reference([node.rect], node);
      case "range":
      case "wholeRange":
        return new Reference([node.rect], node);
      case "sheetSpan": {
        const { sheetName, endSheetName, target } = node;

        return new Reference([], null, {
          sheetName,
          endSheetName,
          rect: target.rect,
        });
      }
      case "intersect":
      case "union":
      case "rangeRef":
        return this.evaluateRef(node, scope);
      case "call":
        return this.evaluateCall(node, scope, refMode);
      case "name":
        return this.evaluateName(node, scope);
      case "invoke": {
        const callee = this.evaluate(node.callee, scope);

        if (!isLambda(callee)) {
          fail("VALUE");
        }

        return this.invokeLambda(callee, node.args, scope, refMode);
      }
      case "implicit":
        return this.evaluateImplicit(node, scope);
      case "plus": {
        // Excel's unary plus is a no-op (=+"a" is "a").
        const value = this.evaluateAny(node.value, scope, false);

        return value === OMITTED ? value : this.deref(value);
      }
      case "missing":
        return OMITTED;
      default:
        return this.evaluate(node, scope);
    }
  }

  evaluateAnySafe(node, scope, refMode) {
    try {
      return this.evaluateAny(node, scope, refMode);
    } catch (ex) {
      return toErrorValue(ex);
    }
  }

  // The operands of a reference operator lie on one sheet.
  checkSameSheet(areas) {
    for (let i = 1; i < areas.length; i++) {
      if (!this.yy.sameSheet(areas[0].sheetName, areas[i].sheetName)) {
        fail("VALUE");
      }
    }
  }

  /**
   * Evaluate a node that must be a reference.
   *
   * @returns {Reference}
   */
  evaluateRef(node, scope) {
    switch (node.type) {
      case "intersect": {
        const left = this.evaluateRef(node.left, scope);
        const right = this.evaluateRef(node.right, scope);
        const areas = [];

        left.areas.forEach((a) => {
          right.areas.forEach((b) => {
            this.checkSameSheet([a, b]);
            const rect = intersectRects(a, b);

            if (rect) {
              if (areas.length === MAX_AREAS) {
                fail("NUM");
              }
              areas.push(rect);
            }
          });
        });

        return areas.length ? new Reference(areas) : fail("NULL");
      }
      case "union": {
        const areas = [];

        node.items.forEach((item) => {
          areas.push(...this.evaluateRef(item, scope).areas);
        });
        this.checkSameSheet(areas);

        return new Reference(areas);
      }
      case "rangeRef": {
        const areas = this.evaluateRef(node.left, scope).areas.concat(
          this.evaluateRef(node.right, scope).areas
        );

        this.checkSameSheet(areas);

        return new Reference([boundingRect(areas)]);
      }
      default: {
        const value = this.evaluateAny(node, scope, true);

        if (value instanceof Error) {
          throw value;
        }
        const ref =
          value instanceof Reference ? value : this.hostReference(value, true);

        return ref && !ref.span ? ref : fail("VALUE");
      }
    }
  }

  /**
   * A host value standing for a reference (e.g. a host's reference marker
   * string returned by its OFFSET), resolved through `yy.resolveReference`.
   *
   * @returns {Reference|null}
   */
  hostReference(value, ask) {
    let info = null;

    if (isReference(value)) {
      info = value;
    } else if (
      ask &&
      this.yy.resolveReference &&
      (typeof value === "string" ||
        (typeof value === "object" &&
          value !== null &&
          !Array.isArray(value) &&
          !(value instanceof Error)))
    ) {
      info = this.yy.resolveReference(value);
    }
    if (!info) {
      return null;
    }
    const whole = (index, max) => (index < 0 ? max : index);

    const sheetName = info.sheetName == null ? null : info.sheetName;
    const { endSheetName } = info;
    const rect = {
      sheetName,
      r1: info.startRow < 0 ? 0 : info.startRow,
      c1: info.startColumn < 0 ? 0 : info.startColumn,
      r2: whole(info.endRow, MAX_ROW_INDEX),
      c2: whole(info.endColumn, MAX_COLUMN_INDEX),
    };

    return endSheetName == null
      ? new Reference([rect])
      : new Reference([], null, { sheetName, endSheetName, rect });
  }

  /**
   * Whether a node can evaluate to a reference (without evaluating it).
   */
  isReferenceCapable(node, scope) {
    switch (node.type) {
      case "cell":
        if (scope && node.key) {
          const bound = lookup(scope, node.key);

          if (bound !== NOT_FOUND) {
            return bound instanceof Reference || bound === OMITTED;
          }
        }

        return true;
      case "range":
      case "wholeRange":
      case "intersect":
      case "union":
      case "rangeRef":
      case "sheetSpan":
      case "invoke":
        return true;
      case "implicit":
        return this.isReferenceCapable(node.value, scope);
      case "name": {
        // Host variables may resolve to references (createReference).
        const bound = scope ? lookup(scope, node.key) : NOT_FOUND;

        return (
          bound === NOT_FOUND || bound === OMITTED || bound instanceof Reference
        );
      }
      case "call": {
        if (this.scopedCallee(node, scope) !== NOT_FOUND) {
          return true;
        }
        const custom = this.customFunction(node.name);

        // A host function declares `returnsReference` when it returns
        // `createReference` values (e.g. a host OFFSET or INDIRECT).
        return custom
          ? !!custom.returnsReference
          : REFERENCE_CALLS.has(node.key);
      }
      default:
        return false;
    }
  }

  /**
   * Value of a reference; an omitted argument is blank, other values pass
   * through.
   */
  deref(value) {
    if (!(value instanceof Reference)) {
      return value === OMITTED ? null : value;
    }
    if (value.hasValue) {
      return value.value;
    }
    if (value.span) {
      fail("REF");
    }
    if (value.areas.length !== 1) {
      fail("VALUE");
    }
    const result = value.node
      ? this.readNode(value.node)
      : this.readRect(value.areas[0]);

    value.hasValue = true;
    value.value = result;

    return result;
  }

  // Read a literal reference node through its original labels.
  readNode(node) {
    switch (node.type) {
      case "cell": {
        const value = this.yy.cellValue(node.image);

        return isErrorString(value) ? toErrorValue(value) : value;
      }
      case "range":
        return normalizeRange(this.yy.rangeValue(node.start, node.end));
      default:
        return normalizeRange(
          this.yy.wholeRangeValue(
            node.kind,
            node.sheetName,
            node.start,
            node.startAbsolute,
            node.end,
            node.endAbsolute
          )
        );
    }
  }

  evaluateCell(node, scope) {
    if (scope && node.key) {
      const bound = lookup(scope, node.key);

      if (bound !== NOT_FOUND) {
        return this.deref(bound);
      }
    }

    return this.readNode(node);
  }

  evaluateName(node, scope) {
    if (scope) {
      const bound = lookup(scope, node.key);

      if (bound !== NOT_FOUND) {
        return bound;
      }
    }

    let value;

    try {
      value = this.yy.callVariable(node.name);
    } catch (ex) {
      // A bare function name used as a value (GROUPBY(..., SUM),
      // BYROW(A1:C3, SUM)) is an eta-reduced LAMBDA, as in Excel.
      if (
        BUILTIN_FUNCTIONS.has(node.key) ||
        this.hasCustomFunction(node.name)
      ) {
        return etaLambda(node.key, (args) =>
          this.derefResult(
            this.callNamed(
              { ...node, type: "call", args: args.map(() => MISSING) },
              new Map(args.map((arg, i) => [i, arg === void 0 ? OMITTED : arg]))
            )
          )
        );
      }
      throw ex;
    }

    return this.hostReference(value, true) || value;
  }

  /** A function passed by its name, called with values. */
  callNamed(node, values) {
    return node.args.length > maximumArguments(node.key) &&
      !this.hasCustomFunction(node.name)
      ? fail("VALUE")
      : this.callEager(node, null, values);
  }

  /** What a LAMBDA gives to a function: a value, or undefined when missing. */
  derefResult(value) {
    const result = value === OMITTED ? void 0 : this.deref(value);

    // a blank cell counts as missing: SUM(MAP(A1,LAMBDA(x,x))) is #N/A
    return result === null ? void 0 : result;
  }

  hasCustomFunction(name) {
    return !!(this.yy.hasFunction && this.yy.hasFunction(name));
  }

  // The function registered with `Parser#setFunction` under `name`, if any.
  customFunction(name) {
    return this.hasCustomFunction(name) && this.yy.getFunction
      ? this.yy.getFunction(name) || null
      : null;
  }

  /**
   * Predicate of the parameters a host function takes as references
   * (`fn.referenceParams`): a reference argument there is passed unread,
   * as a `createReference` descriptor, or null when there is none.
   */
  referenceParams(node) {
    const custom = this.customFunction(node.name);

    if (!custom || custom.referenceParams === void 0) {
      return null;
    }
    const spec = normalizeArrayParams(custom.referenceParams);

    if (spec === true) {
      return () => true;
    }

    return typeof spec === "function" ? spec : null;
  }

  /**
   * What a LET or LAMBDA name means as the name of a call. A name bound to
   * anything but a LAMBDA does not hide the function of the same name:
   * LET(max,MAX(A1:A3),MAX(max,1)).
   */
  scopedCallee(node, scope) {
    const bound = scope ? lookup(scope, node.key) : NOT_FOUND;

    return bound !== NOT_FOUND &&
      !isLambda(bound) &&
      (BUILTIN_FUNCTIONS.has(node.key) || this.hasCustomFunction(node.name))
      ? NOT_FOUND
      : bound;
  }

  evaluateCall(node, scope, refMode) {
    const key = node.key;
    const bound = this.scopedCallee(node, scope);

    if (bound !== NOT_FOUND) {
      return isLambda(bound)
        ? this.invokeLambda(bound, node.args, scope, refMode)
        : fail("VALUE");
    }
    if (
      node.args.length > maximumArguments(key) &&
      !this.hasCustomFunction(node.name)
    ) {
      fail("VALUE");
    }
    const special = SPECIAL_FORMS[key];

    if (special && !this.hasCustomFunction(node.name)) {
      const result = special.call(this, node.args, scope, node, refMode);

      if (result !== FALLBACK) {
        return result;
      }
    } else if (
      !special &&
      !BUILTIN_FUNCTIONS.has(key) &&
      this.yy.getLambdaVariable &&
      !this.hasCustomFunction(node.name)
    ) {
      const named = this.yy.getLambdaVariable(node.name);

      if (named) {
        return this.invokeLambda(named, node.args, scope, refMode);
      }
    }

    return this.callEager(node, scope);
  }

  /**
   * Call a function with its evaluated arguments.
   *
   * @param {Object} node Call node.
   * @param {Object|null} scope
   * @param {Map} [preset] Arguments a special form already evaluated
   *   (index → value, possibly a Reference).
   */
  callEager(node, scope, preset) {
    const args = node.args;

    if (args.length === 1 && args[0].type === "legacyArray") {
      const items = args[0].items;

      // `[]` is an empty argument list.
      return this.finishCall(
        node,
        items.length === 1 && items[0] === "" ? [] : items.slice(),
        []
      );
    }
    const key = node.key;
    const folded = this.foldedCall(node);

    if (folded) {
      return checkResult(FOLD_RESULTS.get(key)(folded));
    }
    const custom = this.hasCustomFunction(node.name);
    const byReference = this.referenceParams(node);
    const params = [];
    const refs = [];
    let hasRefs = false;
    let range = null;

    for (let i = 0; i < args.length; i++) {
      const arg = args[i];
      const tolerant = this.takesError(node, params.length);

      let value;

      if (preset && preset.has(i)) {
        value = preset.get(i);
      } else {
        // Reference parameters of a host function are evaluated in reference
        // mode, so OFFSET/INDIRECT there are references too.
        const refMode = !!(byReference && byReference(params.length));

        value = tolerant
          ? this.evaluateAnySafe(arg, scope, refMode)
          : this.evaluateAny(arg, scope, refMode);
      }
      if (!custom && value !== OMITTED) {
        value = this.checkReferenceUse(node, i, scope, value, params);
        if (i === 0) {
          range = value;
        } else if (i === 2 && sizedByRange(key)) {
          value = sizedAs(value, range);
        }
      }
      if (value === OMITTED) {
        const missing = custom ? void 0 : missingArgument(key, params.length);

        if (missing instanceof Error && !tolerant) {
          throw missing;
        }
        params.push(missing);
        refs.push(null);
      } else if (value instanceof Reference) {
        hasRefs = true;
        if (value.span) {
          this.pushSpan(node, params, refs, value.span, tolerant, byReference);
        } else {
          this.pushReference(params, refs, value, key, tolerant, byReference);
        }
      } else {
        if (!tolerant && value instanceof Error) {
          throw value;
        }
        // COUNTA counts every element of an array, blank ones too
        params.push(
          key === "COUNTA" && Array.isArray(value)
            ? map2D(value, (element) => element ?? 0)
            : blankAsNull(value)
        );
        refs.push(null);
      }
    }

    return this.finishCall(node, params, hasRefs ? refs : []);
  }

  /**
   * The aggregates of the range of a call like `SUM(A$1:A9)`, if the host
   * keeps them; null: the range is read.
   */
  foldedCall({ name, key, args }) {
    if (
      args.length !== 1 ||
      (args[0].type !== "range" && args[0].type !== "wholeRange") ||
      !FOLD_RESULTS.has(key) ||
      this.hasCustomFunction(name)
    ) {
      return null;
    }

    return this.yy.foldRange(referenceInfo(args[0].rect));
  }

  /** Whether a function receives an error value as the argument `index`. */
  takesError({ name, key }, index) {
    return (
      isTolerant(key) ||
      (takesError(key, index) && !this.hasCustomFunction(name))
    );
  }

  /**
   * An argument of a built-in function that refuses ranges of several cells
   * there, or anything but a reference: #VALUE! when it is refused.
   */
  checkReferenceUse(node, argIndex, scope, value, params) {
    const { key, args } = node;
    const index = params.length;

    if (value instanceof Reference) {
      return !value.span && refusesRange(key, index) && !isSingleCell(value)
        ? toErrorValue("VALUE")
        : value;
    }
    if (value instanceof Error || !referenceOnly(key, index, params)) {
      return value;
    }
    const arg = args[argIndex];

    // A host may answer a name with the values of its range.
    if (
      arg.type === "name" &&
      (!scope || lookup(scope, arg.key) === NOT_FOUND)
    ) {
      return value;
    }

    return this.hostReference(value, true) || toErrorValue("VALUE");
  }

  /**
   * Append a reference argument (value + descriptor). Multi-area references
   * follow the function's union policy.
   */
  pushReference(params, refs, ref, key, tolerant, byReference) {
    const areas = ref.areas;

    if (areas.length > 1) {
      const policy = unionPolicy(key);

      if (policy === "spread") {
        areas.forEach((area) => {
          this.pushReference(
            params,
            refs,
            new Reference([area]),
            key,
            tolerant,
            byReference
          );
        });

        return;
      }
      let value;

      try {
        if (policy !== "flatten") {
          fail("VALUE");
        }
        const row = [];

        areas.forEach((area) => {
          to2D(this.readRect(area)).forEach((line) => row.push(...line));
        });
        value = [row];
      } catch (ex) {
        if (!tolerant) {
          throw ex;
        }
        value = toErrorValue(ex);
      }
      params.push(value);
      refs.push(null);

      return;
    }
    if (byReference && byReference(params.length)) {
      // Passed unread: the host reads what it needs (ISFORMULA, OFFSET, ...).
      // Only a reference written as whole rows/columns (A:A) has -1 spans;
      // A1:A1048576 keeps its bounds.
      const area = areas[0];
      const info = referenceInfo(area);
      const whole = ref.node && ref.node.type === "wholeRange";

      params.push(
        createReference(
          whole
            ? info
            : {
                sheetName: area.sheetName,
                startRow: area.r1,
                startColumn: area.c1,
                endRow: area.r2,
                endColumn: area.c2,
              }
        )
      );
      refs.push(info);

      return;
    }
    let value;

    try {
      value = this.deref(ref);
    } catch (ex) {
      if (!tolerant) {
        throw ex;
      }
      value = toErrorValue(ex);
    }
    if (!Array.isArray(value) && wrapsReference(key, params.length)) {
      value = [[blankAsNull(value)]];
    }
    if (readsCells(key, params.length)) {
      value = rememberCells(to2D(value), cellReferences(areas[0], value));
    }
    if (!tolerant && value instanceof Error) {
      throw value;
    }
    params.push(blankAsNull(value));
    refs.push(referenceInfo(areas[0]));
  }

  /**
   * Append a 3-D reference: per sheet, as one array or, to a host function
   * that declares `takesSheetSpan`, unread as a descriptor.
   */
  pushSpan(node, params, refs, span, tolerant, byReference) {
    const index = params.length;
    const custom = this.customFunction(node.name);

    if (custom && custom.takesSheetSpan && byReference && byReference(index)) {
      const info = spanInfo(span);

      params.push(createReference(info));
      refs.push(info);

      return;
    }
    const policy = spanPolicy(node.key, index);

    try {
      if (!policy) {
        fail("VALUE");
      }
      const areas = this.spanAreas(span);
      const values = areas.map((area) => {
        const value = this.readRect(area);

        // The cells of a sheet, not a typed argument: SUM skips text there.
        return Array.isArray(value) ? value : [[value]];
      });

      if (policy === "spread") {
        values.forEach((value, i) => {
          params.push(value);
          refs.push(referenceInfo(areas[i]));
        });

        return;
      }
      const rows = values.flatMap(to2D);

      params.push(policy === "stack" ? padRows(rows) : [rows.flat()]);
      refs.push(null);
    } catch (ex) {
      if (!tolerant) {
        throw ex;
      }
      params.push(toErrorValue(ex));
      refs.push(null);
    }
  }

  // One area per sheet, in the order of the tabs.
  spanAreas({ sheetName, endSheetName, rect }) {
    const sheets = this.yy.sheetSpan(sheetName, endSheetName);

    if (!sheets || sheets.length === 0) {
      fail("REF");
    }
    if (sheets.length > MAX_AREAS) {
      fail("NUM");
    }

    return sheets.map((name) => ({ ...rect, sheetName: name }));
  }

  finishCall(node, params, refs) {
    const acceptsArrays = this.arrayParams(node);

    if (acceptsArrays) {
      const positions = [];

      for (let i = 0; i < params.length; i++) {
        if (Array.isArray(params[i]) && !acceptsArrays(i)) {
          positions.push(i);
        }
      }
      if (positions.length > 0) {
        return this.callLifted(node, params, refs, positions);
      }
    }

    const result = this.yy.callFunction(node.name, params, refs);

    if (result === void 0) {
      return OMITTED;
    }

    return this.hostReference(result, false) || checkResult(result);
  }

  /**
   * Array-parameter predicate of a call, or null when nothing is lifted.
   */
  arrayParams(node) {
    const key = node.key;
    let spec;
    const custom =
      this.yy.getFunction && this.hasCustomFunction(node.name)
        ? this.yy.getFunction(node.name)
        : null;

    if (custom && custom.arrayParams !== void 0) {
      spec = normalizeArrayParams(custom.arrayParams);
    } else if (BUILTIN_FUNCTIONS.has(key)) {
      const own = CUSTOM_FUNCTIONS[key];

      spec =
        own && own.arrayParams !== void 0
          ? normalizeArrayParams(own.arrayParams)
          : builtinArrayParams(key);
    } else {
      return null;
    }

    return typeof spec === "function" ? spec : null;
  }

  /**
   * Call a scalar function once per element of its array arguments (at
   * `positions`), with Excel broadcasting: single rows/columns repeat,
   * positions outside a smaller array are #N/A.
   */
  callLifted(node, params, refs, positions) {
    const grids = positions.map((k) => {
      const matrix = to2D(params[k]);

      return { matrix, rows: matrix.length, cols: columnCount(matrix) };
    });
    let rows = 1;
    let cols = 1;

    grids.forEach((grid) => {
      rows = Math.max(rows, grid.rows);
      cols = Math.max(cols, grid.cols);
    });
    checkArraySize(rows, cols);
    const result = new Array(rows);

    for (let i = 0; i < rows; i++) {
      const line = new Array(cols);

      for (let j = 0; j < cols; j++) {
        const args = params.slice();
        let element = null;

        for (let p = 0; p < positions.length; p++) {
          const grid = grids[p];
          const r = grid.rows === 1 ? 0 : i;
          const c = grid.cols === 1 ? 0 : j;
          const row = grid.matrix[r];

          if (!row || c >= row.length) {
            element = NA;
            break;
          }
          const value = row[c];

          if (
            element === null &&
            value instanceof Error &&
            !this.takesError(node, positions[p])
          ) {
            element = value;
          }
          args[positions[p]] = value;
        }
        if (element === null) {
          try {
            element = elementResult(
              this.yy.callFunction(
                node.name,
                args,
                elementRefs(refs, positions, grids, i, j)
              )
            );
          } catch (ex) {
            element = toErrorValue(ex);
          }
        }
        line[j] = element;
      }
      result[i] = line;
    }

    return result;
  }

  makeLambda(params, body, closure) {
    const call = (args, refMode) => {
      if (args.length > params.length) {
        fail("VALUE");
      }
      if (
        this.depth >= MAX_LAMBDA_DEPTH ||
        this.lambdaCalls >= MAX_LAMBDA_CALLS
      ) {
        fail("NUM");
      }
      this.lambdaCalls += 1;
      const vars = new Map();

      for (let i = 0; i < params.length; i++) {
        const value = args[i];

        vars.set(
          params[i],
          value === void 0 || value === OMITTED ? OMITTED : value
        );
      }
      this.depth += 1;
      try {
        return this.evaluateAny(body, { vars, parent: closure }, refMode);
      } finally {
        this.depth -= 1;
      }
    };
    const fn = createLambda(
      params,
      (args) => this.derefResult(call(args, false)),
      (args) => {
        const value = call(args, false);

        return value === OMITTED ? void 0 : value;
      }
    );

    REFERENCE_CALL.set(fn, call);

    return fn;
  }

  invokeLambda(fn, argNodes, scope, refMode) {
    const call = REFERENCE_CALL.get(fn);
    const values = argNodes.map((arg) =>
      this.evaluateAnySafe(arg, scope, false)
    );

    return call
      ? call(values, refMode)
      : fn(
          ...values.map((value) =>
            value === OMITTED ? void 0 : this.derefSafe(value)
          )
        );
  }

  derefSafe(value) {
    try {
      return this.deref(value);
    } catch (ex) {
      return toErrorValue(ex);
    }
  }

  // Value of an optional branch argument: missing → 0 (Excel).
  branchValue(node, scope) {
    return node === MISSING ? 0 : this.evaluateSafe(node, scope);
  }

  // Branch of IFS or SWITCH, which give an empty one as 0.
  evaluateFilledBranch(node, scope, refMode) {
    const value = this.evaluateAny(node, scope, refMode);

    return value === OMITTED ? 0 : value;
  }

  readRect(rect) {
    const { sheetName, r1, c1, r2, c2 } = rect;
    const wholeColumns = r1 === 0 && r2 === MAX_ROW_INDEX;
    const wholeRows = c1 === 0 && c2 === MAX_COLUMN_INDEX;

    if (wholeColumns && !wholeRows) {
      return normalizeRange(
        this.yy.wholeRangeValue("columns", sheetName, c1, false, c2, false)
      );
    }
    if (wholeRows && !wholeColumns) {
      return normalizeRange(
        this.yy.wholeRangeValue("rows", sheetName, r1, false, r2, false)
      );
    }
    if (r1 === r2 && c1 === c2) {
      const value = this.yy.cellValue(cellLabel(sheetName, r1, c1));

      return isErrorString(value) ? toErrorValue(value) : value;
    }

    return normalizeRange(
      this.yy.rangeValue(cellLabel(sheetName, r1, c1), cellLabel(null, r2, c2))
    );
  }

  evaluateImplicit(node, scope) {
    const ref = this.evaluateAny(node.value, scope, true);

    if (!(ref instanceof Reference)) {
      const value = firstElement(ref);

      return value === void 0 ? OMITTED : value;
    }
    if (ref.span || ref.areas.length !== 1) {
      return fail("VALUE");
    }
    const rect = ref.areas[0];

    if (rect.r1 === rect.r2 && rect.c1 === rect.c2) {
      return ref;
    }
    const options = (this.yy.getOptions && this.yy.getOptions()) || {};
    const row = pickNumber(options.row, options.r);
    const column = pickNumber(options.column, options.col, options.c);
    const rowInside = row !== null && row >= rect.r1 && row <= rect.r2;
    const columnInside =
      column !== null && column >= rect.c1 && column <= rect.c2;

    if (rect.c1 === rect.c2 && rowInside) {
      return new Reference([{ ...rect, r1: row, r2: row }]);
    }
    if (rect.r1 === rect.r2 && columnInside) {
      return new Reference([{ ...rect, c1: column, c2: column }]);
    }
    if (rowInside && columnInside) {
      return new Reference([
        { ...rect, r1: row, r2: row, c1: column, c2: column },
      ]);
    }

    return fail("VALUE");
  }
}

function readReference(rect, value) {
  const ref = new Reference([rect]);

  ref.hasValue = true;
  ref.value = value;

  return ref;
}

/** The cells, rows and columns of an area that has been read. */
function cellReferences({ sheetName, r1, c1, c2 }, matrix) {
  return {
    element: (i, j) =>
      readReference(
        { sheetName, r1: r1 + i, c1: c1 + j, r2: r1 + i, c2: c1 + j },
        matrix[i][j]
      ),
    row: (i) =>
      readReference({ sheetName, r1: r1 + i, c1, r2: r1 + i, c2 }, [
        matrix[i].slice(),
      ]),
    column: (j) =>
      readReference(
        {
          sheetName,
          r1,
          c1: c1 + j,
          r2: r1 + matrix.length - 1,
          c2: c1 + j,
        },
        matrix.map((row) => [row[j]])
      ),
  };
}

function pickNumber(...values) {
  for (let i = 0; i < values.length; i++) {
    if (typeof values[i] === "number" && isFinite(values[i])) {
      return values[i];
    }
  }

  return null;
}

function intersectRects(a, b) {
  const rect = {
    sheetName: a.sheetName,
    r1: Math.max(a.r1, b.r1),
    c1: Math.max(a.c1, b.c1),
    r2: Math.min(a.r2, b.r2),
    c2: Math.min(a.c2, b.c2),
  };

  return rect.r1 > rect.r2 || rect.c1 > rect.c2 ? null : rect;
}

function boundingRect(areas) {
  const rect = { ...areas[0] };

  for (let i = 1; i < areas.length; i++) {
    const area = areas[i];

    rect.r1 = Math.min(rect.r1, area.r1);
    rect.c1 = Math.min(rect.c1, area.c1);
    rect.r2 = Math.max(rect.r2, area.r2);
    rect.c2 = Math.max(rect.c2, area.c2);
  }

  return rect;
}

function padRows(rows) {
  const width = columnCount(rows);

  return rows.map((row) =>
    row.length < width
      ? row.concat(new Array(width - row.length).fill(null))
      : row
  );
}

function isSingleCell({ areas }) {
  return (
    areas.length === 1 &&
    areas[0].r1 === areas[0].r2 &&
    areas[0].c1 === areas[0].c2
  );
}

/**
 * The cells SUMIF adds: from the first cell of `sum_range`, as many as
 * `range` has.
 */
function sizedAs(value, range) {
  if (
    !(value instanceof Reference && range instanceof Reference) ||
    value.areas.length !== 1 ||
    range.areas.length !== 1
  ) {
    return value;
  }
  const rect = value.areas[0];
  const sized = sizedRect(rect, range.areas[0]);

  return sized.r2 === rect.r2 && sized.c2 === rect.c2
    ? value
    : new Reference([sized]);
}

/** The area at the first cell of `rect` with the size of `shape`. */
export function sizedRect(rect, shape) {
  return {
    ...rect,
    r2: Math.min(rect.r1 + shape.r2 - shape.r1, MAX_ROW_INDEX),
    c2: Math.min(rect.c1 + shape.c2 - shape.c1, MAX_COLUMN_INDEX),
  };
}

function singleArea(ref) {
  if (ref.span) {
    fail("VALUE");
  }

  return ref.areas.length === 1 ? ref.areas[0] : fail("REF");
}

// Optional integer argument (blank → `fallback`).
function integerArg(value, fallback) {
  if (value === void 0 || value === null) {
    return fallback;
  }

  return Math.trunc(toNumber(value));
}

/**
 * INDEX(reference, row, [column], [area]) as a reference.
 */
function indexReference(ref, rowArg, columnArg, areaArg, columnOmitted) {
  const area = integerArg(areaArg, 1);

  if (area < 1) {
    fail("VALUE");
  }
  if (area > ref.areas.length) {
    fail("REF");
  }
  const rect = ref.areas[area - 1];
  const rows = rect.r2 - rect.r1 + 1;
  const cols = rect.c2 - rect.c1 + 1;
  let row = integerArg(rowArg, 0);
  let column = integerArg(columnArg, 0);

  if (row < 0 || column < 0) {
    fail("VALUE");
  }
  if (columnOmitted && rows === 1 && cols > 1) {
    // A single row with one index: the index selects the column.
    column = row;
    row = 0;
  } else if (columnOmitted && rows > 1 && cols > 1) {
    fail("REF");
  }
  if (row > rows || column > cols) {
    fail("REF");
  }

  return new Reference([
    {
      sheetName: rect.sheetName,
      r1: row ? rect.r1 + row - 1 : rect.r1,
      r2: row ? rect.r1 + row - 1 : rect.r2,
      c1: column ? rect.c1 + column - 1 : rect.c1,
      c2: column ? rect.c1 + column - 1 : rect.c2,
    },
  ]);
}

const pickBoolean = safeScalar((condition, whenTrue, whenFalse) => {
  if (condition instanceof Error) {
    return condition;
  }

  return toBoolean(condition) ? whenTrue : whenFalse;
});

function isNA(value) {
  return value instanceof Error && errorCode(value) === "#N/A";
}

function isAnyError(value) {
  return value instanceof Error;
}

function containsError(value, test) {
  for (let i = 0; i < value.length; i++) {
    const row = value[i];

    if (Array.isArray(row)) {
      for (let j = 0; j < row.length; j++) {
        if (test(row[j])) {
          return true;
        }
      }
    } else if (test(row)) {
      return true;
    }
  }

  return false;
}

function makeIfError(test) {
  return function ifError(args, scope) {
    if (args.length !== 2) {
      return FALLBACK;
    }
    let value = this.evaluateAnySafe(args[0], scope, false);

    if (value === OMITTED) {
      return value;
    }
    value = this.derefSafe(value);
    if (Array.isArray(value)) {
      if (!containsError(value, test)) {
        return value;
      }
      const alternative = this.branchValue(args[1], scope);

      return broadcast([value, alternative], (v, alt) => (test(v) ? alt : v));
    }
    if (test(value)) {
      return this.evaluateAny(args[1], scope, false);
    }

    return value;
  };
}

function chooseIndex(index, count) {
  const n = Math.trunc(toNumber(index));

  if (n < 1 || n > count) {
    fail("VALUE");
  }

  return n;
}

/**
 * ROW/COLUMN/ROWS/COLUMNS-style form: computed from the reference when the
 * single argument is one the evaluator resolves; other arguments (arrays,
 * host reference markers, no argument) go through callFunction.
 */
function referenceForm(compute) {
  return function form(args, scope, node) {
    if (
      args.length !== 1 ||
      args[0] === MISSING ||
      !this.isReferenceCapable(args[0], scope)
    ) {
      return FALLBACK;
    }
    const value = this.evaluateAny(args[0], scope, true);

    if (value instanceof Reference) {
      return compute(value);
    }
    if (value === OMITTED) {
      fail("VALUE");
    }

    return this.callEager(node, scope, new Map([[0, value]]));
  };
}

const CELL_INFO = ["row", "col", "address", "contents"];

function sheetPrefix(sheetName) {
  const name = String(sheetName);

  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name)
    ? name
    : `'${name.replace(/'/g, "''")}'`;
}

function numbersBetween(start, end, vertical) {
  if (start === end) {
    return start + 1;
  }
  const out = [];

  for (let i = start; i <= end; i++) {
    out.push(i + 1);
  }

  return vertical ? out.map((n) => [n]) : [out];
}

const SPECIAL_FORMS = Object.assign(Object.create(null), {
  LET(args, scope, node, refMode) {
    const count = args.length;

    if (count < 3 || count % 2 === 0) {
      return fail("VALUE");
    }
    const names = new Set();
    let inner = scope;

    // One frame per binding: a value (and any LAMBDA it creates) only sees
    // the names bound before it, so a LET name cannot refer to itself.
    for (let i = 0; i < count - 1; i += 2) {
      const key = bindingName(args[i]);

      if (!key || names.has(key)) {
        fail("VALUE");
      }
      names.add(key);
      const value = this.evaluateAnySafe(args[i + 1], inner, false);

      inner = { vars: new Map([[key, value]]), parent: inner };
    }

    return this.evaluateAny(args[count - 1], inner, refMode);
  },

  LAMBDA(args, scope) {
    const count = args.length;

    if (count < 1 || args[count - 1] === MISSING) {
      return fail("VALUE");
    }
    const params = [];

    for (let i = 0; i < count - 1; i++) {
      const key = bindingName(args[i], true);

      if (!key || params.indexOf(key) !== -1) {
        fail("VALUE");
      }
      params.push(key);
    }

    return this.makeLambda(params, args[count - 1], scope);
  },

  ISOMITTED(args, scope) {
    if (args.length !== 1) {
      return fail("VALUE");
    }

    return this.evaluateAnySafe(args[0], scope, false) === OMITTED;
  },

  IF(args, scope, node, refMode) {
    if (args.length < 2 || args.length > 3) {
      return FALLBACK;
    }
    const condition =
      args[0] === MISSING ? false : this.evaluateStrict(args[0], scope);

    if (Array.isArray(condition)) {
      const whenTrue = this.branchValue(args[1], scope);
      const whenFalse =
        args.length === 3 ? this.branchValue(args[2], scope) : false;

      return broadcast([condition, whenTrue, whenFalse], pickBoolean);
    }
    const branch = toBoolean(condition) ? args[1] : args[2];

    if (branch === void 0) {
      return false;
    }

    return this.evaluateAny(branch, scope, refMode);
  },

  IFS(args, scope, node, refMode) {
    const count = args.length;

    if (count < 2 || count % 2 !== 0) {
      return FALLBACK;
    }
    for (let i = 0; i < count; i += 2) {
      const condition = this.evaluateStrict(args[i], scope);

      if (Array.isArray(condition)) {
        const values = [condition, this.branchValue(args[i + 1], scope)];

        for (let k = i + 2; k < count; k++) {
          values.push(this.branchValue(args[k], scope));
        }

        return broadcast(
          values,
          safeScalar((...items) => {
            for (let k = 0; k < items.length; k += 2) {
              if (items[k] instanceof Error) {
                return items[k];
              }
              if (toBoolean(items[k])) {
                return items[k + 1];
              }
            }

            return toErrorValue("N/A");
          })
        );
      }
      if (toBoolean(condition)) {
        return this.evaluateFilledBranch(args[i + 1], scope, refMode);
      }
    }

    return fail("N/A");
  },

  IFERROR: makeIfError(isAnyError),

  IFNA: makeIfError(isNA),

  CHOOSE(args, scope, node, refMode) {
    if (args.length < 2) {
      return FALLBACK;
    }
    const index = this.evaluateStrict(args[0], scope);

    if (Array.isArray(index)) {
      const values = args.slice(1).map((arg) => this.branchValue(arg, scope));

      return broadcast(
        [index, ...values],
        safeScalar((i, ...items) => {
          if (i instanceof Error) {
            return i;
          }

          return items[chooseIndex(i, items.length) - 1];
        })
      );
    }

    return this.evaluateAny(
      args[chooseIndex(index, args.length - 1)],
      scope,
      refMode
    );
  },

  SWITCH(args, scope, node, refMode) {
    const count = args.length;

    if (count < 2) {
      return FALLBACK;
    }
    const rest = count - 1;
    const pairs = Math.floor(rest / 2);
    const hasDefault = rest % 2 === 1;
    const value = this.evaluateStrict(args[0], scope);

    if (Array.isArray(value)) {
      const values = args.slice(1).map((arg) => this.branchValue(arg, scope));

      return broadcast(
        [value, ...values],
        safeScalar((v, ...items) => {
          if (v instanceof Error) {
            return v;
          }
          for (let p = 0; p < pairs; p++) {
            if (items[2 * p] instanceof Error) {
              return items[2 * p];
            }
            if (compare(v, items[2 * p]) === 0) {
              return items[2 * p + 1];
            }
          }

          return hasDefault ? items[items.length - 1] : toErrorValue("N/A");
        })
      );
    }
    for (let p = 0; p < pairs; p++) {
      const candidate = firstElement(
        this.evaluateStrict(args[1 + 2 * p], scope)
      );

      if (compare(value, candidate) === 0) {
        return this.evaluateFilledBranch(args[2 + 2 * p], scope, refMode);
      }
    }
    if (hasDefault) {
      return this.evaluateFilledBranch(args[count - 1], scope, refMode);
    }

    return fail("N/A");
  },

  /**
   * INDEX over a reference returns a reference (A1:INDEX(B:B,5),
   * ROW(INDEX(A1:C5,2,0)), INDEX((A1:B2,D1:E2),1,1,2)). Array row/column
   * arguments and non-reference arrays use the INDEX function.
   */
  INDEX(args, scope, node) {
    const count = args.length;

    if (
      count < 2 ||
      count > 4 ||
      args[0] === MISSING ||
      !this.isReferenceCapable(args[0], scope)
    ) {
      return FALLBACK;
    }
    const first = this.evaluateAny(args[0], scope, true);
    const preset = new Map([[0, first]]);
    const numbers = [];

    for (let k = 1; k < count; k++) {
      const value =
        args[k] === MISSING ? void 0 : this.evaluateStrict(args[k], scope);

      preset.set(k, value);
      numbers.push(value);
    }
    if (first === OMITTED || first?.span) {
      fail("VALUE");
    }
    if (!(first instanceof Reference) || numbers.some(Array.isArray)) {
      return this.callEager(node, scope, preset);
    }

    return indexReference(first, numbers[0], numbers[1], numbers[2], count < 3);
  },

  /**
   * OFFSET where a reference is needed (`OFFSET(A1,1,1):C5`, `ROWS(...)`);
   * elsewhere it is left to the host's OFFSET.
   */
  OFFSET(args, scope, node, refMode) {
    const count = args.length;

    if (
      !refMode ||
      count < 3 ||
      count > 5 ||
      args[0] === MISSING ||
      !this.isReferenceCapable(args[0], scope)
    ) {
      return FALLBACK;
    }
    const rect = singleArea(this.evaluateRef(args[0], scope));
    const number = (k, fallback) =>
      k < count && args[k] !== MISSING
        ? integerArg(this.evaluateStrict(args[k], scope), fallback)
        : fallback;
    const rows = number(1, 0);
    const cols = number(2, 0);
    const height = number(3, rect.r2 - rect.r1 + 1);
    const width = number(4, rect.c2 - rect.c1 + 1);

    if (height === 0 || width === 0) {
      fail("REF");
    }
    const top = rect.r1 + rows;
    const left = rect.c1 + cols;
    const area = {
      sheetName: rect.sheetName,
      r1: height > 0 ? top : top + height + 1,
      r2: height > 0 ? top + height - 1 : top,
      c1: width > 0 ? left : left + width + 1,
      c2: width > 0 ? left + width - 1 : left,
    };

    if (
      area.r1 < 0 ||
      area.c1 < 0 ||
      area.r2 > MAX_ROW_INDEX ||
      area.c2 > MAX_COLUMN_INDEX
    ) {
      fail("REF");
    }

    return new Reference([area]);
  },

  /**
   * INDIRECT (A1 style) where a reference is needed; elsewhere it is left
   * to the host's INDIRECT.
   */
  INDIRECT(args, scope, node, refMode) {
    if (!refMode || args.length < 1 || args.length > 2 || args[0] === MISSING) {
      return FALLBACK;
    }
    const text = firstElement(this.evaluateStrict(args[0], scope));

    if (
      args.length === 2 &&
      args[1] !== MISSING &&
      !toBoolean(firstElement(this.evaluateStrict(args[1], scope)))
    ) {
      // R1C1 text is resolved by the host only.
      fail("REF");
    }
    if (typeof text !== "string") {
      fail("REF");
    }
    let target;

    try {
      target = this.owner.parseToAst(text.trim());
    } catch (ex) {
      target = null;
    }
    if (!target || !isReferenceNode(target)) {
      fail("REF");
    }

    return new Reference([target.rect]);
  },

  ROW: referenceForm((ref) => {
    const rect = singleArea(ref);

    return numbersBetween(rect.r1, rect.r2, true);
  }),

  COLUMN: referenceForm((ref) => {
    const rect = singleArea(ref);

    return numbersBetween(rect.c1, rect.c2, false);
  }),

  ROWS: referenceForm((ref) => {
    const rect = singleArea(ref);

    return rect.r2 - rect.r1 + 1;
  }),

  COLUMNS: referenceForm((ref) => {
    const rect = singleArea(ref);

    return rect.c2 - rect.c1 + 1;
  }),

  /**
   * CELL("row" | "col" | "address" | "contents", reference) for references
   * the evaluator resolves (CELL("row", INDEX(A1:C5,2,0))); other info
   * types and other arguments are left to the host's CELL.
   */
  CELL(args, scope, node) {
    if (
      args.length !== 2 ||
      args[1] === MISSING ||
      !this.isReferenceCapable(args[1], scope)
    ) {
      return FALLBACK;
    }
    const info = args[0] === MISSING ? void 0 : this.evaluate(args[0], scope);
    const ref = this.evaluateAny(args[1], scope, true);
    const kind = typeof info === "string" ? info.toLowerCase() : null;

    if (
      !(ref instanceof Reference) ||
      ref.span ||
      ref.areas.length !== 1 ||
      CELL_INFO.indexOf(kind) === -1
    ) {
      return this.callEager(
        node,
        scope,
        new Map([
          [0, info],
          [1, ref],
        ])
      );
    }
    const { sheetName, r1, c1 } = ref.areas[0];

    switch (kind) {
      case "row":
        return r1 + 1;
      case "col":
        return c1 + 1;
      case "contents":
        return this.readRect({ sheetName, r1, c1, r2: r1, c2: c1 });
      default:
        return (
          (sheetName == null ? "" : `${sheetPrefix(sheetName)}!`) +
          toLabel(
            { index: r1, isAbsolute: true },
            { index: c1, isAbsolute: true }
          )
        );
    }
  },

  // The form in which Excel stores the operator @.
  SINGLE(args, scope) {
    if (args.length !== 1) {
      return fail("VALUE");
    }

    return this.evaluateImplicit({ value: args[0] }, scope);
  },

  ISREF(args, scope) {
    if (args.length !== 1 || args[0] === MISSING) {
      return FALLBACK;
    }

    return this.evaluateAnySafe(args[0], scope, true) instanceof Reference;
  },

  AREAS(args, scope) {
    if (
      args.length !== 1 ||
      args[0] === MISSING ||
      !this.isReferenceCapable(args[0], scope)
    ) {
      return fail("VALUE");
    }

    return this.evaluateRef(args[0], scope).areas.length;
  },
});

export const SPECIAL_FORM_NAMES = Object.keys(SPECIAL_FORMS);
