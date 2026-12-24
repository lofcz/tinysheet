import Emitter from "tiny-emitter";
import { utils } from "@lofcz/formulajs";
import evaluateByOperator from "./evaluate-by-operator/evaluate-by-operator";
import {
  Parser as GrammarParser,
  parseToAst,
} from "./grammar-parser/grammar-parser";
import { collectReferences } from "./grammar-parser/references";
import { isLambda } from "./functions/lambda";
import { callShared } from "./helper/shared-range";
import { isReference } from "./helper/reference";
import errorParser, {
  isValidStrict as isErrorValid,
  ERROR,
  ERROR_CALC,
  ERROR_NAME,
  ERROR_VALUE,
} from "./error";
import {
  extractLabel,
  toLabel,
  columnIndexToLabel,
  rowIndexToLabel,
} from "./helper/cell";

/**
 * @class Parser
 */
class Parser extends Emitter {
  constructor() {
    super();
    this.parser = new GrammarParser();
    this.parser.yy = {
      throwError: (errorName) => this._throwError(errorName),
      callVariable: (variable) => this._callVariable(variable),
      callFunction: (name, params, refs) =>
        this._callFunction(name, params, refs),
      cellValue: (value) => this._callCellValue(value),
      rangeValue: (start, end) => this._callRangeValue(start, end),
      wholeRangeValue: (kind, sheetName, start, startAbs, end, endAbs) =>
        this._callWholeRangeValue(
          kind,
          sheetName,
          start,
          startAbs,
          end,
          endAbs
        ),
      hasFunction: (name) => this.getFunction(name) !== void 0,
      getFunction: (name) => this.getFunction(name),
      resolveReference: (value) => this._resolveReference(value),
      foldRange: (reference) => this._foldRange(reference),
      sameSheet: (a, b) => this._isSameSheet(a, b),
      sheetSpan: (first, last) => this._resolveSheetSpan(first, last),
      criterionResults: (reference, count) =>
        this._resolveCriterion(reference, count),
      spillSize: (reference) => this._resolveSpill(reference),
      getLambdaVariable: (name) => this._getLambdaVariable(name),
      getOptions: () => this.options,
    };
    this.variables = Object.create(null);
    // Upper-case name -> name as set, for the case-insensitive lookup.
    this.variableNames = Object.create(null);
    this.functions = Object.create(null);
    this.options = Object.create(null);
    /**
     * Regional settings of the formulas, see `utils.locale.withLocale` of
     * formulajs; without them those of the United States. To change them set
     * another object.
     */
    this.locale = null;
    this.parseDepth = 0;

    this.setVariable("TRUE", true)
      .setVariable("FALSE", false)
      .setVariable("NULL", null);
  }

  /**
   * Parse formula expression.
   *
   * @param {string} expression to parse.
   * @param {object} options additional params.
   * @param {string} options.sheetId id of sheet which the formula expression belongs to.
   * @return {*} Returns an object with tow properties `error` and `result`.
   */
  parse(expression, options) {
    let result = null;
    let error = null;
    // A host function may parse another formula while this one is evaluated.
    const outerOptions = this.options;

    this.options = options;
    this.parseDepth += 1;

    try {
      if (expression === "") {
        result = "";
      } else {
        // for this formula only: other parsers have settings of their own
        result = utils.locale.withLocale(this.locale, () =>
          this.parser.parse(expression)
        );
      }
    } catch (ex) {
      const message = errorParser(ex.message);

      if (message) {
        error = message;
      } else {
        error = errorParser(ERROR);
      }
    } finally {
      this.parseDepth -= 1;
      if (this.parseDepth > 0) {
        this.options = outerOptions;
      }
    }

    if (result instanceof Error) {
      error = errorParser(result.message) || errorParser(ERROR);
      result = null;
    } else if (isLambda(result)) {
      // A LAMBDA that is never called cannot be a cell value.
      error = errorParser(ERROR_CALC);
      result = null;
    }

    return {
      error,
      result,
    };
  }

  /**
   * Set predefined variable name which can be visible while parsing formula expression.
   *
   * @param {String} name Variable name.
   * @param {*} value Variable value.
   * @returns {Parser}
   */
  setVariable(name, value) {
    this.variables[name] = value;
    this.variableNames[String(name).toUpperCase()] = name;

    return this;
  }

  /**
   * Get variable name.
   *
   * @param {String} name Variable name.
   * @returns {*}
   */
  getVariable(name) {
    return this.variables[name];
  }

  /**
   * Retrieve variable value by its name.
   *
   * @param name Variable name.
   * @returns {*}
   * @private
   */
  _callVariable(name) {
    let value = this._findVariable(name);

    this.emit("callVariable", name, (newValue) => {
      if (newValue !== void 0) {
        value = newValue;
      }
    });

    if (value === void 0) {
      throw Error(ERROR_NAME);
    }

    return value;
  }

  /**
   * LAMBDA stored as a variable (e.g. a named function), callable as `NAME(...)`.
   *
   * @param {String} name
   * @returns {Function|undefined}
   * @private
   */
  _getLambdaVariable(name) {
    const value = this._findVariable(name);

    return isLambda(value) ? value : void 0;
  }

  /**
   * Value of a variable as a formula reads it: names are case-insensitive
   * (`true` is TRUE), a variable of exactly this spelling comes first.
   *
   * @param {String} name
   * @returns {*}
   * @private
   */
  _findVariable(name) {
    const value = this.getVariable(name);

    return value === void 0
      ? this.getVariable(this.variableNames[String(name).toUpperCase()])
      : value;
  }

  /**
   * Parse a formula into its (cached) AST without evaluating it.
   * Throws on syntax errors.
   *
   * @param {String} expression Formula without the leading "=".
   * @returns {Object}
   */
  getAst(expression) {
    return parseToAst(expression);
  }

  /**
   * List the cell/range references of a formula (without evaluating it).
   * LET/LAMBDA names that shadow cell-like names are excluded.
   * Indexes are 0-based; -1 marks a whole-row/column span.
   *
   * @param {String} expression Formula without the leading "=".
   * @returns {Array<{sheetName: string|null, startRow: number, startColumn: number, endRow: number, endColumn: number}>}
   */
  getReferences(expression) {
    return collectReferences(parseToAst(expression));
  }

  /**
   * Set custom function which can be visible while parsing formula expression.
   *
   * @param {String} name Custom function name.
   * @param {Function} fn Custom function.
   * @returns {Parser}
   */
  setFunction(name, fn) {
    this.functions[name] = fn;

    return this;
  }

  /**
   * Get custom function.
   *
   * @param {String} name Custom function name.
   * @returns {*}
   */
  getFunction(name) {
    const fn = this.functions[name];

    // Function names are case-insensitive: `=text(...)` finds `TEXT`.
    return fn === void 0 && typeof name === "string"
      ? this.functions[name.toUpperCase()]
      : fn;
  }

  /**
   * Call function with provided params.
   *
   * Custom functions and `callFunction` listeners receive, after the usual
   * arguments, `refs`: one entry per param, `null` or the reference the
   * argument was written as ({sheetName, startRow, startColumn, endRow,
   * endColumn}, 0-based, -1 = whole row/column).
   *
   * @param name Function name.
   * @param params Function params.
   * @param refs Reference descriptors of the params.
   * @returns {*}
   * @private
   */
  _callFunction(name, params = [], refs = []) {
    const fn = this.getFunction(name);
    let value;

    if (fn) {
      value = fn(params, refs);
    }

    this.emit(
      "callFunction",
      name,
      params,
      (newValue) => {
        if (newValue !== void 0) {
          value = newValue;
        }
      },
      refs
    );

    return value === void 0
      ? callShared(name, params, () => evaluateByOperator(name, params))
      : value;
  }

  /**
   * The aggregates of a range (`RangeFold`) through the `foldRange` event,
   * `(reference, options, done(fold))`, for a host that keeps them; null
   * when it does not.
   *
   * @param {Object} reference As in `getReferences`.
   * @returns {Object|null}
   * @private
   */
  _foldRange(reference) {
    let fold = null;

    this.emit("foldRange", reference, this.options, (value) => {
      fold = value ?? null;
    });

    return fold;
  }

  /**
   * Whether two sheet names of references are the same sheet: in any case,
   * and a reference without one is on the sheet of the formula
   * (`options.sheetName`).
   *
   * @param {String|null} a
   * @param {String|null} b
   * @returns {Boolean}
   * @private
   */
  _isSameSheet(a, b) {
    const own = this.options?.sheetName;
    const nameOf = (name) => String(name ?? own ?? "").toUpperCase();

    return nameOf(a) === nameOf(b);
  }

  /**
   * The sheets of a 3-D reference (`Jan:Mar!A1`), through the
   * `resolveSheetSpan` event: `(firstName, lastName, options, done(names))`.
   * The host answers with the names of every sheet from one to the other in
   * tab order, hidden ones included, whichever is written first; with null,
   * or not at all, when one of them does not exist (#REF!).
   *
   * @param {String} first Sheet name as written, without quotes.
   * @param {String} last
   * @returns {String[]|null}
   * @private
   */
  _resolveSheetSpan(first, last) {
    let sheets = null;

    this.emit("resolveSheetSpan", first, last, this.options, (names) => {
      if (Array.isArray(names)) {
        sheets = names;
      }
    });

    return sheets;
  }

  /**
   * The results of a formula in the criteria of a database function for every
   * record, through the `resolveCriterion` event: `(reference, count, options,
   * done(results))`. The host calculates the formula in the cell as if it were
   * filled down `count` rows; with null, or not at all, when the cell holds no
   * formula: its value then applies to every record.
   *
   * @param {Object} reference The cell, see `createReference`.
   * @param {Number} count
   * @returns {Array|null}
   * @private
   */
  _resolveCriterion(reference, count) {
    let results = null;

    this.emit("resolveCriterion", reference, count, this.options, (value) => {
      results = value ?? null;
    });

    return results;
  }

  /**
   * The size of the spill of the formula in a cell (`A1#`), through the
   * `resolveSpill` event: `(reference, options, done({rows, columns}))`. With
   * null, or not at all, when the cell holds no formula (#REF!); the host
   * throws an error the formula gives instead (#SPILL!).
   *
   * @param {Object} reference The cell, see `createReference`.
   * @returns {Object|null} {rows, columns}
   * @private
   */
  _resolveSpill(reference) {
    let size = null;

    this.emit("resolveSpill", reference, this.options, (value) => {
      size = value;
    });

    return size;
  }

  /**
   * Resolve a host value (e.g. a reference marker string returned by a
   * host function or variable) to a reference descriptor, through the
   * `resolveReference` event: `(value, options, done(descriptor))`.
   * Values made with `createReference` need no listener.
   *
   * @param {*} value
   * @returns {Object|null} {sheetName, startRow, startColumn, endRow,
   *   endColumn} or null when the value is not a reference.
   * @private
   */
  _resolveReference(value) {
    if (isReference(value)) {
      return value;
    }
    let info = null;

    this.emit("resolveReference", value, this.options, (descriptor) => {
      if (descriptor) {
        info = descriptor;
      }
    });

    return info;
  }

  /**
   * Retrieve value by its label (`B3`, `B$3`, `B$3`, `$B$3`).
   *
   * @param {String} label Coordinates.
   * @returns {*}
   * @private
   */
  _callCellValue(label) {
    const [row, column, sheetName] = extractLabel(label);
    if (column?.index === -1) {
      if (row.isAbsolute || column.isAbsolute) {
        throw Error(ERROR_NAME);
      }
      return row.index + 1;
    } else if (row?.index === -1) {
      throw Error(ERROR_NAME);
    }
    let value = void 0;
    const normalizedLabel = toLabel(row, column);

    this.emit(
      "callCellValue",
      { label: normalizedLabel, row, column, sheetName },
      this.options,
      (_value) => {
        value = _value;
      }
    );

    return value;
  }

  /**
   * Retrieve value by its label (`B3:A1`, `B$3:A1`, `B$3:$A1`, `$B$3:A$1`).
   *
   * @param {String} startLabel Coordinates of the first cell.
   * @param {String} endLabel Coordinates of the last cell.
   * @returns {Array} Returns an array of mixed values.
   * @private
   */
  _callRangeValue(startLabel, endLabel) {
    const [startRow, startColumn, startSheetName] = extractLabel(startLabel);
    const [endRow, endColumn, endSheetName] = extractLabel(endLabel);
    if (
      endSheetName !== null &&
      !this._isSameSheet(startSheetName, endSheetName)
    ) {
      throw Error(ERROR_VALUE);
    }
    const startCell = {};
    const endCell = {};
    startCell.sheetName = startSheetName;

    if (startRow.index <= endRow.index) {
      startCell.row = startRow;
      endCell.row = endRow;
    } else {
      startCell.row = endRow;
      endCell.row = startRow;
    }

    if (startColumn.index <= endColumn.index) {
      startCell.column = startColumn;
      endCell.column = endColumn;
    } else {
      startCell.column = endColumn;
      endCell.column = startColumn;
    }

    return this._emitRangeValue(startCell, endCell);
  }

  /**
   * Retrieve whole columns (`A:C`) or rows (`2:5`). Emitted through
   * `callRangeValue` with row (columns) or column (rows) indexes set to -1.
   *
   * @param {String} kind "columns" or "rows".
   * @param {String|null} sheetName Sheet name or null for the current sheet.
   * @param {Number} start First column/row index (0-based).
   * @param {Boolean} startAbsolute
   * @param {Number} end Last column/row index (0-based).
   * @param {Boolean} endAbsolute
   * @returns {Array}
   * @private
   */
  _callWholeRangeValue(
    kind,
    sheetName,
    start,
    startAbsolute,
    end,
    endAbsolute
  ) {
    const whole = (isAbsolute = false) => ({
      index: -1,
      label: "",
      isAbsolute,
    });
    const coord = (index, isAbsolute) => ({
      index,
      label:
        kind === "columns" ? columnIndexToLabel(index) : rowIndexToLabel(index),
      isAbsolute,
    });
    const startCell = { sheetName };
    const endCell = {};

    if (kind === "columns") {
      startCell.row = whole();
      endCell.row = whole();
      startCell.column = coord(start, startAbsolute);
      endCell.column = coord(end, endAbsolute);
    } else {
      startCell.row = coord(start, startAbsolute);
      endCell.row = coord(end, endAbsolute);
      startCell.column = whole();
      endCell.column = whole();
    }

    return this._emitRangeValue(startCell, endCell);
  }

  /**
   * @param {Object} startCell Top-left coordinates.
   * @param {Object} endCell Bottom-right coordinates.
   * @returns {Array}
   * @private
   */
  _emitRangeValue(startCell, endCell) {
    startCell.label = toLabel(startCell.row, startCell.column);
    endCell.label = toLabel(endCell.row, endCell.column);

    let value = [];

    this.emit(
      "callRangeValue",
      startCell,
      endCell,
      this.options,
      (_value = []) => {
        value = _value;
      }
    );

    return value;
  }

  /**
   * Try to throw error by its name.
   *
   * @param {String} errorName Error name.
   * @returns {String}
   * @private
   */
  _throwError(errorName) {
    if (isErrorValid(errorName)) {
      throw Error(errorName);
    }

    throw Error(ERROR);
  }
}

export default Parser;
