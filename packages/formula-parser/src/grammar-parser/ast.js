/**
 * AST node constructors used by the grammar. Nodes are plain immutable
 * objects (they are cached and shared between evaluations).
 *
 * Node types:
 *   number {value}            string {value}          error {image}
 *   array {rows}              legacyArray {items}     missing
 *   name {name, key}          cell {image, key, rect} range {start, end, rect}
 *   wholeRange {kind, sheetName, start, startAbsolute, end, endAbsolute, rect}
 *   refError                  negate {value}          plus {value}
 *   percent {value}           binary {op, left, right, [grouped]}
 *   call {name, key, args}    invoke {callee, args}
 *   intersect {left, right}   implicit {value}
 *   union {items}             rangeRef {left, right}
 *   spill {value}
 *   sheetSpan {sheetName, endSheetName, target}
 *
 * `key` is the upper-case name used for LET/LAMBDA scope lookups. A plain
 * relative cell token (`x1`) also carries a key, so a LET/LAMBDA name that
 * looks like a cell reference shadows the cell inside its scope.
 *
 * `rect` = {sheetName, r1, c1, r2, c2} (0-based, inclusive) describes the
 * referenced area; whole columns span every row and vice versa.
 *
 * `union` is the reference union operator `(A1:A2,C1:C2)` (a comma inside
 * parentheses); `rangeRef` is the range operator `:` between operands that
 * are not both plain cell references (`A1:INDEX(B:B,5)`, `IF(x,A1,B1):C5`),
 * resolved at evaluation time to the bounding box of both references.
 */
import { NAME, extractLabel, columnLabelToIndex } from "../helper/cell";
import { isValidStrict as isValidError } from "../error";
import { toErrorValue } from "../helper/value";

export const MAX_ROW_INDEX = 1048575;
export const MAX_COLUMN_INDEX = 16383;

export const MISSING = Object.freeze({ type: "missing" });
export const REF_ERROR = Object.freeze({ type: "refError" });

// Newer functions are stored as `_xlfn.LET`, some as `_xlfn._xlws.SORT`.
const FUNCTION_PREFIX = /^(?:_xl(?:fn|ws)\.)+/i;
// LAMBDA(a,[b],b) is stored as LAMBDA(_xlpm.a,_xlop.b,_xlpm.b), a function
// passed by name (BYROW(A1:B2,SUM)) as _xleta.SUM.
const NAME_PREFIX = /^_xl(?:pm|op|eta)\./i;

function syntaxError(message) {
  return new Error(`Parser error: ${message}`);
}

// The smallest number that can be typed: 2^-1022 in 15 digits.
const MIN_TYPED = 2.2250738585072e-308;

// Excel keeps 15 digits of a number written in a formula and cuts the rest.
const LONG_NUMBER = /^([0.]*)([1-9]\.?(?:\d\.?){14})([\d.]+)/;

function cutDigits(image) {
  return image.replace(
    LONG_NUMBER,
    (match, zeros, digits, rest) => zeros + digits + rest.replace(/\d/g, "0")
  );
}

function parseNumber(image) {
  const value = Number(image.length > 15 ? cutDigits(image) : image);

  return value < MIN_TYPED ? 0 : value;
}

export function number(image) {
  return { type: "number", value: parseNumber(image) };
}

export function stringValue(image) {
  const inner = image.slice(1, -1);

  return image[0] === '"'
    ? inner.replace(/""/g, '"')
    : inner.replace(/''/g, "'");
}

export function string(image) {
  return { type: "string", value: stringValue(image) };
}

export function error(image) {
  return { type: "error", image };
}

export function binary(op, left, right) {
  return { type: "binary", op, left, right };
}

/**
 * An expression in parentheses. Only a sum is marked: at the end of a formula
 * Excel computes `=(a-b)` differently from `=a-b` (see excel-operators.js).
 */
export function group(node) {
  return node.type === "binary" && (node.op === "+" || node.op === "-")
    ? { ...node, grouped: true }
    : node;
}

export function unary(op, value) {
  return { type: op === "-" ? "negate" : "plus", value };
}

export function percent(value) {
  return { type: "percent", value };
}

export function intersect(left, right) {
  return { type: "intersect", left, right };
}

export function union(items) {
  return { type: "union", items };
}

export function rangeRef(left, right) {
  return { type: "rangeRef", left, right };
}

/**
 * `A1#`. The operator binds tighter than the range operator, so `A1:B1#`
 * goes from A1 to the end of the spill of B1.
 */
export function spill(value) {
  return value.type === "range"
    ? rangeRef(cell(value.start), spill(cell(value.end)))
    : { type: "spill", value };
}

export function invoke(callee, args) {
  return { type: "invoke", callee, args };
}

export function implicitIntersection(value) {
  return { type: "implicit", value };
}

export function name(image) {
  const stripped = image.replace(NAME_PREFIX, "");

  return { type: "name", name: stripped, key: stripped.toUpperCase() };
}

/**
 * A name defined for one sheet (`Sheet1!Total`), passed to the host as
 * written. It has no key: LET and LAMBDA names carry no sheet.
 */
export function sheetName(image) {
  return { type: "name", name: image, key: null };
}

export function call(image, args) {
  const stripped = image.replace(FUNCTION_PREFIX, "");

  return { type: "call", name: stripped, key: stripped.toUpperCase(), args };
}

const NAME_RE = new RegExp(`^${NAME}$`);

/**
 * LET / LAMBDA parameter name of an argument node, or null. LAMBDA writes
 * an optional parameter in brackets: `LAMBDA(a,[b],...)`.
 */
export function bindingName(node, optional = false) {
  if (node.type === "name" || (node.type === "cell" && node.key)) {
    return node.key;
  }
  if (optional && node.type === "legacyArray" && node.items.length === 1) {
    const text = node.items[0].trim();

    return NAME_RE.test(text) ? name(text).key : null;
  }

  return null;
}

export function legacyArray(image) {
  return { type: "legacyArray", items: image.slice(1, -1).split(",") };
}

function unquoteSheetName(sheet) {
  if (sheet == null) {
    return null;
  }

  return sheet[0] === "'" ? sheet.slice(1, -1).replace(/''/g, "'") : sheet;
}

function splitSheet(image) {
  const bang = image.lastIndexOf("!");

  if (bang === -1) {
    return [null, image];
  }

  return [unquoteSheetName(image.slice(0, bang)), image.slice(bang + 1)];
}

function cellCoordinates(image) {
  const [row, column, sheetName] = extractLabel(image);

  if (!row || !column) {
    return null;
  }

  return { sheetName, row: row.index, column: column.index };
}

function isValidCoordinate(coords) {
  return (
    coords &&
    coords.row >= 0 &&
    coords.row <= MAX_ROW_INDEX &&
    coords.column >= 0 &&
    coords.column <= MAX_COLUMN_INDEX
  );
}

export function cell(image) {
  const coords = cellCoordinates(image);
  const plain = image.indexOf("$") === -1 && image.indexOf("!") === -1;

  if (!isValidCoordinate(coords)) {
    // Beyond the grid (XFE1, A0, A2000000) it is a name, not a reference.
    return plain ? name(image) : REF_ERROR;
  }

  return {
    type: "cell",
    image,
    key: plain ? image.toUpperCase() : null,
    rect: {
      sheetName: coords.sheetName,
      r1: coords.row,
      c1: coords.column,
      r2: coords.row,
      c2: coords.column,
    },
  };
}

/**
 * Whether the end of a range lies on the sheet of its start for certain. A
 * sheet written at the end only, or another one, is for the evaluator, which
 * knows the sheet of the formula.
 */
function sharesSheet(sheetName, endSheetName) {
  return (
    endSheetName == null ||
    (sheetName != null &&
      sheetName.toUpperCase() === endSheetName.toUpperCase())
  );
}

export function range(start, end) {
  const a = cellCoordinates(start);
  const b = cellCoordinates(end);

  if (!isValidCoordinate(a) || !isValidCoordinate(b)) {
    return REF_ERROR;
  }
  if (!sharesSheet(a.sheetName, b.sheetName)) {
    return rangeRef(cell(start), cell(end));
  }

  return {
    type: "range",
    start,
    end,
    rect: {
      sheetName: a.sheetName,
      r1: Math.min(a.row, b.row),
      c1: Math.min(a.column, b.column),
      r2: Math.max(a.row, b.row),
      c2: Math.max(a.column, b.column),
    },
  };
}

/**
 * Whole columns (`A:C`, `$A:$A`, `Sheet2!B:D`) or rows (`1:3`,
 * `'My Sheet'!2:'My Sheet'!3`).
 */
export function wholeRange(kind, image) {
  const colon = image.lastIndexOf(":");
  const [sheetName, first] = splitSheet(image.slice(0, colon));
  const [endSheetName, second] = splitSheet(image.slice(colon + 1));
  const startAbsolute = first[0] === "$";
  const endAbsolute = second[0] === "$";
  const toIndex =
    kind === "columns"
      ? (label) => columnLabelToIndex(label.replace("$", ""))
      : (label) => parseInt(label.replace("$", ""), 10) - 1;
  const max = kind === "columns" ? MAX_COLUMN_INDEX : MAX_ROW_INDEX;
  let start = toIndex(first);
  let end = toIndex(second);

  if (start < 0 || end < 0 || start > max || end > max) {
    return REF_ERROR;
  }
  if (!sharesSheet(sheetName, endSheetName)) {
    return rangeRef(
      wholeRange(kind, `${image.slice(0, colon)}:${first}`),
      wholeRange(kind, `${image.slice(colon + 1)}:${second}`)
    );
  }
  let absStart = startAbsolute;
  let absEnd = endAbsolute;

  if (start > end) {
    [start, end] = [end, start];
    [absStart, absEnd] = [absEnd, absStart];
  }
  const rect =
    kind === "columns"
      ? { sheetName, r1: 0, c1: start, r2: MAX_ROW_INDEX, c2: end }
      : { sheetName, r1: start, c1: 0, r2: end, c2: MAX_COLUMN_INDEX };

  return {
    type: "wholeRange",
    kind,
    sheetName,
    start,
    end,
    startAbsolute: absStart,
    endAbsolute: absEnd,
    rect,
  };
}

/**
 * 3-D reference (`Jan:Mar!A1`, `'Jan 2026:Dec 2026'!B2:B5`): `target` on
 * every sheet from `sheetName` to `endSheetName`, as written. A span from a
 * sheet to itself is an ordinary reference.
 */
export function sheetSpan(image) {
  if (image.endsWith("!#REF!")) {
    return REF_ERROR;
  }
  const bang = image.lastIndexOf("!");
  const sheets = image.slice(0, bang);
  const body = image.slice(bang + 1);
  const [sheetName, endSheetName] = unquoteSheetName(sheets).split(":");
  const single = sheetName.toUpperCase() === endSheetName.toUpperCase();
  const prefix = single ? `'${sheetName.replace(/'/g, "''")}'!` : "";
  const target = areaNode(prefix, body);

  if (single || !isReferenceNode(target)) {
    return single ? target : REF_ERROR;
  }

  return { type: "sheetSpan", sheetName, endSheetName, target };
}

function areaNode(prefix, body) {
  const [start, end] = body.split(":");

  if (/^\$?\d/.test(body)) {
    return wholeRange("rows", prefix + body);
  }
  if (!/\d/.test(body)) {
    return wholeRange("columns", prefix + body);
  }

  return end ? range(prefix + start, end) : cell(prefix + start);
}

// Array constant elements are plain values.
export function arrayNumber(sign, image, isPercent) {
  let value = parseNumber(image);

  if (isPercent) {
    value /= 100;
  }

  return sign === "-" ? -value : value;
}

export function arrayError(image) {
  if (!isValidError(image)) {
    throw syntaxError(`unknown error literal ${image}`);
  }

  return toErrorValue(image);
}

export function arrayLogical(image) {
  const upper = image.toUpperCase();

  if (upper === "TRUE") {
    return true;
  }
  if (upper === "FALSE") {
    return false;
  }
  throw syntaxError(`invalid array constant element ${image}`);
}

export function arrayConstant(rows) {
  const width = rows[0].length;

  for (let i = 1; i < rows.length; i++) {
    if (rows[i].length !== width) {
      throw syntaxError("array constant rows must have the same length");
    }
  }

  return { type: "array", rows };
}

const REFERENCE_TYPES = new Set(["cell", "range", "wholeRange"]);

/**
 * @param {Object} node
 * @returns {Boolean} Whether the node is a static reference.
 */
export function isReferenceNode(node) {
  return REFERENCE_TYPES.has(node.type);
}
