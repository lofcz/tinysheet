/**
 * Host-created references.
 *
 * A host function (`callFunction` listener, `setFunction`) or variable can
 * return `createReference({...})` instead of values: the evaluator then
 * treats the result as a reference, so it can be a range operand
 * (`MYREF():C5`), an INDEX/ROWS/CELL argument or a reference argument of
 * another function, and it is read through `callCellValue` /
 * `callRangeValue` where a value is needed.
 *
 * Descriptor indexes are 0-based and inclusive; -1 marks a whole row
 * (`startColumn`/`endColumn`) or whole column (`startRow`/`endRow`) span,
 * as in the `refs` passed to functions.
 */
const REFERENCE_BRAND = Symbol.for("tinysheet.formula-parser.reference");

/**
 * @param {{sheetName?: string|null, endSheetName?: string, startRow: number,
 *   startColumn: number, endRow?: number, endColumn?: number,
 *   areas?: Object[]}} info With
 *   `endSheetName` a 3-D reference, over the sheets between the two; with
 *   `areas` a union, described by its first area.
 * @returns {Object} A frozen, branded reference descriptor.
 */
export function createReference(info) {
  const startRow = Math.trunc(info.startRow);
  const startColumn = Math.trunc(info.startColumn);

  return Object.freeze({
    [REFERENCE_BRAND]: true,
    sheetName: info.sheetName == null ? null : info.sheetName,
    ...(info.endSheetName == null ? null : { endSheetName: info.endSheetName }),
    startRow,
    startColumn,
    endRow: info.endRow == null ? startRow : Math.trunc(info.endRow),
    endColumn:
      info.endColumn == null ? startColumn : Math.trunc(info.endColumn),
    ...(info.areas ? { areas: info.areas } : null),
  });
}

const cellsByArray = new WeakMap();

/**
 * Remember which cells the values of a range came from, for the functions
 * that hand the cells on to a LAMBDA (MAP, BYROW, ...).
 *
 * @param {Array<Array>} array
 * @param {{element: Function, row: Function, column: Function}} cells What a
 *   LAMBDA receives for one cell, row or column of the array.
 * @returns {Array<Array>} The same array.
 */
export function rememberCells(array, cells) {
  cellsByArray.set(array, cells);

  return array;
}

/** The cells of an array (see `rememberCells`), or its values. */
export function cellsOf(array) {
  return (
    cellsByArray.get(array) ?? {
      element: (i, j) => array[i][j],
      row: (i) => [array[i].slice()],
      column: (j) => array.map((row) => [row[j]]),
    }
  );
}

/**
 * @param {*} value
 * @returns {Boolean} Whether the value was made by `createReference`.
 */
export function isReference(value) {
  return !!(value && typeof value === "object" && value[REFERENCE_BRAND]);
}
