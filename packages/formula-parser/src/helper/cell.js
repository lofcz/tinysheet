/**
 * Convert row label to index.
 *
 * @param {String} label Row label (eq. '1', '5')
 * @returns {Number} Returns -1 if label is not recognized otherwise proper row index.
 */
export function rowLabelToIndex(label) {
  let result = parseInt(label, 10);

  if (isNaN(result)) {
    result = -1;
  } else {
    result = Math.max(result - 1, -1);
  }

  return result;
}

/**
 * Convert row index to label.
 *
 * @param {Number} row Row index.
 * @returns {String} Returns row label (eq. '1', '7').
 */
export function rowIndexToLabel(row) {
  let result = "";

  if (row >= 0) {
    result = `${row + 1}`;
  }

  return result;
}

const COLUMN_LABEL_BASE = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
const COLUMN_LABEL_BASE_LENGTH = COLUMN_LABEL_BASE.length;

/**
 * Convert column label to index.
 *
 * @param {String} label Column label (eq. 'ABB', 'CNQ')
 * @returns {Number} Returns -1 if label is not recognized otherwise proper column index.
 */
export function columnLabelToIndex(label) {
  let result = 0;

  if (typeof label === "string") {
    label = label.toUpperCase();

    for (let i = 0, j = label.length - 1; i < label.length; i += 1, j -= 1) {
      result +=
        Math.pow(COLUMN_LABEL_BASE_LENGTH, j) *
        (COLUMN_LABEL_BASE.indexOf(label[i]) + 1);
    }
  }
  --result;

  return result;
}

/**
 * Convert column index to label.
 *
 * @param {Number} column Column index.
 * @returns {String} Returns column label (eq. 'ABB', 'CNQ').
 */
export function columnIndexToLabel(column) {
  let result = "";

  while (column >= 0) {
    result =
      String.fromCharCode((column % COLUMN_LABEL_BASE_LENGTH) + 97) + result;
    column = Math.floor(column / COLUMN_LABEL_BASE_LENGTH) - 1;
  }

  return result.toUpperCase();
}

// Characters beyond ASCII that names and unquoted sheet names may contain:
// everything except Unicode white space ([MS-XLSX] 2.2.2, name-base-character
// and sheet-name-character).
export const NON_ASCII_NAME_CHAR =
  "\\u0080-\\u009F\\u00A1-\\u167F\\u1681-\\u1FFF\\u200B-\\u2027\\u202A-\\u202E" +
  "\\u2030-\\u205E\\u2060-\\u2FFF\\u3001-\\uFEFE\\uFF00-\\uFFFF";
const nameStart = `A-Za-z_\\\\${NON_ASCII_NAME_CHAR}`;
export const NAME_CHAR = `${nameStart}0-9.?`;
export const NAME = `[${nameStart}][${NAME_CHAR}]*`;
export const SIMPLE_SHEET_NAME = `(?:\\[[^\\[\\]]*\\])?[A-Za-z0-9_${NON_ASCII_NAME_CHAR}]+`;
const quotedSheetName = "'(?:[^']|'')*'";
export const SHEET_NAME = `(?:${SIMPLE_SHEET_NAME}|${quotedSheetName})`;
const LABEL_EXTRACT_REGEXP = new RegExp(
  `^(?:(${SHEET_NAME})!)?([$])?([A-Za-z]*)([$])?([0-9]*)$`
);

/**
 * Extract cell coordinates.
 *
 * @param {String} label Cell coordinates (eq. 'A1', '$B6', '$N$98').
 * @returns {Array} Returns an array of objects.
 */
export function extractLabel(label) {
  const match =
    typeof label === "string" ? LABEL_EXTRACT_REGEXP.exec(label) : null;

  if (!match) {
    return [];
  }
  const [, sheet, columnAbs, columnLabel, rowAbs, row] = match;
  const column = columnLabel.toUpperCase();
  const sheetName =
    sheet === void 0 ? null : sheet.replace(/^'|'$/g, "").replace(/''/g, "'");

  return [
    {
      index: rowLabelToIndex(row),
      label: row,
      isAbsolute: rowAbs === "$",
    },
    {
      index: columnLabelToIndex(column),
      label: column,
      isAbsolute: columnAbs === "$",
    },
    sheetName,
  ];
}

/**
 * Convert row and column indexes into cell label.
 *
 * @param {Object} row Object with `index` and `isAbsolute` properties.
 * @param {Object} column Object with `index` and `isAbsolute` properties.
 * @returns {String} Returns cell label.
 */
export function toLabel(row, column) {
  const rowLabel = (row.isAbsolute ? "$" : "") + rowIndexToLabel(row.index);
  const columnLabel =
    (column.isAbsolute ? "$" : "") + columnIndexToLabel(column.index);

  return columnLabel + rowLabel;
}
