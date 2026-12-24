/**
 * Formula reference rewriting (Excel semantics).
 *
 * One tokenizer-based rewriter is used for every operation that changes where
 * cells live or what sheets are called:
 *
 * - copy/paste and fill: relative references shift by the paste offset,
 *   absolute parts (`$`) are kept ({@link offsetFormula});
 * - inserting/deleting rows, columns or cells: references follow the cells,
 *   ranges grow when cells are inserted inside them and shrink when part of
 *   them is deleted, and references to deleted cells become `#REF!`;
 * - cut/paste and drag-moving: every reference that points entirely inside
 *   the moved block follows it (also from other sheets), references to the
 *   overwritten destination become `#REF!`, and the moved formulas keep their
 *   text (qualified with their old sheet when moved to another sheet);
 * - renaming or deleting a sheet: sheet-qualified references are renamed, or
 *   become `#REF!`.
 *
 * Strings, structured references (`Table1[Col]`, `[@Col]`), external
 * workbook references and unknown sheets are never touched. Whole-column
 * references (`A:C`) are unaffected by row operations and whole-row
 * references (`1:3`) by column operations.
 *
 * {@link adjustReferences} applies a change to the whole workbook: cell
 * formulas, data-validation ranges, internal hyperlinks, conditional-format
 * formulas, and everything registered through
 * {@link registerReferenceAdjuster} (defined names, charts, ...).
 */
import _ from "lodash";
import type { Context } from "../context";
import type { Cell, Sheet } from "../types";
import { peek } from "./dependencyGraph";
import { tokenizeFormula } from "./formulaEditor";
import { execFunctionGroup } from "./formula";

/** Excel's grid size: references beyond it become `#REF!`. */
export const MAX_ROWS = 1048576;
export const MAX_COLUMNS = 16384;

export type RangeRect = { row: [number, number]; column: [number, number] };

export type ReferenceChange =
  /** `count` rows/columns inserted so that the first new one is `index`. */
  | {
      type: "insert";
      sheetId: string;
      axis: "row" | "column";
      index: number;
      count: number;
    }
  /** rows/columns `start..end` (inclusive) deleted */
  | {
      type: "delete";
      sheetId: string;
      axis: "row" | "column";
      start: number;
      end: number;
    }
  /** Insert cells in `range`, shifting existing cells down or right. */
  | {
      type: "insertCells";
      sheetId: string;
      range: RangeRect;
      shift: "down" | "right";
    }
  /** Delete the cells in `range`, shifting the cells below/right up/left. */
  | {
      type: "deleteCells";
      sheetId: string;
      range: RangeRect;
      shift: "up" | "left";
    }
  /** Move `range` (cut/paste or drag) so its top-left lands on (toRow, toColumn). */
  | {
      type: "move";
      sheetId: string;
      range: RangeRect;
      toSheetId: string;
      toRow: number;
      toColumn: number;
      /** `range` is whole columns / rows: references like A:A go with it */
      wholeColumns?: boolean;
      wholeRows?: boolean;
    }
  | {
      type: "renameSheet";
      sheetId: string;
      oldName: string;
      newName: string;
      /** leave the ends of 3-D references alone (formulas of a copied sheet) */
      keepSpans?: boolean;
    }
  | { type: "deleteSheet"; sheetId: string; name: string };

/* -------------------------------------------------------------------------- */
/*                              Reference parsing                             */
/* -------------------------------------------------------------------------- */

export type RefKind = "cell" | "range" | "cols" | "rows";

/** A parsed A1 reference; rows/columns are 0-based, -1 when absent. */
export type ParsedRef = {
  /** sheet prefix exactly as written, including the `!` ("" if none) */
  prefix: string;
  /** unquoted sheet name, null when unqualified */
  sheet: string | null;
  kind: RefKind;
  r1: number;
  c1: number;
  r2: number;
  c2: number;
  /** absolute ($) flags */
  ar1: boolean;
  ac1: boolean;
  ar2: boolean;
  ac2: boolean;
};

const CELL_RE = /^(\$?)([A-Za-z]{1,3})(\$?)([0-9]+)$/;
const COL_RE = /^(\$?)([A-Za-z]{1,3})$/;
const ROW_RE = /^(\$?)([0-9]+)$/;

export function columnToIndex(letters: string) {
  let n = 0;
  const s = letters.toUpperCase();
  for (let i = 0; i < s.length; i += 1) n = n * 26 + (s.charCodeAt(i) - 64);
  return n - 1;
}

export function indexToColumn(index: number) {
  let n = index + 1;
  let s = "";
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function splitPrefix(text: string): [string, string] {
  // the sheet prefix ends at the last "!" (quoted names cannot contain one
  // unescaped, and the body never contains one)
  const bang = text.lastIndexOf("!");
  if (bang < 0) return ["", text];
  return [text.slice(0, bang + 1), text.slice(bang + 1)];
}

function unquoteSheet(prefix: string): string | null {
  if (!prefix) return null;
  let name = prefix.slice(0, -1);
  if (name.startsWith("'") && name.endsWith("'") && name.length >= 2) {
    name = name.slice(1, -1).replace(/''/g, "'");
  }
  return name;
}

/**
 * Order the ends of a range top-left to bottom-right, like Excel does when a
 * range is entered as `B2:A1`. Each coordinate keeps its `$` flag; when one
 * dimension is tied the corners are kept together.
 */
function normalizeRef(ref: ParsedRef): ParsedRef {
  const next = { ...ref };
  const hasRows = ref.kind !== "cols";
  const hasCols = ref.kind !== "rows";
  const swapRows =
    hasRows &&
    (ref.r1 > ref.r2 || (ref.r1 === ref.r2 && hasCols && ref.c1 > ref.c2));
  const swapCols =
    hasCols &&
    (ref.c1 > ref.c2 || (ref.c1 === ref.c2 && hasRows && ref.r1 > ref.r2));
  if (swapRows) {
    [next.r1, next.r2, next.ar1, next.ar2] = [ref.r2, ref.r1, ref.ar2, ref.ar1];
  }
  if (swapCols) {
    [next.c1, next.c2, next.ac1, next.ac2] = [ref.c2, ref.c1, ref.ac2, ref.ac1];
  }
  return next;
}

/** Parses `A1`, `$A$1:B2`, `A:C`, `$1:3`, `Sheet2!A1`, `'My sheet'!A:A`. */
export function parseRef(text: string): ParsedRef | null {
  const [prefix, body] = splitPrefix(text.trim());
  const parts = body.split(":");
  if (parts.length > 2 || parts.some((p) => p.length === 0)) return null;
  const sheet = unquoteSheet(prefix);
  const base = { prefix, sheet };

  const cells = parts.map((p) => p.match(CELL_RE));
  if (cells.every((m) => m)) {
    const pts = cells.map((m) => ({
      c: columnToIndex(m![2]),
      r: parseInt(m![4], 10) - 1,
      ac: m![1] === "$",
      ar: m![3] === "$",
    }));
    if (pts.some((p) => p.r < 0 || p.r >= MAX_ROWS || p.c >= MAX_COLUMNS)) {
      return null;
    }
    const a = pts[0];
    const b = pts[pts.length - 1];
    // normalise B2:A1 to A1:B2, keeping each coordinate's $ flag
    return normalizeRef({
      ...base,
      kind: parts.length === 1 ? "cell" : "range",
      r1: a.r,
      c1: a.c,
      r2: b.r,
      c2: b.c,
      ar1: a.ar,
      ac1: a.ac,
      ar2: b.ar,
      ac2: b.ac,
    });
  }
  if (parts.length !== 2) return null;

  const cols = parts.map((p) => p.match(COL_RE));
  if (cols.every((m) => m)) {
    const x = cols.map((m) => ({ c: columnToIndex(m![2]), a: m![1] === "$" }));
    if (x.some((p) => p.c >= MAX_COLUMNS)) return null;
    return normalizeRef({
      ...base,
      kind: "cols",
      r1: -1,
      r2: -1,
      c1: x[0].c,
      c2: x[1].c,
      ar1: false,
      ar2: false,
      ac1: x[0].a,
      ac2: x[1].a,
    });
  }

  const rows = parts.map((p) => p.match(ROW_RE));
  if (rows.every((m) => m)) {
    const x = rows.map((m) => ({
      r: parseInt(m![2], 10) - 1,
      a: m![1] === "$",
    }));
    if (x.some((p) => p.r < 0 || p.r >= MAX_ROWS)) return null;
    return normalizeRef({
      ...base,
      kind: "rows",
      r1: x[0].r,
      r2: x[1].r,
      c1: -1,
      c2: -1,
      ar1: x[0].a,
      ar2: x[1].a,
      ac1: false,
      ac2: false,
    });
  }
  return null;
}

/** Whether a sheet name must be quoted in a reference (`'My sheet'!A1`). */
export function sheetNameNeedsQuotes(name: string) {
  // letters outside Latin and dots need none in Excel, but the formula
  // grammar reads them only between quotes (× and ÷ are operators)
  if (!/^[A-Za-z_À-ÖØ-öø-ʯ][A-Za-z0-9_À-ÖØ-öø-ʯ]*$/.test(name)) return true;
  // names that read as a cell (A1, XFD12), an R1C1 reference or a boolean
  return /^(?:[A-Z]{1,3}[0-9]+|R[0-9]*|R?[0-9]*C[0-9]*|R[0-9]*C[0-9]*|TRUE|FALSE)$/i.test(
    name
  );
}

/** `Sheet1!` or `'My sheet'!` */
export function sheetPrefix(name: string) {
  return sheetNameNeedsQuotes(name)
    ? `'${name.replace(/'/g, "''")}'!`
    : `${name}!`;
}

/** `Sheet1:Sheet3!` or `'Jan 2026:Dec 2026'!`; one sheet's own prefix. */
export function sheetSpanPrefix(first: string, last: string) {
  if (first.toLowerCase() === last.toLowerCase()) return sheetPrefix(first);
  const names = `${first}:${last}`;
  return sheetNameNeedsQuotes(first) || sheetNameNeedsQuotes(last)
    ? `'${names.replace(/'/g, "''")}'!`
    : `${names}!`;
}

/**
 * The ends of a 3-D reference without the sheets `gone`: an end that is gone
 * gives way to the next sheet inside the span. Null when no sheet is left.
 * `order` is the tab order in which the span was whole.
 */
function shrinkSpan(
  order: string[],
  first: string,
  last: string,
  gone: Set<string>
): [string, string] | null {
  let a = order.indexOf(first);
  let b = order.indexOf(last);
  if (a < 0 || b < 0) return [first, last];
  const step = a <= b ? 1 : -1;
  while (gone.has(order[a]) && a !== b) a += step;
  while (gone.has(order[b]) && b !== a) b -= step;
  return gone.has(order[a]) ? null : [order[a], order[b]];
}

/** Serialises the body (without sheet prefix) of a parsed reference. */
export function formatRefBody(ref: ParsedRef) {
  const cell = (r: number, c: number, ar: boolean, ac: boolean) =>
    `${ac ? "$" : ""}${indexToColumn(c)}${ar ? "$" : ""}${r + 1}`;
  if (ref.kind === "cell") return cell(ref.r1, ref.c1, ref.ar1, ref.ac1);
  if (ref.kind === "range") {
    return `${cell(ref.r1, ref.c1, ref.ar1, ref.ac1)}:${cell(
      ref.r2,
      ref.c2,
      ref.ar2,
      ref.ac2
    )}`;
  }
  if (ref.kind === "cols") {
    return `${ref.ac1 ? "$" : ""}${indexToColumn(ref.c1)}:${
      ref.ac2 ? "$" : ""
    }${indexToColumn(ref.c2)}`;
  }
  return `${ref.ar1 ? "$" : ""}${ref.r1 + 1}:${ref.ar2 ? "$" : ""}${
    ref.r2 + 1
  }`;
}

export function formatRef(ref: ParsedRef) {
  return ref.prefix + formatRefBody(ref);
}

/* -------------------------------------------------------------------------- */
/*                                  Scanning                                  */
/* -------------------------------------------------------------------------- */

/** A reference into another workbook, by its number: `[1]Sheet1!A1`. */
const EXTERNAL_REF = /^\[[^[\]]*\][^[\]!']*![^[\]]*$/;

export type FormulaSegment = {
  text: string;
  start: number;
  end: number;
  /** set for reference tokens that parse as A1 references */
  ref?: ParsedRef;
};

/**
 * Blank out bracketed spans (structured references such as `Table1[Col]`,
 * `[@Col]`, `Table1[[#This Row],[A1]]` and external workbook prefixes like
 * `[1]Sheet1!A1`) outside string literals, so nothing inside them is read as
 * a cell reference. Lengths are preserved so token offsets stay valid.
 */
function maskBrackets(text: string) {
  if (text.indexOf("[") < 0) return text;
  let out = "";
  let depth = 0;
  let inStr = false;
  let inSheet = false;
  for (let i = 0; i < text.length; i += 1) {
    const ch = text[i];
    if (depth > 0 && ch === "'" && i + 1 < text.length) {
      // an escaped character of a column name (Table1[a'[b])
      out += "__";
      i += 1;
      continue;
    }
    if (depth === 0 && !inSheet && ch === '"') inStr = !inStr;
    else if (depth === 0 && !inStr && ch === "'") inSheet = !inSheet;
    if (!inStr && !inSheet && ch === "[") depth += 1;
    if (depth > 0) {
      out += "_";
      if (!inStr && ch === "]") depth -= 1;
    } else {
      out += ch;
    }
  }
  return out;
}

/**
 * Splits a formula into segments; reference segments carry the parsed
 * reference. Concatenating every `text` gives back the input.
 *
 * A 3-D reference (`Sheet1:Sheet3!A1`) has the `sheet` `Sheet1:Sheet3`,
 * quoted or not. So has a range starting with a defined name
 * (`name:Sheet1!A1`): only the names of the sheets tell them apart.
 */
export function scanFormula(formula: string): FormulaSegment[] {
  const masked = maskBrackets(formula);
  const tokens = tokenizeFormula(masked);
  const segs: FormulaSegment[] = [];
  for (let i = 0; i < tokens.length; i += 1) {
    const t = tokens[i];
    const text = formula.slice(t.start, t.end);
    const seg: FormulaSegment = { text, start: t.start, end: t.end };
    if (
      t.type === "reference" &&
      (masked.slice(t.start, t.end) === text || EXTERNAL_REF.test(text))
    ) {
      const ref = parseRef(text);
      if (ref) seg.ref = ref;
    }
    segs.push(seg);
  }
  return segs;
}

/**
 * Low-level rewriter: calls `fn` for every A1 reference in `formula` and
 * splices in its result (a replacement reference, the string "#REF!", or
 * null/undefined to keep the original text).
 */
export function transformReferences(
  formula: string,
  fn: (ref: ParsedRef) => ParsedRef | "#REF!" | null | undefined
): string {
  if (!formula) return formula;
  const segs = scanFormula(formula);
  let changed = false;
  let out = "";
  for (let i = 0; i < segs.length; i += 1) {
    const seg = segs[i];
    if (seg.ref) {
      const res = fn(seg.ref);
      if (res === "#REF!") {
        out += "#REF!";
        changed = true;
        // a deleted spill reference (A1#) is plain #REF!, not #REF!#
        const next = segs[i + 1];
        if (next && !next.ref && /^#(?![A-Za-z/])/.test(next.text)) {
          segs[i + 1] = { ...next, text: next.text.slice(1) };
        }
        continue;
      }
      if (res) {
        const text = formatRef(res);
        if (text !== seg.text) changed = true;
        out += text;
        continue;
      }
    }
    out += seg.text;
  }
  return changed ? out : formula;
}

/** All references of a formula, parsed (strings/structured refs skipped). */
export function getFormulaReferences(formula: string): ParsedRef[] {
  return scanFormula(formula)
    .filter((s) => s.ref)
    .map((s) => s.ref!);
}

/* -------------------------------------------------------------------------- */
/*                             Copy / fill offsets                            */
/* -------------------------------------------------------------------------- */

/**
 * Shift the relative parts of every reference by (rowOffset, colOffset), as
 * when a formula is copied `rowOffset` rows down and `colOffset` columns
 * right. Absolute parts are kept; references pushed off the grid become
 * `#REF!` (Excel). Sheet prefixes are kept as written.
 */
export function offsetFormula(
  formula: string,
  rowOffset: number,
  colOffset: number
): string {
  if (!rowOffset && !colOffset) return formula;
  return transformReferences(formula, (ref) => {
    const next = { ...ref };
    if (ref.kind !== "cols") {
      if (!ref.ar1) next.r1 += rowOffset;
      if (!ref.ar2) next.r2 += rowOffset;
    }
    if (ref.kind !== "rows") {
      if (!ref.ac1) next.c1 += colOffset;
      if (!ref.ac2) next.c2 += colOffset;
    }
    if (ref.kind === "cell") {
      next.r2 = next.r1;
      next.c2 = next.c1;
    }
    const rowsOk =
      ref.kind === "cols" ||
      (next.r1 >= 0 &&
        next.r2 >= 0 &&
        next.r1 < MAX_ROWS &&
        next.r2 < MAX_ROWS);
    const colsOk =
      ref.kind === "rows" ||
      (next.c1 >= 0 &&
        next.c2 >= 0 &&
        next.c1 < MAX_COLUMNS &&
        next.c2 < MAX_COLUMNS);
    if (!rowsOk || !colsOk) return "#REF!";
    // a range whose ends crossed (one end absolute) is re-normalised
    return normalizeRef(next);
  });
}

/**
 * Adjust a formula copied from (fromRow, fromCol) and pasted transposed at
 * (toRow, toCol): fully relative references are transposed around the
 * formula cell (a reference one column to the right now points one row
 * down), like Excel's Paste Special > Transpose. References with an
 * absolute part are shifted like a plain paste; whole rows/columns too.
 */
export function transposeFormula(
  formula: string,
  fromRow: number,
  fromCol: number,
  toRow: number,
  toCol: number
): string {
  const shifted = (ref: ParsedRef) =>
    offsetFormula(`=${formatRefBody(ref)}`, toRow - fromRow, toCol - fromCol);
  return transformReferences(formula, (ref) => {
    const relative =
      (ref.kind === "cell" || ref.kind === "range") &&
      !ref.ar1 &&
      !ref.ac1 &&
      !ref.ar2 &&
      !ref.ac2;
    if (!relative) {
      const out = shifted(ref);
      if (out === "=#REF!") return "#REF!";
      const moved = parseRef(out.slice(1));
      return moved ? { ...moved, prefix: ref.prefix, sheet: ref.sheet } : null;
    }
    const next = {
      ...ref,
      r1: toRow + (ref.c1 - fromCol),
      c1: toCol + (ref.r1 - fromRow),
      r2: toRow + (ref.c2 - fromCol),
      c2: toCol + (ref.r2 - fromRow),
    };
    if (
      [next.r1, next.r2].some((r) => r < 0 || r >= MAX_ROWS) ||
      [next.c1, next.c2].some((c) => c < 0 || c >= MAX_COLUMNS)
    ) {
      return "#REF!";
    }
    return normalizeRef(next);
  });
}

/* -------------------------------------------------------------------------- */
/*                         Structural change semantics                        */
/* -------------------------------------------------------------------------- */

/** Inclusive interval [a, b] of rows or columns. */
type Span = [number, number];

/**
 * Interval after inserting `n` at `p` (every index >= p shifts) on an axis of
 * `size`; null when it is pushed off the grid. A range reaching the end of
 * the grid still does.
 */
function insertSpan(
  [a, b]: Span,
  p: number,
  n: number,
  size: number
): Span | null {
  const start = a >= p ? a + n : a;
  if (start >= size) return null;
  return [start, Math.min(b >= p ? b + n : b, size - 1)];
}

/** Interval after deleting [s, e]; null when it is entirely deleted. */
function deleteSpan([a, b]: Span, s: number, e: number): Span | null {
  const n = e - s + 1;
  if (a >= s && b <= e) return null;
  let na = s;
  if (a < s) na = a;
  else if (a > e) na = a - n;
  let nb = s - 1;
  if (b < s) nb = b;
  else if (b > e) nb = b - n;
  return [na, nb];
}

/**
 * A rectangle on one sheet; `row`/`column` null means "every row/column"
 * (whole-column / whole-row references).
 */
export type Area = { row: Span | null; column: Span | null };

function within(span: Span | null, band: Span) {
  return span != null && span[0] >= band[0] && span[1] <= band[1];
}

function areaInside(area: Area, range: RangeRect) {
  return within(area.row, range.row) && within(area.column, range.column);
}

/**
 * Where an area on the changed sheet ends up after `change`: the new area,
 * null when it was deleted/overwritten (`#REF!`), or the same object when
 * unaffected. For moves, `sheetMoved` tells whether it now lives on the
 * destination sheet.
 */
export function adjustArea(
  area: Area,
  change: ReferenceChange,
  onSheetId: string
): { area: Area; sheetId: string } | null {
  const same = { area, sheetId: onSheetId };
  switch (change.type) {
    case "insert": {
      if (onSheetId !== change.sheetId) return same;
      const key = change.axis === "row" ? "row" : "column";
      const span = area[key];
      if (!span) return same;
      const size = key === "row" ? MAX_ROWS : MAX_COLUMNS;
      const next = insertSpan(span, change.index, change.count, size);
      if (!next) return null;
      return { area: { ...area, [key]: next }, sheetId: onSheetId };
    }
    case "delete": {
      if (onSheetId !== change.sheetId) return same;
      const key = change.axis === "row" ? "row" : "column";
      const span = area[key];
      if (!span) return same;
      const next = deleteSpan(span, change.start, change.end);
      if (!next) return null;
      return { area: { ...area, [key]: next }, sheetId: onSheetId };
    }
    case "insertCells": {
      if (onSheetId !== change.sheetId) return same;
      const { range } = change;
      if (change.shift === "down") {
        // only areas lying in the shifted column band move
        if (!area.row || !within(area.column, range.column)) return same;
        const n = range.row[1] - range.row[0] + 1;
        const next = insertSpan(area.row, range.row[0], n, MAX_ROWS);
        if (!next) return null;
        return { area: { ...area, row: next }, sheetId: onSheetId };
      }
      if (!area.column || !within(area.row, range.row)) return same;
      const n = range.column[1] - range.column[0] + 1;
      const next = insertSpan(area.column, range.column[0], n, MAX_COLUMNS);
      if (!next) return null;
      return { area: { ...area, column: next }, sheetId: onSheetId };
    }
    case "deleteCells": {
      if (onSheetId !== change.sheetId) return same;
      const { range } = change;
      if (areaInside(area, range)) return null;
      if (change.shift === "up") {
        if (!area.row || !within(area.column, range.column)) return same;
        const next = deleteSpan(area.row, range.row[0], range.row[1]);
        if (!next) return null;
        return { area: { ...area, row: next }, sheetId: onSheetId };
      }
      if (!area.column || !within(area.row, range.row)) return same;
      const next = deleteSpan(area.column, range.column[0], range.column[1]);
      if (!next) return null;
      return { area: { ...area, column: next }, sheetId: onSheetId };
    }
    case "move": {
      const { range } = change;
      const dr = change.toRow - range.row[0];
      const dc = change.toColumn - range.column[0];
      const inside = (rect: RangeRect) =>
        (area.row ? within(area.row, rect.row) : change.wholeColumns) &&
        (area.column ? within(area.column, rect.column) : change.wholeRows);
      if (onSheetId === change.sheetId && inside(range)) {
        return {
          area: {
            row: area.row && [area.row[0] + dr, area.row[1] + dr],
            column: area.column && [area.column[0] + dc, area.column[1] + dc],
          },
          sheetId: change.toSheetId,
        };
      }
      if (onSheetId === change.toSheetId) {
        const dest: RangeRect = {
          row: [range.row[0] + dr, range.row[1] + dr],
          column: [range.column[0] + dc, range.column[1] + dc],
        };
        // references to the overwritten destination cells break (Excel)
        if (inside(dest)) return null;
      }
      return same;
    }
    case "deleteSheet":
      return onSheetId === change.sheetId ? null : same;
    default:
      return same;
  }
}

/**
 * A range after some of its cells were cut and pasted. Its first and last
 * cells mark its ends (Excel): when a whole edge moves along the range,
 * the range is what stayed together with the place the edge went to.
 * A1:A10 is A1:A15 after moving A10 to A15, and A1:D1 is B1:D1 after moving
 * A1 to C1. Cells moved from its middle or to its side change nothing.
 */
function moveEdge(
  area: Area,
  change: Extract<ReferenceChange, { type: "move" }>
): Area | null {
  const { range } = change;
  const by = {
    row: change.toRow - range.row[0],
    column: change.toColumn - range.column[0],
  };
  const axes = [
    ["row", "column", change.wholeRows],
    ["column", "row", change.wholeColumns],
  ] as const;
  for (let i = 0; i < axes.length; i += 1) {
    const [along, across, whole] = axes[i];
    const span = area[along];
    const band = range[along];
    if (
      span &&
      by[across] === 0 &&
      (area[across] ? within(area[across], range[across]) : whole)
    ) {
      const first = band[0] <= span[0] && band[1] >= span[0];
      const last = band[0] <= span[1] && band[1] >= span[1];
      if (first !== last) {
        const stay = first ? [band[1] + 1, span[1]] : [span[0], band[0] - 1];
        const gone = first ? [span[0], band[1]] : [band[0], span[1]];
        return {
          ...area,
          [along]: [
            Math.min(stay[0], gone[0] + by[along]),
            Math.max(stay[1], gone[1] + by[along]),
          ],
        };
      }
    }
  }
  return null;
}

/**
 * Like `adjustArea`, for the cells a reference reads: a move can change one
 * end of the range only.
 */
export function adjustReferenceArea(
  area: Area,
  change: ReferenceChange,
  onSheetId: string
): { area: Area; sheetId: string } | null {
  if (
    change.type === "move" &&
    onSheetId === change.sheetId &&
    change.toSheetId === change.sheetId
  ) {
    const moved = moveEdge(area, change);
    if (moved) return { area: moved, sheetId: onSheetId };
  }
  return adjustArea(area, change, onSheetId);
}

/** Whether `change` can affect references on sheet `sheetId` at all. */
function changeTouchesSheet(change: ReferenceChange, sheetId: string) {
  if (change.type === "move") {
    return sheetId === change.sheetId || sheetId === change.toSheetId;
  }
  return sheetId === change.sheetId;
}

/* -------------------------------------------------------------------------- */
/*                         Sheet-aware formula rewriting                      */
/* -------------------------------------------------------------------------- */

export type SheetLookup = {
  /** sheet id for a (case-insensitive) sheet name, undefined if unknown */
  idOf: (name: string) => string | undefined;
  /** display name of a sheet id (after the change, e.g. the new name) */
  nameOf: (id: string) => string | undefined;
  /** ids of the worksheets in tab order, before the change */
  tabOrder?: () => string[];
};

/** Sheet lookup over `sheets`, aware of renames/deletes in `change`. */
export function createSheetLookup(
  sheets: {
    id?: string;
    name: string;
    order?: number;
    chartSheet?: unknown;
  }[],
  change?: ReferenceChange
): SheetLookup {
  const byName = new Map<string, string>();
  const byId = new Map<string, string>();
  sheets.forEach((s) => {
    if (s.id == null) return;
    byName.set(s.name.toLowerCase(), s.id);
    byId.set(s.id, s.name);
  });
  if (change?.type === "renameSheet") {
    // resolve the old name (formulas still use it) and print the new one;
    // the sheet object may already carry either name
    byName.delete(change.newName.toLowerCase());
    byName.set(change.oldName.toLowerCase(), change.sheetId);
    byId.set(change.sheetId, change.newName);
  } else if (change?.type === "deleteSheet") {
    byName.set(change.name.toLowerCase(), change.sheetId);
  }
  return {
    idOf: (name) => byName.get(name.toLowerCase()),
    nameOf: (id) => byId.get(id),
    tabOrder: () => tabOrderOf(sheets),
  };
}

/** Ids of the worksheets (no chart sheets) in tab order. */
function tabOrderOf(
  sheets: { id?: string; order?: number; chartSheet?: unknown }[]
) {
  return sheets
    .map((s, i) => ({ s, i, order: Number(s.order ?? i) }))
    .sort((a, b) => a.order - b.order || a.i - b.i)
    .filter(({ s }) => s.id != null && !s.chartSheet)
    .map(({ s }) => s.id!);
}

/**
 * A 3-D reference after `change`. It is about the same cells of several
 * sheets, so cells moving on one of them leave it alone (Excel); its ends
 * follow the names and the deletion of their sheets.
 */
function rewriteSpan(
  ref: ParsedRef,
  first: string,
  last: string,
  change: ReferenceChange,
  lookup: SheetLookup
): ParsedRef | "#REF!" | null {
  const ids: [string, string] = [lookup.idOf(first)!, lookup.idOf(last)!];
  if (change.type === "renameSheet") {
    if (change.keepSpans || !ids.includes(change.sheetId)) return null;
    const [a, b] = ids.map((id, i) =>
      id === change.sheetId ? change.newName : [first, last][i]
    );
    return { ...ref, prefix: sheetSpanPrefix(a, b), sheet: `${a}:${b}` };
  }
  if (change.type !== "deleteSheet" || !ids.includes(change.sheetId)) {
    return null;
  }
  const left = shrinkSpan(
    lookup.tabOrder?.() ?? ids,
    ...ids,
    new Set([change.sheetId])
  );
  return left ? spanBetween(ref, left, lookup.nameOf) : "#REF!";
}

/** `ref` over the sheets `ids` (first and last). */
function spanBetween(
  ref: ParsedRef,
  ids: [string, string],
  nameOf: (id: string) => string | undefined
): ParsedRef {
  const [a, b] = ids.map((id) => nameOf(id) ?? "");
  return {
    ...ref,
    prefix: sheetSpanPrefix(a, b),
    sheet: a === b ? a : `${a}:${b}`,
  };
}

/** The two names in the sheet part of a 3-D reference, else null. */
export function spanNames(sheet: string | null): [string, string] | null {
  const at = sheet?.indexOf(":") ?? -1;
  // ('C:\\[Book.xlsx]Sheet1'!A1 is another workbook)
  if (at < 0 || sheet!.indexOf("[") >= 0) return null;
  return [sheet!.slice(0, at), sheet!.slice(at + 1)];
}

function refToArea(ref: ParsedRef): Area {
  return {
    row: ref.kind === "cols" ? null : [ref.r1, ref.r2],
    column: ref.kind === "rows" ? null : [ref.c1, ref.c2],
  };
}

/**
 * Rewrite the references of `formula` for a workbook `change`.
 *
 * `hostSheetId` is the sheet the formula lives on (it resolves unqualified
 * references). `newHostSheetId` is where it lives afterwards (differs only
 * for formulas that are themselves moved to another sheet): unqualified
 * references to the old host then gain a sheet prefix, and references that
 * now point at the new host lose nothing (qualified ones stay qualified).
 */
export function rewriteFormula(
  formula: string,
  change: ReferenceChange,
  hostSheetId: string,
  lookup: SheetLookup,
  newHostSheetId: string = hostSheetId
): string {
  if (!formula) return formula;
  const rewrite = (ref: ParsedRef): ParsedRef | "#REF!" | null => {
    let sheetId: string | undefined;
    if (ref.sheet == null) sheetId = hostSheetId;
    else if (ref.sheet.indexOf(":") >= 0) {
      const ends = spanNames(ref.sheet);
      if (!ends || lookup.idOf(ends[1]) == null) return null;
      if (lookup.idOf(ends[0]) != null) {
        return rewriteSpan(ref, ends[0], ends[1], change, lookup);
      }
      if (ref.prefix.startsWith("'")) return null;
      // a range from a defined name to a cell (name:Sheet1!A1)
      const cell = rewrite({
        ...ref,
        prefix: ref.prefix.slice(ends[0].length + 1),
        sheet: ends[1],
      });
      if (!cell || cell === "#REF!") return cell;
      return { ...cell, prefix: `${ends[0]}:${cell.prefix}` };
    } else {
      sheetId = lookup.idOf(ref.sheet);
      // unknown sheet or external reference: leave as written
      if (sheetId == null) return null;
    }

    let target = sheetId;
    let next = ref;
    if (change.type === "renameSheet") {
      if (ref.sheet != null && sheetId === change.sheetId) {
        return {
          ...ref,
          prefix: sheetPrefix(change.newName),
          sheet: change.newName,
        };
      }
    } else if (changeTouchesSheet(change, sheetId)) {
      const res = adjustReferenceArea(refToArea(ref), change, sheetId);
      if (!res) return "#REF!";
      target = res.sheetId;
      const { area } = res;
      next = { ...ref };
      if (area.row) [next.r1, next.r2] = area.row;
      if (area.column) [next.c1, next.c2] = area.column;
    }

    if (target === newHostSheetId && ref.sheet == null) return next;
    if (target === sheetId && ref.sheet != null) return next;
    // the reference now needs a (different) sheet prefix
    const name = lookup.nameOf(target);
    if (name == null) return "#REF!";
    return { ...next, prefix: sheetPrefix(name), sheet: name };
  };
  const out = transformReferences(formula, rewrite);
  if (change.type === "renameSheet") {
    return renameQualifiedNames(out, change.oldName, change.newName);
  }
  return change.type === "deleteSheet"
    ? replaceQualifiedNames(out, change.name, () => "#REF!")
    : out;
}

const QUALIFIER_RE =
  /"(?:[^"]|"")*(?:"|$)|('(?:[^']|'')*(?:'!?|$)|[A-Za-z0-9_.\u00C0-\uFFFF]+!?)([A-Za-z_\\\u00C0-\uFFFF][A-Za-z0-9_.\\?\u00C0-\uFFFF]*(?![:(!]))?/g;

/** Renames the sheet of defined names written with it (`Sheet1!Rate`). */
export function renameQualifiedNames(
  formula: string,
  oldName: string,
  newName: string
): string {
  const prefix = sheetPrefix(newName);
  return replaceQualifiedNames(formula, oldName, (name) => prefix + name);
}

/** Replaces the defined names written with the sheet `sheetName`. */
function replaceQualifiedNames(
  formula: string,
  sheetName: string,
  replacement: (name: string) => string
): string {
  if (formula.indexOf("!") < 0) return formula;
  const wanted = sheetName.toLowerCase();
  let out = "";
  let end = 0;
  Array.from(maskBrackets(formula).matchAll(QUALIFIER_RE)).forEach((m) => {
    const [, prefix, name] = m;
    if (!prefix?.endsWith("!") || !name || CELL_RE.test(name)) return;
    if (unquoteSheet(prefix)?.toLowerCase() !== wanted) return;
    out += formula.slice(end, m.index) + replacement(name);
    end = m.index! + m[0].length;
  });
  return end > 0 ? out + formula.slice(end) : formula;
}

/**
 * Rewrite a bare reference text such as a data-validation list source
 * (`Sheet1!A1:A5`, `$B$2:$B$9`) or an internal hyperlink target. Returns
 * null when the reference was deleted.
 */
export function rewriteReferenceText(
  text: string,
  change: ReferenceChange,
  hostSheetId: string,
  lookup: SheetLookup
): string | null {
  const out = rewriteFormula(text, change, hostSheetId, lookup);
  return out.indexOf("#REF!") >= 0 ? null : out;
}

/* -------------------------------------------------------------------------- */
/*                            Workbook-wide rewrite                           */
/* -------------------------------------------------------------------------- */

export type ReferenceAdjusterApi = {
  lookup: SheetLookup;
  /** rewrite a formula (with or without `=`) living on `hostSheetId` */
  rewriteFormula: (formula: string, hostSheetId: string) => string;
  /** rewrite a bare reference text; null when it was deleted */
  rewriteReferenceText: (text: string, hostSheetId: string) => string | null;
  /** new position of a rectangle on `sheetId`; null when deleted */
  adjustRange: (range: RangeRect, sheetId: string) => RangeRect | null;
  /**
   * Like `adjustRange`, but also tells on which sheet the rectangle ends up
   * (a block moved to another sheet takes its contents with it).
   */
  locateRange: (
    range: RangeRect,
    sheetId: string
  ) => { range: RangeRect; sheetId: string } | null;
};

/**
 * Callback run by {@link adjustReferences} for every structural change, so
 * other data models (defined names, tables, charts, notes, ...) keep their
 * references in sync. It is called once per change, before the cells are
 * actually moved. It may return a "finisher": a function run once the
 * caller has moved the cells (see {@link finishReferenceChange}), for work
 * that needs the new cell layout (e.g. writing the header of a table column
 * that was just inserted).
 */
export type ReferenceAdjuster = (
  ctx: Context,
  change: ReferenceChange,
  api: ReferenceAdjusterApi
) => void | (() => void);

/*
 * The registry lives on a hoisted function so that modules registering
 * adjusters while this module is still being evaluated (import cycles) do
 * not hit an uninitialised binding.
 */
function registry(): Map<string, ReferenceAdjuster> {
  const holder = registry as unknown as {
    adjusters?: Map<string, ReferenceAdjuster>;
  };
  if (!holder.adjusters) holder.adjusters = new Map();
  return holder.adjusters;
}

function pendingFinishers(): (() => void)[] {
  const holder = pendingFinishers as unknown as { list?: (() => void)[] };
  if (!holder.list) holder.list = [];
  return holder.list;
}

/**
 * Register a reference adjuster under `key` (re-registering replaces it).
 * Returns a function that unregisters it.
 */
export function registerReferenceAdjuster(
  key: string,
  adjuster: ReferenceAdjuster
) {
  registry().set(key, adjuster);
  return () => {
    if (registry().get(key) === adjuster) registry().delete(key);
  };
}

export function unregisterReferenceAdjuster(key: string) {
  registry().delete(key);
}

/** Keys of the registered adjusters (in registration order). */
export function getReferenceAdjusterKeys() {
  return Array.from(registry().keys());
}

/**
 * Run the finishers returned by the adjusters of the last
 * {@link adjustReferences} call. Callers moving cells call it (through
 * {@link recalcAfterStructuralChange}) once the cells are in place; it is a
 * no-op when nothing is pending.
 */
export function finishReferenceChange() {
  const list = pendingFinishers();
  while (list.length > 0) {
    const fn = list.shift()!;
    fn();
  }
}

function isFormulaString(f: unknown): f is string {
  return typeof f === "string" && f.length > 1 && f[0] === "=";
}

/** Cheap pre-filter: can `f` on `hostId` contain a reference `change` affects? */
function mayBeAffected(
  f: string,
  hostId: string,
  change: ReferenceChange,
  names: string[]
) {
  if (change.type !== "renameSheet" && changeTouchesSheet(change, hostId)) {
    return true;
  }
  if (f.indexOf("!") < 0) return false;
  const lower = f.toLowerCase();
  return names.some((n) => lower.indexOf(n) >= 0);
}

function inRange(r: number, c: number, range: RangeRect) {
  return (
    r >= range.row[0] &&
    r <= range.row[1] &&
    c >= range.column[0] &&
    c <= range.column[1]
  );
}

/** New position (and sheet) of a rectangle; null when it was deleted. */
export function locateRangeForChange(
  range: RangeRect,
  change: ReferenceChange,
  sheetId: string,
  /** the range is a reference: its ends can move on their own */
  isReference = false
): { range: RangeRect; sheetId: string } | null {
  const res = (isReference ? adjustReferenceArea : adjustArea)(
    { row: [...range.row] as Span, column: [...range.column] as Span },
    change,
    sheetId
  );
  if (!res) return null;
  return {
    range: {
      row: res.area.row as [number, number],
      column: res.area.column as [number, number],
    },
    sheetId: res.sheetId,
  };
}

export function adjustRangeForChange(
  range: RangeRect,
  change: ReferenceChange,
  sheetId: string
): RangeRect | null {
  const res = adjustArea(
    { row: [...range.row] as Span, column: [...range.column] as Span },
    change,
    sheetId
  );
  if (!res) return null;
  return {
    row: res.area.row as [number, number],
    column: res.area.column as [number, number],
  };
}

/**
 * Apply `change` to every reference in the workbook: cell formulas on all
 * sheets, data-validation list sources and custom formulas, internal
 * hyperlinks, conditional-format formulas, and every registered adjuster.
 *
 * Call it BEFORE the cells are moved/inserted/deleted (moved formula cells
 * are rewritten in place and carried along by the caller). Positional data
 * that is keyed by cell (merges, data-validation keys, hyperlink keys,
 * conditional-format ranges on the changed sheet, ...) stays the caller's
 * job. Returns the number of formulas whose text changed.
 */
export function adjustReferences(ctx: Context, change: ReferenceChange) {
  if (change.type === "move" && change.wholeColumns == null) {
    const grid = ctx.luckysheetfile.find((s) => s.id === change.sheetId)?.data;
    const { row, column } = change.range;
    change = {
      ...change,
      wholeColumns: !!grid && row[0] === 0 && row[1] >= grid.length - 1,
      wholeRows:
        !!grid &&
        column[0] === 0 &&
        column[1] >= (grid[0]?.length ?? Infinity) - 1,
    };
  }
  // a previous change whose caller never finished: its cells have moved by
  // now, so complete it before looking at the new one
  finishReferenceChange();
  const files = ctx.luckysheetfile || [];
  const lookup = createSheetLookup(files, change);
  const names: string[] = [];
  const addName = (n?: string) => {
    if (!n) return;
    names.push(n.toLowerCase());
    // quoted names escape ' as ''
    if (n.indexOf("'") >= 0) names.push(n.toLowerCase().replace(/'/g, "''"));
  };
  if (change.type === "renameSheet") addName(change.oldName);
  else if (change.type === "deleteSheet") addName(change.name);
  else {
    addName(lookup.nameOf(change.sheetId));
    if (change.type === "move") addName(lookup.nameOf(change.toSheetId));
  }

  let count = 0;
  // several cells may hold the same validation rule object
  const visited = new Set<object>();
  const rewriteCellFormula = (
    cell: Cell | null | undefined,
    hostId: string,
    r: number,
    c: number
  ) => {
    if (!cell || !isFormulaString(cell.f)) return;
    const moved =
      change.type === "move" &&
      hostId === change.sheetId &&
      inRange(r, c, change.range);
    if (!moved && !mayBeAffected(cell.f, hostId, change, names)) return;
    const newHost = moved ? (change as any).toSheetId : hostId;
    const next = rewriteFormula(cell.f, change, hostId, lookup, newHost);
    if (next !== cell.f) {
      cell.f = next;
      count += 1;
    }
  };

  for (let i = 0; i < files.length; i += 1) {
    const file = files[i];
    const hostId = file.id;
    if (hostId == null) continue;
    // the formulas of a sheet being deleted go away with it
    if (change.type === "deleteSheet" && hostId === change.sheetId) continue;
    if (file.data?.length) {
      const { data } = file;
      const latest = peek(data);
      // the caller moves these rows and writes to them afterwards, which an
      // update allows for drafts only
      const moves =
        change.type !== "renameSheet" && changeTouchesSheet(change, hostId);
      for (let r = 0; r < latest.length; r += 1) {
        const row = peek(moves ? data[r] : latest[r]);
        if (!row) continue;
        for (let c = 0; c < row.length; c += 1) {
          if (row[c] != null && peek(row[c])!.f != null) {
            rewriteCellFormula(data[r][c], hostId, r, c);
          }
        }
      }
    } else if (file.celldata) {
      // sheets that were never opened keep their cells in `celldata`
      file.celldata.forEach((item) => {
        rewriteCellFormula(item.v as Cell, hostId, item.r, item.c);
      });
    }

    // data validation: list sources and custom formulas
    const dv = file.dataVerification;
    if (dv) {
      Object.keys(dv).forEach((key) => {
        const item = dv[key];
        if (!item || visited.has(item)) return;
        visited.add(item);
        (["value1", "value2"] as const).forEach((field) => {
          const v = item[field];
          if (typeof v !== "string" || v === "") return;
          if (isFormulaString(v)) {
            const next = rewriteFormula(v, change, hostId, lookup);
            if (next !== v) item[field] = next;
          } else if (item.type === "dropdown" && field === "value1") {
            const ref = parseRef(v);
            if (!ref) return;
            const next = rewriteFormula(v, change, hostId, lookup);
            if (next !== v) item[field] = next;
          }
        });
      });
    }

    // internal hyperlinks
    const links = file.hyperlink;
    if (links) {
      Object.keys(links).forEach((key) => {
        const link = links[key];
        if (!link) return;
        if (link.linkType === "cellrange" && parseRef(link.linkAddress)) {
          const next = rewriteFormula(link.linkAddress, change, hostId, lookup);
          if (next !== link.linkAddress) link.linkAddress = next;
        } else if (
          link.linkType === "sheet" &&
          change.type === "renameSheet" &&
          link.linkAddress.toLowerCase() === change.oldName.toLowerCase()
        ) {
          link.linkAddress = change.newName;
        }
      });
    }

    // conditional formatting rules written as formulas
    const cf = file.luckysheet_conditionformat_save;
    if (cf) {
      cf.forEach((rule: any) => {
        if (!rule || !Array.isArray(rule.conditionValue)) return;
        rule.conditionValue.forEach((v: unknown, k: number) => {
          if (!isFormulaString(v)) return;
          const next = rewriteFormula(v, change, hostId, lookup);
          if (next !== v) rule.conditionValue[k] = next;
        });
      });
    }
  }

  const adjusters = registry();
  if (adjusters.size > 0) {
    const api: ReferenceAdjusterApi = {
      lookup,
      rewriteFormula: (f, hostSheetId) =>
        rewriteFormula(f, change, hostSheetId, lookup),
      rewriteReferenceText: (text, hostSheetId) =>
        rewriteReferenceText(text, change, hostSheetId, lookup),
      adjustRange: (range, sheetId) =>
        adjustRangeForChange(range, change, sheetId),
      locateRange: (range, sheetId) =>
        locateRangeForChange(range, change, sheetId),
    };
    const pending = pendingFinishers();
    adjusters.forEach((fn) => {
      const finish = fn(ctx, change, api);
      if (typeof finish === "function") pending.push(finish);
    });
  }

  if (ctx.formulaCache) ctx.formulaCache.formulaCellInfoMap = null;
  // renaming a sheet moves no cells: nothing to wait for
  if (change.type === "renameSheet") finishReferenceChange();
  return count;
}

export type WorkbookFormulaSite = {
  kind: "cell" | "dataVerification" | "conditionalFormat" | "definedName";
  /** sheet the formula lives on (for names: the sheet storing the name) */
  sheetId: string;
  /** cell position, for cell formulas only */
  r?: number;
  c?: number;
};

/**
 * Apply `fn` to every formula text of the workbook: cell formulas (loaded
 * or not), data-validation formulas, conditional-format formulas and
 * defined-name definitions. `fn` returns the new text (the same string when
 * unchanged). Returns the number of formulas changed. Used for rewrites that
 * are not positional, such as renaming a table or one of its columns.
 */
export function rewriteWorkbookFormulas(
  ctx: Context,
  fn: (formula: string, site: WorkbookFormulaSite) => string
) {
  let count = 0;
  const files = ctx.luckysheetfile || [];
  files.forEach((file) => {
    const sheetId = file.id;
    if (sheetId == null) return;
    const visitCell = (cell: Cell | null | undefined, r: number, c: number) => {
      if (!cell || !isFormulaString(cell.f)) return;
      const next = fn(cell.f, { kind: "cell", sheetId, r, c });
      if (next !== cell.f) {
        cell.f = next;
        count += 1;
      }
    };
    if (file.data?.length) {
      const { data } = file;
      const latest = peek(data);
      for (let r = 0; r < latest.length; r += 1) {
        const row = peek(latest[r]);
        if (!row) continue;
        for (let c = 0; c < row.length; c += 1) {
          if (row[c] != null && peek(row[c])!.f != null) {
            visitCell(data[r][c], r, c);
          }
        }
      }
    } else if (file.celldata) {
      file.celldata.forEach((item) =>
        visitCell(item.v as Cell, item.r, item.c)
      );
    }
    const dv = file.dataVerification;
    if (dv) {
      Object.keys(dv).forEach((key) => {
        const item = dv[key];
        if (!item) return;
        (["value1", "value2"] as const).forEach((field) => {
          const v = item[field];
          if (!isFormulaString(v)) return;
          const next = fn(v, { kind: "dataVerification", sheetId });
          if (next !== v) {
            item[field] = next;
            count += 1;
          }
        });
      });
    }
    const cf = file.luckysheet_conditionformat_save;
    if (cf) {
      cf.forEach((rule: any) => {
        if (!rule || !Array.isArray(rule.conditionValue)) return;
        rule.conditionValue.forEach((v: unknown, k: number) => {
          if (!isFormulaString(v)) return;
          const next = fn(v, { kind: "conditionalFormat", sheetId });
          if (next !== v) {
            rule.conditionValue[k] = next;
            count += 1;
          }
        });
      });
    }
    const names = file.definedNames;
    if (names?.length) {
      let changed = false;
      const next = names.map((d) => {
        if (!isFormulaString(d.refersTo)) return d;
        const refersTo = fn(d.refersTo, { kind: "definedName", sheetId });
        if (refersTo === d.refersTo) return d;
        changed = true;
        count += 1;
        return { ...d, refersTo };
      });
      // a new array: the name index is memoised on the array identity
      if (changed) file.definedNames = next;
    }
  });
  if (count > 0 && ctx.formulaCache) {
    ctx.formulaCache.formulaCellInfoMap = null;
  }
  return count;
}

/** Formulas whose result depends on the order or the number of the tabs. */
const TAB_ORDER_RE = /:[^:!"]*!|(?:^|[^A-Za-z0-9_.]|_xlfn\.)SHEETS?\s*\(/i;

/**
 * Follows a change of the tab order (Excel, "Create a 3-D reference"): the
 * ends of a 3-D reference stay its ends wherever they are, unless they
 * changed places. Then the end that was moved gives way to its neighbour
 * inside the span. `before` and `after` are worksheet ids in tab order,
 * `moved` the ids that were moved. Formulas depending on the order are
 * recalculated.
 */
export function adjustForTabOrder(
  ctx: Context,
  before: string[],
  after: string[],
  moved: Set<string>
) {
  if (_.isEqual(before, after) || !dependsOnTabs(ctx)) return;
  const lookup = createSheetLookup(ctx.luckysheetfile);
  const follow = (formula: string) => {
    if (!TAB_ORDER_RE.test(formula)) return formula;
    return transformReferences(formula, (ref) => {
      const ends = spanNames(ref.sheet)?.map((name) => lookup.idOf(name));
      if (!ends || ends[0] == null || ends[1] == null) return null;
      const [a, b] = ends as [string, string];
      const forward = (order: string[]) => order.indexOf(a) <= order.indexOf(b);
      if (forward(before) === forward(after)) return null;
      const left = shrinkSpan(before, a, b, moved);
      return left && spanBetween(ref, left, lookup.nameOf);
    });
  };
  rewriteWorkbookFormulas(ctx, follow);
  // the formulas tables keep for the rows to come
  ctx.luckysheetfile.forEach((sheet) =>
    sheet.tables?.forEach((table) =>
      table.columns.forEach((col) => {
        const { calculatedFormula, totalFormula } = col;
        if (calculatedFormula) {
          const next = follow(calculatedFormula);
          if (next !== calculatedFormula) col.calculatedFormula = next;
        }
        if (totalFormula) {
          const next = follow(totalFormula);
          if (next !== totalFormula) col.totalFormula = next;
        }
      })
    )
  );
  recalcAfterStructuralChange(ctx);
}

/** Whether a formula depends on the order or number of the tabs (no drafts). */
function dependsOnTabs(ctx: Context) {
  const depends = (text: unknown) =>
    typeof text === "string" && TAB_ORDER_RE.test(text);
  const cellDepends = (cell: unknown) => depends((peek(cell) as Cell)?.f);
  const files = peek(peek(ctx).luckysheetfile) as Sheet[];
  return files.some((file) => {
    const sheet = peek(file);
    const data = peek(sheet.data);
    if (
      data?.length
        ? data.some((row) => (peek(row) as unknown[])?.some(cellDepends))
        : peek(sheet.celldata)?.some((item) => cellDepends(peek(item)?.v))
    ) {
      return true;
    }
    return (
      sheet.definedNames?.some((d) => depends(d.refersTo)) ||
      sheet.tables?.some((t) =>
        t.columns.some(
          (col) => depends(col.calculatedFormula) || depends(col.totalFormula)
        )
      ) ||
      Object.values(sheet.dataVerification ?? {}).some(
        (item: any) => depends(item?.value1) || depends(item?.value2)
      ) ||
      sheet.luckysheet_conditionformat_save?.some((rule: any) =>
        (Array.isArray(rule?.conditionValue) ? rule.conditionValue : []).some(
          depends
        )
      )
    );
  });
}

/** Recalculates when a formula depends on the order or number of the tabs. */
export function recalcTabDependents(ctx: Context) {
  if (dependsOnTabs(ctx)) recalcAfterStructuralChange(ctx);
}

/** Whether any sheet of the workbook holds a formula. */
export function workbookHasFormulas(ctx: Context) {
  const files = ctx.luckysheetfile || [];
  for (let i = 0; i < files.length; i += 1) {
    const { data: matrix, celldata } = files[i];
    if (matrix) {
      const data = peek(matrix);
      for (let r = 0; r < data.length; r += 1) {
        const row = peek(data[r]);
        if (!row) continue;
        for (let c = 0; c < row.length; c += 1) {
          if (row[c] != null && isFormulaString(peek(row[c])!.f)) return true;
        }
      }
    } else if (celldata?.some((d) => isFormulaString((d.v as Cell)?.f))) {
      return true;
    }
  }
  return false;
}

const structuralChanges = { open: 0 };

/**
 * Runs `fn`, which makes many structural changes one after another, and
 * recalculates once after the last of them.
 */
export function inOneRecalculation<T>(ctx: Context, fn: () => T): T {
  structuralChanges.open += 1;
  try {
    return fn();
  } finally {
    structuralChanges.open -= 1;
    recalcAfterStructuralChange(ctx);
  }
}

/**
 * Recalculate every formula after a structural change (insert/delete of
 * rows, columns, cells or sheets, moves): references were rewritten and
 * position-dependent functions (ROW, COLUMN, OFFSET, ...) may now return
 * something else. Results are queued in `ctx.groupValuesRefreshData` like
 * any other recalculation.
 */
export function recalcAfterStructuralChange(ctx: Context) {
  finishReferenceChange();
  const fc = ctx.formulaCache;
  if (!fc) return;
  fc.formulaCellInfoMap = null;
  if (structuralChanges.open > 0) return;
  if (!workbookHasFormulas(ctx)) return;
  if (!ctx.groupValuesRefreshData) ctx.groupValuesRefreshData = [];
  fc.execFunctionExist = undefined;
  execFunctionGroup(
    ctx,
    null as any,
    null as any,
    null,
    ctx.currentSheetId,
    undefined,
    true
  );
  fc.execFunctionGlobalData = null;
}
