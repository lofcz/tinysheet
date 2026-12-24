/**
 * PivotTables.
 *
 * A PivotTable is stored on the sheet showing its report
 * (`sheet.pivotTables`): its source (a range with a header row, or a table
 * name), the anchor of the report body, the fields on the Rows / Columns /
 * Values / Filters areas, per-field settings (sorting, label, value and
 * date filters, hidden items, date, number and manual groups, subtotals),
 * calculated fields and options (layout, subtotals, grand totals, style,
 * empty-cell text, preserve formatting, auto refresh).
 *
 * `refreshPivotTable` reads the source, groups and aggregates it
 * (`computePivot`) and writes the report into the sheet's cells as ordinary
 * values with pivot styling, so it renders, copies and exports like any
 * other cells. The cells covered are remembered (`output`) together with
 * the layout of the row and column items (`layout`), which GETPIVOTDATA and
 * drill-down read. Cells of a report are protected: the UI refuses edits
 * there (`pivotAt`).
 *
 * Aggregation follows Excel: Count counts non-empty cells, Count Numbers
 * and the numeric functions look at numbers only, StdDev/Var are sample
 * statistics and StdDevp/Varp population ones; totals only include the
 * items left visible by label, value and item filters.
 */
import _ from "lodash";
import { v4 as uuidv4 } from "uuid";
import type { Context } from "../context";
import type {
  Cell,
  CellMatrix,
  PivotAggregate,
  PivotAxisItem,
  PivotDateFilter,
  PivotDateGroup,
  PivotFieldSettings,
  PivotGroupRange,
  PivotLabelFilter,
  PivotLayout,
  PivotOptions,
  PivotSource,
  PivotTable,
  PivotValueField,
  PivotValueFilter,
  Sheet,
} from "../types";
import { generateRandomSheetName, getSheetIndex } from "../utils";
import { pivotLocale, pivotText, PivotLocale } from "../locale/pivot";
import { customListOf, serialToDateParts } from "./autofill";
import { canvasAutofitMeasure, type AutofitMeasure } from "./autofit";
import { peek } from "./dependencyGraph";
import { datePeriodRange, type DatePeriod } from "./filter";
import { is_date, update as formatWithCode } from "./format";
import { parseInput } from "./inputParse";
import { recalculateWorkbook, resolveNameRange } from "./names";
import { MAX_COLUMNS, MAX_ROWS } from "./refAdjust";
import { changeSheet, moveSheet } from "./sheet";
import { compareTexts } from "./textOrder";
import {
  createTable,
  findTable,
  getTables,
  tableAreas,
  uniqueColumnNames,
} from "./tables";
import { valueIsError } from "./validation";
import { createWildcardMatcher } from "./wildcard";
import { holdReadOnlyCells } from "./writeGuard";

type Span = { row: [number, number]; column: [number, number] };

export const PIVOT_VALUES_FIELD = "__values__";

export const PIVOT_AGGREGATES: PivotAggregate[] = [
  "sum",
  "count",
  "average",
  "max",
  "min",
  "product",
  "countNums",
  "stdDev",
  "stdDevp",
  "var",
  "varp",
];

export const PIVOT_DATE_GROUPS: PivotDateGroup[] = [
  "years",
  "quarters",
  "months",
  "days",
  "hours",
  "minutes",
  "seconds",
];

export const DEFAULT_PIVOT_OPTIONS: PivotOptions = {
  layout: "compact",
  subtotals: "top",
  grandTotalRow: true,
  grandTotalColumn: true,
  preserveFormatting: true,
  autoRefresh: false,
};

/** Header / total fill of the report (Excel's PivotStyleLight16). */
export const PIVOT_HEADER_BG = "#DDEBF7";
/** The same for PivotStyleLight15 to Light21 (black, accents 1 to 6). */
const LIGHT_STYLE_BG = [
  "#D9D9D9",
  PIVOT_HEADER_BG,
  "#FCE4D6",
  "#EDEDED",
  "#FFF2CC",
  "#D9E1F2",
  "#E2EFDA",
];

function headerFill(pivot: PivotTable): string | undefined {
  const name = pivot.options.style?.name;
  if (name === "") return undefined;
  const n = Number(/^PivotStyleLight(\d+)$/.exec(name ?? "")?.[1]);
  return LIGHT_STYLE_BG[n - 15] ?? PIVOT_HEADER_BG;
}
/** Fill of an empty PivotTable's placeholder area. */
export const PIVOT_PLACEHOLDER_BG = "#F2F2F2";

export type PivotError =
  | "source"
  | "headers"
  | "location"
  | "overlapPivot"
  | "overlapTable"
  | "replaceData"
  | "duplicateName"
  | "notFound";

export type CreatePivotOptions = {
  /** Put the report on a new sheet (default) or at `anchor` of `sheetId`. */
  newSheet?: boolean;
  sheetId?: string;
  anchor?: { r: number; c: number };
  name?: string;
  newSheetId?: string;
  force?: boolean;
};

export type PivotPatch = Partial<
  Pick<
    PivotTable,
    | "name"
    | "rows"
    | "columns"
    | "values"
    | "filters"
    | "fields"
    | "calculatedFields"
    | "anchor"
    | "rowHeaderCaption"
    | "colHeaderCaption"
    | "source"
  >
> & { options?: Partial<PivotOptions> };

/**
 * The settings of the fields after the value fields changed: sorting by a
 * value and value filters stay with their value field, and end with it.
 */
function followValues(
  fields: PivotTable["fields"],
  before: PivotValueField[],
  after: PivotValueField[]
) {
  if (!fields || _.isEqual(before, after)) return fields;
  const taken = new Set<number>();
  const to = before.map((v, i) => {
    const same = (j: number) => !taken.has(j) && _.isEqual(after[j], v);
    const j = same(i) ? i : after.findIndex((_v, k) => same(k));
    if (j >= 0) taken.add(j);
    return j;
  });
  // a field edited in place keeps its position
  if (before.length === after.length) {
    to.forEach((j, i) => {
      if (j < 0 && !taken.has(i)) to[i] = i;
    });
  }
  return _.mapValues(fields, (settings) => {
    const next = { ...settings };
    if (next.sortByValue != null) {
      const j = to[next.sortByValue] ?? -1;
      if (j >= 0) next.sortByValue = j;
      else {
        delete next.sortByValue;
        delete next.sort;
      }
    }
    if (next.valueFilter) {
      const j = to[next.valueFilter.valueIndex] ?? -1;
      if (j >= 0) next.valueFilter = { ...next.valueFilter, valueIndex: j };
      else delete next.valueFilter;
    }
    return next;
  });
}

function applyPatch(prev: PivotTable, patch: PivotPatch): PivotTable {
  return {
    ...prev,
    ...(patch.values && {
      fields: followValues(prev.fields, prev.values, patch.values),
    }),
    ...patch,
    options: { ...prev.options, ...patch.options },
  } as PivotTable;
}

/* ------------------------------------------------------------------------ */
/* Lookup                                                                   */
/* ------------------------------------------------------------------------ */

function sheetOf(ctx: Context, sheetId: string): Sheet | undefined {
  const i = getSheetIndex(ctx, sheetId);
  return i == null ? undefined : ctx.luckysheetfile[i];
}

export type PivotRef = { sheetId: string; pivot: PivotTable };

/** Every PivotTable of the workbook (or of one sheet). */
export function getPivotTables(ctx: Context, sheetId?: string): PivotRef[] {
  const out: PivotRef[] = [];
  const files = (peek(peek(ctx).luckysheetfile) as Sheet[]) ?? [];
  files.forEach((raw) => {
    const f = peek(raw);
    if (!f?.id || (sheetId != null && f.id !== sheetId)) return;
    (peek(f.pivotTables) ?? []).forEach((p) => {
      out.push({ sheetId: f.id!, pivot: peek(p) });
    });
  });
  return out;
}

export function findPivotTable(
  ctx: Context,
  sheetId: string,
  id: string
): PivotTable | null {
  const sheet = sheetOf(ctx, sheetId);
  return sheet?.pivotTables?.find((p) => p.id === id) ?? null;
}

function inSpan(span: Span | undefined, r: number, c: number) {
  return (
    !!span &&
    r >= span.row[0] &&
    r <= span.row[1] &&
    c >= span.column[0] &&
    c <= span.column[1]
  );
}

function spansOverlap(a: Span, b: Span) {
  return !(
    a.row[1] < b.row[0] ||
    b.row[1] < a.row[0] ||
    a.column[1] < b.column[0] ||
    b.column[1] < a.column[0]
  );
}

/** The cells of a report from `body` on, and the report filters above it. */
function areasOf({ row, column }: Span, body: number): Span[] {
  const areas: Span[] = [{ row: [body, row[1]], column: [...column] }];
  // a blank row follows the filters
  if (body - 2 >= row[0]) {
    areas.push({
      row: [row[0], body - 2],
      column: [column[0], column[0] + 1],
    });
  }
  return areas;
}

/**
 * The areas of a report. As in Excel, what is beside and right below its
 * report filters isn't part of it.
 */
export function pivotAreas({
  output,
  layout,
  filters,
}: Pick<PivotTable, "output" | "layout" | "filters">): Span[] {
  if (!output) return [];
  const above = filters?.length ? filters.length + 1 : 0;
  return areasOf(output, layout?.row ?? output.row[0] + above);
}

const inAreas = (areas: Span[], r: number, c: number) =>
  areas.some((area) => inSpan(area, r, c));

/** The PivotTable whose report covers cell (r, c) of a sheet. */
export function pivotAt(
  ctx: Context,
  sheetId: string,
  r: number,
  c: number
): PivotTable | null {
  return (
    getPivotTables(ctx, sheetId).find((p) => inAreas(pivotAreas(p.pivot), r, c))
      ?.pivot ?? null
  );
}

/** The PivotTable whose report intersects a range of a sheet. */
export function pivotInRange(
  ctx: Context,
  sheetId: string,
  range: { row: number[]; column: number[] }
): PivotTable | null {
  const span: Span = {
    row: [range.row[0], range.row[1] ?? range.row[0]],
    column: [range.column[0], range.column[1] ?? range.column[0]],
  };
  return (
    getPivotTables(ctx, sheetId).find((p) =>
      pivotAreas(p.pivot).some((area) => spansOverlap(area, span))
    )?.pivot ?? null
  );
}

/** First free "PivotTableN" name of the workbook. */
export function nextPivotTableName(ctx: Context) {
  const used = new Set(
    getPivotTables(ctx).map((p) => p.pivot.name.toUpperCase())
  );
  for (let i = 1; ; i += 1) {
    const name = `PivotTable${i}`;
    if (!used.has(name.toUpperCase())) return name;
  }
}

/* ------------------------------------------------------------------------ */
/* Source                                                                   */
/* ------------------------------------------------------------------------ */

export type PivotSourceField = {
  name: string;
  index: number;
  /** Every non-empty value is a number with a date format. */
  isDate: boolean;
  /** Every non-empty value is a number. */
  isNumeric: boolean;
};

export type PivotSourceData = {
  sheetId: string;
  range: Span;
  fields: PivotSourceField[];
  /** Data rows (cells), one per source row under the header. */
  records: (Cell | null)[][];
};

/** The sheet range a source refers to (header row included). */
export function resolvePivotSource(
  ctx: Context,
  source: PivotSource
): { sheetId: string; range: Span; headers?: string[] } | null {
  if (source.table) {
    const t = findTable(ctx, source.table);
    if (!t) {
      const named = resolveNameRange(ctx, source.table);
      if (!named) return null;
      const { sheetId, row, column } = named;
      return { sheetId, range: { row, column } };
    }
    const { dataEnd } = tableAreas(t.table);
    const top = t.table.range.row[0];
    return {
      sheetId: t.sheetId,
      range: {
        row: [top, Math.max(top, dataEnd)],
        column: [...t.table.range.column] as [number, number],
      },
      // a table whose header row is off keeps its column names
      headers: t.table.headerRow
        ? undefined
        : t.table.columns.map((col) => col.name),
    };
  }
  if (!source.sheetId || !source.range) return null;
  if (!sheetOf(ctx, source.sheetId)) return null;
  return { sheetId: source.sheetId, range: source.range };
}

function cellText(cell: Cell | null | undefined): string {
  if (cell?.v == null) return "";
  if (cell.m != null) return String(cell.m);
  return String(cell.v);
}

function isDateCell(cell: Cell | null | undefined) {
  const fa = cell?.ct?.fa;
  if (typeof cell?.v !== "number" || !fa) return false;
  if (cell.ct?.t === "d") return true;
  try {
    return !!is_date(fa);
  } catch {
    return false;
  }
}

function isBlankCell(cell: Cell | null | undefined) {
  return cell?.v == null || cell.v === "";
}

/** Reads the header and data rows of a PivotTable source. */
export function readPivotSource(
  ctx: Context,
  source: PivotSource
): PivotSourceData | { error: PivotError } {
  const resolved = resolvePivotSource(ctx, source);
  if (!resolved) return { error: "source" };
  const sheet = sheetOf(ctx, resolved.sheetId);
  const data = peek(sheet?.data) as CellMatrix | undefined;
  if (!data) return { error: "source" };
  const { row, column } = resolved.range;
  if (
    row[0] < 0 ||
    column[0] < 0 ||
    row[0] >= data.length ||
    column[0] > column[1] ||
    row[0] > row[1]
  ) {
    return { error: "source" };
  }
  const lastRow = Math.min(row[1], data.length - 1);
  const header = peek(data[row[0]]) ?? [];
  const headers: string[] = resolved.headers ?? [];
  for (let c = column[0]; !resolved.headers && c <= column[1]; c += 1) {
    const text = cellText(peek(header[c])).trim();
    if (!text) return { error: "headers" };
    headers.push(text);
  }
  // duplicates get a number, as in Excel ("Sales2")
  const names = uniqueColumnNames(headers);
  const records: (Cell | null)[][] = [];
  let filled = 0;
  for (let r = row[0] + (resolved.headers ? 0 : 1); r <= lastRow; r += 1) {
    const src = peek(data[r]) ?? [];
    const rec: (Cell | null)[] = [];
    let any = false;
    for (let c = column[0]; c <= column[1]; c += 1) {
      const cell = peek(src[c]) ?? null;
      rec.push(cell);
      if (!isBlankCell(cell)) any = true;
    }
    records.push(rec);
    if (any) filled = records.length;
  }
  // the empty rows under the data, like those of whole columns, count as one
  // record ("(blank)")
  if (records.length > filled || row[1] > lastRow) {
    records.length = filled;
    if (filled) records.push(headers.map(() => null));
  }
  const fields = names.map((name, index) => {
    let isDate = true;
    let isNumeric = true;
    let seen = false;
    records.forEach((rec) => {
      const cell = rec[index];
      if (isBlankCell(cell)) return;
      seen = true;
      if (typeof cell!.v !== "number") isNumeric = false;
      if (!isDateCell(cell)) isDate = false;
    });
    return {
      name,
      index,
      isDate: seen && isDate,
      isNumeric: seen && isNumeric,
    };
  });
  return {
    sheetId: resolved.sheetId,
    range: resolved.range,
    fields,
    records,
  };
}

/* ------------------------------------------------------------------------ */
/* Items                                                                    */
/* ------------------------------------------------------------------------ */

type Item = {
  key: string;
  label: string;
  /** 0 numbers, 1 text, 2 logicals, 3 errors, 4 blanks */
  rank: number;
  sort: number | string;
  /** The value GETPIVOTDATA and the xlsx cache use. */
  raw: string | number | boolean | null;
  /** A number or logical value is one in the report, too. */
  value?: { v: number | boolean; fa?: string };
};

const BLANK_KEY = "blank";

/** The key identifying an item of a field ("n:5", "s:east", ...). */
export function pivotItemKey(v: unknown): string {
  if (v == null || v === "") return BLANK_KEY;
  if (typeof v === "number") return `n:${v}`;
  if (typeof v === "boolean") return `b:${v ? 1 : 0}`;
  return `s:${String(v).toLowerCase()}`;
}

function itemOfCell(cell: Cell | null | undefined, t: PivotLocale): Item {
  const v = cell?.v;
  if (v == null || v === "") {
    return { key: BLANK_KEY, label: t.blank, rank: 4, sort: 0, raw: null };
  }
  if (typeof v === "number") {
    let label = cell?.m != null ? String(cell.m) : "";
    if (!label) {
      label = cell?.ct?.fa ? String(formatWithCode(cell.ct.fa, v)) : String(v);
    }
    return {
      key: pivotItemKey(v),
      label,
      rank: 0,
      sort: v,
      raw: v,
      value: { v, fa: cell?.ct?.fa },
    };
  }
  if (typeof v === "boolean") {
    return {
      key: pivotItemKey(v),
      label: v ? "TRUE" : "FALSE",
      rank: 2,
      sort: v ? 1 : 0,
      raw: v,
      value: { v },
    };
  }
  const s = String(v);
  if (valueIsError(s)) {
    return { key: pivotItemKey(s), label: s, rank: 3, sort: s, raw: s };
  }
  return {
    key: pivotItemKey(s),
    label: s,
    rank: 1,
    sort: s,
    raw: s,
  };
}

/** The resolved groups of a level: its bounds and the size of a group. */
export type PivotLevelRange = {
  start: number;
  end: number;
  by: number;
  /** Only whole numbers: groups are labelled 1-5, 6-10, not 1-6, 6-11. */
  integers?: boolean;
};

const dateText = (serial: number, t: PivotLocale) =>
  String(formatWithCode(t.shortDate, serial));

/** The item of the values before the first or after the last group. */
function outsideItem(
  side: "before" | "after",
  bound: string
): Pick<Item, "key" | "label" | "rank" | "sort" | "raw"> {
  const label = `${side === "before" ? "<" : ">"}${bound}`;
  return {
    key: side,
    label,
    rank: 0,
    sort: side === "before" ? -Infinity : Infinity,
    raw: label,
  };
}

/** Number of groups of `by` between the bounds. */
export function pivotGroupCount({ start, end, by, integers }: PivotLevelRange) {
  const n = Number(((end - start) / by).toPrecision(12));
  // without whole numbers the end belongs to the last group
  return Math.max(1, integers ? Math.floor(n) + 1 : Math.ceil(n));
}

const roundNumber = (n: number) => Number(n.toPrecision(12));

/** Start of the `i`th number group and its label ("1-5"). */
export function pivotNumberGroup(range: PivotLevelRange, i: number) {
  const from = roundNumber(range.start + i * range.by);
  const to = roundNumber(from + range.by - (range.integers ? 1 : 0));
  return { from, label: `${from}-${to}` };
}

function numberGroupItem(
  cell: Cell | null | undefined,
  range: PivotLevelRange,
  t: PivotLocale
): Item {
  const v = cell?.v;
  if (typeof v !== "number") return itemOfCell(cell, t);
  if (v < range.start) return outsideItem("before", String(range.start));
  const count = pivotGroupCount(range);
  const last = roundNumber(range.start + count * range.by);
  if (range.integers ? v >= last : v > range.end) {
    return outsideItem("after", String(last));
  }
  const i = Math.min(
    count - 1,
    Math.floor(roundNumber((v - range.start) / range.by))
  );
  const { from, label } = pivotNumberGroup(range, i);
  return { key: `g:${from}`, label, rank: 0, sort: from, raw: label };
}

function dateGroupItem(
  cell: Cell | null | undefined,
  group: PivotDateGroup,
  t: PivotLocale,
  range?: PivotLevelRange
): Item {
  const v = cell?.v;
  if (typeof v !== "number") return itemOfCell(cell, t);
  if (range && v < range.start) {
    return outsideItem("before", dateText(range.start, t));
  }
  if (range && v > range.end) {
    return outsideItem("after", dateText(range.end, t));
  }
  // the time counts to the second
  const seconds = Math.round((v - Math.floor(v)) * 86400);
  const {
    y: year,
    m,
    d: day,
  } = serialToDateParts(Math.floor(v) + (seconds === 86400 ? 1 : 0));
  const month = m + 1;
  const time = (key: string, n: number, label: string): Item => ({
    key: `${key}:${n}`,
    label,
    rank: 0,
    sort: n,
    raw: label,
  });
  switch (group) {
    case "hours": {
      const h = Math.floor(seconds / 3600) % 24;
      return time("h", h, String(formatWithCode(t.hourFormat, h / 24)));
    }
    case "minutes": {
      const n = Math.floor(seconds / 60) % 60;
      return time("min", n, `:${String(n).padStart(2, "0")}`);
    }
    case "seconds": {
      const n = seconds % 60;
      return time("sec", n, `:${String(n).padStart(2, "0")}`);
    }
    case "years":
      return {
        key: `y:${year}`,
        label: String(year),
        rank: 0,
        sort: year,
        raw: year,
      };
    case "quarters": {
      const q = Math.ceil(month / 3);
      const label = pivotText(t.quarter, { n: q });
      return { key: `q:${q}`, label, rank: 0, sort: q, raw: label };
    }
    case "months": {
      const label = t.months[month - 1];
      return { key: `m:${month}`, label, rank: 0, sort: month, raw: label };
    }
    default: {
      if (range && range.by > 1) {
        const first = Math.floor(range.start);
        const from =
          first + Math.floor((Math.floor(v) - first) / range.by) * range.by;
        const label = `${dateText(from, t)} - ${dateText(
          from + range.by - 1,
          t
        )}`;
        return { key: `r:${from}`, label, rank: 0, sort: from, raw: label };
      }
      const label = `${day}-${t.months[month - 1]}`;
      return {
        key: `d:${month * 100 + day}`,
        label,
        rank: 0,
        sort: month * 100 + day,
        raw: label,
      };
    }
  }
}

function compareItems(a: Item, b: Item) {
  if (a.rank !== b.rank) return a.rank - b.rank;
  if (typeof a.sort === "string" && typeof b.sort === "string") {
    return compareTexts(a.sort, b.sort);
  }
  if (a.sort < b.sort) return -1;
  if (a.sort > b.sort) return 1;
  return 0;
}

/**
 * The order of a field's items: like Excel, items of a custom list (months,
 * weekdays, ...) come in the order of the list, before the other texts.
 */
function itemOrder(items: Item[], lang: string | null | undefined) {
  const list = customListOf(
    items.filter((i) => i.rank === 1).map((i) => String(i.raw)),
    lang
  );
  if (!list) return compareItems;
  const at = (i: Item) =>
    (i.rank === 1 ? list.get(String(i.raw).toLowerCase()) : undefined) ??
    Infinity;
  return (a: Item, b: Item) => {
    if (a.rank === 1 && b.rank === 1 && at(a) !== at(b)) return at(a) - at(b);
    return compareItems(a, b);
  };
}

/** Sorts entries by their items: by label, in source or in hand order. */
function sortItems<T>(
  list: T[],
  itemOf: (x: T) => Item,
  settings: PivotFieldSettings | null,
  lang: string | null | undefined
): T[] {
  const order = itemOrder(list.map(itemOf), lang);
  const { sort, itemOrder: byHand } = settings ?? {};
  if (sort === "none") return list;
  if (!sort && byHand) {
    // new items come last
    const at = new Map(byHand.map((key, i) => [key, i]));
    const place = (x: T) => at.get(itemOf(x).key) ?? byHand.length;
    return list.sort(
      (a, b) => place(a) - place(b) || order(itemOf(a), itemOf(b))
    );
  }
  list.sort((a, b) => order(itemOf(a), itemOf(b)));
  return sort === "desc" ? list.reverse() : list;
}

/* ------------------------------------------------------------------------ */
/* Levels (fields on an axis)                                               */
/* ------------------------------------------------------------------------ */

export type PivotLevel = {
  /** Axis entry: a field name or `Field|years`. */
  id: string;
  /** Source field index. */
  field: number;
  group?: PivotDateGroup;
  /** Bounds of date groups, or the number groups. */
  range?: PivotLevelRange;
  /** Item key -> the group made by hand the item is in. */
  groups?: Map<string, Item>;
  itemCaptions?: Record<string, string>;
  /** Caption: the field name or "Years (Date)". */
  name: string;
};

/** The bounds number and date groups have for the records of a source. */
function levelRange(
  settings: PivotFieldSettings,
  group: PivotDateGroup | undefined,
  field: number,
  records: (Cell | null)[][] | undefined
): PivotLevelRange | undefined {
  const { groupRange } = settings;
  if (!groupRange) return undefined;
  let min = Infinity;
  let max = -Infinity;
  let integers = true;
  records?.forEach((rec) => {
    const v = rec[field]?.v;
    if (typeof v !== "number") return;
    if (v < min) min = v;
    if (v > max) max = v;
    if (!Number.isInteger(v)) integers = false;
  });
  if (min > max) {
    min = 0;
    max = 0;
  }
  const by = groupRange.by && groupRange.by > 0 ? groupRange.by : 1;
  if (group) {
    return {
      start: groupRange.start ?? Math.floor(min),
      end: groupRange.end ?? Math.floor(max) + 1,
      by: Math.max(1, Math.trunc(by)),
    };
  }
  const start = groupRange.start ?? min;
  return {
    start,
    end: Math.max(start, groupRange.end ?? max),
    by,
    integers: integers && Number.isInteger(start) && Number.isInteger(by),
  };
}

function handGroups(settings: PivotFieldSettings, name: string) {
  const list = settings.itemGroups?.find(
    (g) => g.name.toUpperCase() === name.toUpperCase()
  );
  if (!list) return undefined;
  const map = new Map<string, Item>();
  list.groups.forEach((g) => {
    const item: Item = {
      key: pivotItemKey(g.name),
      label: g.name,
      rank: 1,
      sort: g.name,
      raw: g.name,
    };
    g.items.forEach((key) => map.set(key, item));
  });
  return map;
}

function splitLevelId(id: string): [string, PivotDateGroup | undefined] {
  const bar = id.lastIndexOf("|");
  if (bar > 0) {
    const g = id.slice(bar + 1) as PivotDateGroup;
    if (PIVOT_DATE_GROUPS.includes(g)) return [id.slice(0, bar), g];
  }
  return [id, undefined];
}

function fieldIndexOf(fields: PivotSourceField[], name: string) {
  const upper = name.toUpperCase();
  return fields.findIndex((f) => f.name.toUpperCase() === upper);
}

function settingsOf(pivot: PivotTable, id: string): PivotFieldSettings {
  return pivot.fields?.[id] ?? {};
}

function finestGroup(groups: PivotDateGroup[] | undefined) {
  if (!groups?.length) return undefined;
  return _.maxBy(groups, (g) => PIVOT_DATE_GROUPS.indexOf(g));
}

/**
 * Resolves an axis entry into a level, or null for unknown fields. Groups
 * without bounds of their own take them from `records`.
 */
export function resolvePivotLevel(
  pivot: PivotTable,
  fields: PivotSourceField[],
  id: string,
  t: PivotLocale,
  records?: (Cell | null)[][]
): PivotLevel | null {
  const { caption, itemCaptions } = settingsOf(pivot, id);
  const whole = fieldIndexOf(fields, id);
  const [fieldName, group] = splitLevelId(id);
  const field = whole >= 0 ? whole : fieldIndexOf(fields, fieldName);
  if (field >= 0) {
    const { name } = fields[field];
    const settings = settingsOf(pivot, whole >= 0 ? id : fieldName);
    const own = whole < 0 && group ? group : finestGroup(settings.dateGroups);
    return {
      id,
      field,
      group: own,
      range: levelRange(settings, own, field, records),
      itemCaptions,
      name:
        caption ||
        (whole < 0 && group
          ? pivotText(t.dateGroupField, { group: t.dateGroups[group], name })
          : name),
    };
  }
  // a level of groups made by hand
  const bar = id.lastIndexOf("|");
  if (bar <= 0) return null;
  const base = fieldIndexOf(fields, id.slice(0, bar));
  if (base < 0) return null;
  const name = id.slice(bar + 1);
  const groups = handGroups(settingsOf(pivot, id.slice(0, bar)), name);
  if (!groups) return null;
  return { id, field: base, groups, itemCaptions, name: caption || name };
}

function levelItem(
  level: PivotLevel,
  rec: (Cell | null)[],
  t: PivotLocale
): Item {
  const cell = rec[level.field];
  let item: Item;
  if (level.group) item = dateGroupItem(cell, level.group, t, level.range);
  else if (level.range) item = numberGroupItem(cell, level.range, t);
  else {
    item = itemOfCell(cell, t);
    // items in no group stay themselves
    item = level.groups?.get(item.key) ?? item;
  }
  const caption = level.itemCaptions?.[item.key];
  return caption == null ? item : { ...item, label: caption, value: undefined };
}

/** The items a level has for the records, in the order of its settings. */
function itemsOfLevel(
  level: PivotLevel,
  settings: PivotFieldSettings | null,
  records: (Cell | null)[][],
  t: PivotLocale,
  lang: string | null | undefined
) {
  const map = new Map<string, Item>();
  records.forEach((rec) => {
    const item = levelItem(level, rec, t);
    if (!map.has(item.key)) map.set(item.key, item);
  });
  const items = [...map.values()];
  return sortItems(items, (i) => i, settings, lang);
}

/** Item keys of a source field (the filter lists of the Fields pane). */
export function pivotFieldItems(
  ctx: Context,
  pivot: PivotTable,
  id: string
): { key: string; label: string }[] {
  const t = pivotLocale(ctx);
  const src = readPivotSource(ctx, pivot.source);
  if ("error" in src) return [];
  const level = resolvePivotLevel(pivot, src.fields, id, t, src.records);
  if (!level) return [];
  return itemsOfLevel(level, null, src.records, t, ctx.lang).map((i) => ({
    key: i.key,
    label: i.label,
  }));
}

/** Item values in the order a report gives them ("Sort A to Z"). */
export function sortPivotValues<T extends Item["raw"]>(
  values: T[],
  lang?: string | null
): T[] {
  const rank = (v: Item["raw"]) => {
    if (v == null || v === "") return 4;
    if (typeof v === "number") return 0;
    if (typeof v === "boolean") return 2;
    return valueIsError(v) ? 3 : 1;
  };
  const items = values.map((v) => ({
    v,
    item: {
      key: pivotItemKey(v),
      label: String(v),
      rank: rank(v),
      sort: typeof v === "boolean" ? Number(v) : (v ?? 0),
      raw: v,
    } as Item,
  }));
  return sortItems(items, (x) => x.item, null, lang).map((x) => x.v);
}

/** The items of an axis entry in the order they have in the report. */
export function pivotLevelItems(
  ctx: Context,
  pivot: PivotTable,
  source: PivotSourceData,
  level: PivotLevel
): Pick<Item, "key" | "label" | "raw">[] {
  const settings = settingsOf(pivot, level.id);
  return itemsOfLevel(
    level,
    // by value they are in another order under every other item
    settings.sortByValue == null ? settings : null,
    source.records,
    pivotLocale(ctx),
    ctx.lang
  );
}

/* ------------------------------------------------------------------------ */
/* Aggregation                                                              */
/* ------------------------------------------------------------------------ */

type Acc = {
  count: number;
  n: number;
  sum: number;
  product: number;
  min: number;
  max: number;
  mean: number;
  m2: number;
  err?: string;
};

function newAcc(): Acc {
  return {
    count: 0,
    n: 0,
    sum: 0,
    product: 1,
    min: Infinity,
    max: -Infinity,
    mean: 0,
    m2: 0,
  };
}

function addValue(acc: Acc, cell: Cell | null | undefined) {
  const v = cell?.v;
  if (v == null || v === "") return;
  acc.count += 1;
  if (typeof v === "number") {
    acc.n += 1;
    acc.sum += v;
    acc.product *= v;
    if (v < acc.min) acc.min = v;
    if (v > acc.max) acc.max = v;
    const delta = v - acc.mean;
    acc.mean += delta / acc.n;
    acc.m2 += delta * (v - acc.mean);
  } else if (typeof v === "string" && valueIsError(v) && acc.err == null) {
    acc.err = v;
  }
}

/** The aggregate of an accumulator: a number, an error text or null. */
function finishAcc(
  acc: Acc | undefined,
  aggregate: PivotAggregate
): number | string | null {
  if (!acc || acc.count === 0) return null;
  if (aggregate === "count") return acc.count;
  if (aggregate === "countNums") return acc.n;
  if (acc.err) return acc.err;
  const { n } = acc;
  switch (aggregate) {
    case "sum":
      return acc.sum;
    case "average":
      return n ? acc.sum / n : "#DIV/0!";
    case "max":
      return n ? acc.max : 0;
    case "min":
      return n ? acc.min : 0;
    case "product":
      return n ? acc.product : 0;
    case "stdDev":
      return n > 1 ? Math.sqrt(acc.m2 / (n - 1)) : "#DIV/0!";
    case "stdDevp":
      return n > 0 ? Math.sqrt(acc.m2 / n) : "#DIV/0!";
    case "var":
      return n > 1 ? acc.m2 / (n - 1) : "#DIV/0!";
    case "varp":
      return n > 0 ? acc.m2 / n : "#DIV/0!";
    default:
      return null;
  }
}

/* ------------------------------------------------------------------------ */
/* Computation                                                              */
/* ------------------------------------------------------------------------ */

type Node = {
  item: Item;
  key: string;
  children: Map<string, Node>;
  order: number;
};

type Tree = { children: Map<string, Node> };

type Built = {
  rowTree: Tree;
  colTree: Tree;
  /** `${rowPrefix}\u0002${colPrefix}` -> accumulators per value field */
  accs: Map<string, Acc[]>;
};

const SEP = "\u0001";
const AXIS_SEP = "\u0002";

function prefixKeys(keys: string[]) {
  const out = [""];
  let cur = "";
  keys.forEach((k, i) => {
    cur = i === 0 ? k : `${cur}${SEP}${k}`;
    out.push(cur);
  });
  return out;
}

type RecordKeys = { row: Item[]; col: Item[] };

function build(
  records: (Cell | null)[][],
  keys: RecordKeys[],
  values: { field: number; read?: (rec: (Cell | null)[]) => Cell }[]
): Built {
  const rowTree: Tree = { children: new Map() };
  const colTree: Tree = { children: new Map() };
  const accs = new Map<string, Acc[]>();
  let order = 0;
  const insert = (tree: Tree, items: Item[]) => {
    let node: Tree = tree;
    items.forEach((item) => {
      let child = node.children.get(item.key);
      if (!child) {
        child = { item, key: item.key, children: new Map(), order };
        order += 1;
        node.children.set(item.key, child);
      }
      node = child;
    });
  };
  records.forEach((rec, i) => {
    const { row, col } = keys[i];
    insert(rowTree, row);
    insert(colTree, col);
    const rp = prefixKeys(row.map((it) => it.key));
    const cp = prefixKeys(col.map((it) => it.key));
    rp.forEach((a) => {
      cp.forEach((b) => {
        const k = `${a}${AXIS_SEP}${b}`;
        let list = accs.get(k);
        if (!list) {
          list = values.map(() => newAcc());
          accs.set(k, list);
        }
        values.forEach((v, vi) =>
          addValue(list![vi], v.read ? v.read(rec) : rec[v.field])
        );
      });
    });
  });
  return { rowTree, colTree, accs };
}

/** Test of a label filter; texts take the wildcards ? and *, as in Excel. */
function labelTest(f: PivotLabelFilter): (item: Item) => boolean {
  const text = String(f.value ?? "");
  const like = (anchor: "full" | "start" | "end" | "any") => {
    const matcher = createWildcardMatcher(text, anchor);
    return (item: Item) => matcher.test(item.label);
  };
  // numbers and dates compare with the number or date typed
  const compare = (item: Item, typed: string) => {
    if (typeof item.raw === "number") {
      const parsed = parseInput(typed);
      if (parsed.type === "number" || parsed.type === "date") {
        return item.raw - parsed.v;
      }
    }
    return compareTexts(item.label, typed);
  };
  switch (f.op) {
    case "equals":
      return like("full");
    case "notEquals": {
      const same = like("full");
      return (item) => !same(item);
    }
    case "beginsWith":
      return like("start");
    case "notBeginsWith": {
      const begins = like("start");
      return (item) => !begins(item);
    }
    case "endsWith":
      return like("end");
    case "notEndsWith": {
      const ends = like("end");
      return (item) => !ends(item);
    }
    case "contains":
      return like("any");
    case "notContains": {
      const has = like("any");
      return (item) => !has(item);
    }
    case "greaterThan":
      return (item) => compare(item, text) > 0;
    case "greaterOrEqual":
      return (item) => compare(item, text) >= 0;
    case "lessThan":
      return (item) => compare(item, text) < 0;
    case "lessOrEqual":
      return (item) => compare(item, text) <= 0;
    case "between":
    case "notBetween": {
      const to = String(f.value2 ?? "");
      return (item) =>
        (compare(item, text) >= 0 && compare(item, to) <= 0) ===
        (f.op === "between");
    }
    default:
      return () => true;
  }
}

/** The value of field `index` for an item's accumulators. */
function finishValue(
  value: PivotComputed["values"][number],
  accs: Acc[] | undefined,
  aggregate: PivotAggregate = value.aggregate
) {
  if (value.calculate) return value.calculate(accs ?? []);
  return finishAcc(accs?.[value.column], aggregate);
}

function matchesValueFilter(v: number | string | null, f: PivotValueFilter) {
  const x = typeof v === "number" ? v : NaN;
  switch (f.op) {
    case "greaterThan":
      return x > f.value;
    case "greaterOrEqual":
      return x >= f.value;
    case "lessThan":
      return x < f.value;
    case "lessOrEqual":
      return x <= f.value;
    case "equals":
      return x === f.value;
    case "notEquals":
      return x !== f.value;
    case "between":
      return x >= f.value && x <= (f.value2 ?? f.value);
    case "notBetween":
      return x < f.value || x > (f.value2 ?? f.value);
    default:
      return true;
  }
}

/** The items a Top 10 filter keeps; items tied with the last one stay. */
function topItems<T>(items: { n: T; v: number }[], f: PivotValueFilter) {
  const ranked = [...items].sort((a, b) =>
    f.op === "bottom" ? a.v - b.v : b.v - a.v
  );
  let count = Math.min(ranked.length, Math.trunc(f.value));
  if (f.unit === "percent" || f.unit === "sum") {
    // as many items as it takes to reach the sum
    const total = ranked.reduce((sum, x) => sum + x.v, 0);
    const goal = f.unit === "sum" ? f.value : (total * f.value) / 100;
    let sum = 0;
    count = 0;
    while (count < ranked.length && roundNumber(sum) < roundNumber(goal)) {
      sum += ranked[count].v;
      count += 1;
    }
  }
  const last = count > 0 ? ranked[count - 1].v : null;
  return new Set(
    ranked.filter((x, i) => i < count || x.v === last).map((x) => x.n)
  );
}

/** Test of a date filter: the day of the record's date decides. */
function dateTest(f: PivotDateFilter): (cell: Cell | null) => boolean {
  const from = Math.floor(f.value ?? 0);
  const to = Math.floor(f.value2 ?? f.value ?? 0);
  if (f.op === "period") {
    const period = f.period ?? "";
    const q = Number(/^Q([1-4])$/.exec(period)?.[1]);
    const m = Number(/^M(\d{1,2})$/.exec(period)?.[1]);
    const range = datePeriodRange(period as DatePeriod);
    return (cell) => {
      if (typeof cell?.v !== "number") return false;
      const month = serialToDateParts(cell.v).m + 1;
      if (q) return Math.ceil(month / 3) === q;
      if (m) return month === m;
      const day = Math.floor(cell.v);
      return !range || (day >= range[0] && day <= range[1]);
    };
  }
  return (cell) => {
    if (typeof cell?.v !== "number") return false;
    const day = Math.floor(cell.v);
    switch (f.op) {
      case "equals":
        return day === from;
      case "notEquals":
        return day !== from;
      case "before":
        return day < from;
      case "beforeOrEqual":
        return day <= from;
      case "after":
        return day > from;
      case "afterOrEqual":
        return day >= from;
      case "between":
        return day >= from && day <= to;
      default:
        return day < from || day > to;
    }
  };
}

/* ------------------------------------------------------------------------ */
/* Calculated fields                                                        */
/* ------------------------------------------------------------------------ */

/** Formula of a calculated field: texts and, between them, fields. */
type CalcPart = string | { sum: number } | { error: string };

const CALC_TOKEN =
  /"(?:[^"]|"")*"|'(?:[^']|'')+'|[\p{L}_\\][\p{L}\p{N}_.\\]*(?:\s*\()?/gu;

/**
 * Splits the formula of a calculated field at the fields it uses, which
 * count with their sums; calculated fields in it are written out.
 */
function calcParts(
  pivot: PivotTable,
  fields: PivotSourceField[],
  name: string,
  outer: string[] = []
): CalcPart[] {
  const upper = name.toUpperCase();
  const calc = pivot.calculatedFields?.find(
    (f) => f.name.toUpperCase() === upper
  );
  if (!calc || outer.includes(upper)) return [{ error: "#NAME?" }];
  const formula = calc.formula.replace(/^\s*=/, "");
  const parts: CalcPart[] = [];
  let at = 0;
  Array.from(formula.matchAll(CALC_TOKEN)).forEach((m) => {
    const [token] = m;
    if (token.startsWith('"') || token.endsWith("(")) return;
    const field = token.startsWith("'")
      ? token.slice(1, -1).replace(/''/g, "'")
      : token;
    if (/^(true|false)$/i.test(field)) return;
    parts.push(formula.slice(at, m.index));
    at = m.index! + token.length;
    const index = fieldIndexOf(fields, field);
    if (index >= 0) parts.push({ sum: index });
    else {
      parts.push(
        "(",
        ...calcParts(pivot, fields, field, [...outer, upper]),
        ")"
      );
    }
  });
  parts.push(formula.slice(at));
  return parts;
}

type PivotCalc = { parts: CalcPart[]; cols: Map<number, number> };

function calculate(ctx: Context, calc: PivotCalc, accs: Acc[]) {
  let error: string | undefined;
  const text = calc.parts
    .map((part) => {
      if (typeof part === "string") return part;
      if ("error" in part) {
        error ??= part.error;
        return "0";
      }
      // fields without values count as 0, also where there are no records
      const acc = accs[calc.cols.get(part.sum)!];
      error ??= acc?.err;
      return `(${acc?.sum ?? 0})`;
    })
    .join("");
  if (error) return error;
  const parser = ctx.formulaCache?.parser;
  if (!parser) return "#VALUE!";
  try {
    const res = parser.parse(text);
    const v = res.error ?? res.result;
    if (typeof v === "number" || typeof v === "string") return v;
    return typeof v === "boolean" ? Number(v) : "#VALUE!";
  } catch {
    return "#VALUE!";
  }
}

/** The PivotTable without the fields its source no longer has. */
export function usablePivot(
  pivot: PivotTable,
  { fields }: Pick<PivotSourceData, "fields">,
  t: PivotLocale
): PivotTable {
  const has = (id: string) => resolvePivotLevel(pivot, fields, id, t) != null;
  const hasValue = ({ field }: PivotValueField) =>
    has(field) ||
    !!pivot.calculatedFields?.some(
      (f) => f.name.toUpperCase() === field.toUpperCase()
    );
  if (
    [...pivot.rows, ...pivot.columns].every(has) &&
    pivot.filters.every((f) => has(f.field)) &&
    pivot.values.every(hasValue)
  ) {
    return pivot;
  }
  const values = pivot.values.filter(hasValue);
  return {
    ...pivot,
    rows: pivot.rows.filter(has),
    columns: pivot.columns.filter(has),
    filters: pivot.filters.filter((f) => has(f.field)),
    values,
    fields: followValues(pivot.fields, pivot.values, values),
  };
}

export type PivotComputed = {
  source: PivotSourceData;
  rowLevels: PivotLevel[];
  colLevels: PivotLevel[];
  values: (PivotValueField & {
    index: number;
    caption: string;
    /** Its accumulator among those of an item. */
    column: number;
    /** The value of a calculated field. */
    calculate?: (accs: Acc[]) => number | string | null;
  })[];
  /** Records left after filters, with their row / column items. */
  records: (Cell | null)[][];
  keys: RecordKeys[];
  built: Built;
  valuesAxis: "rows" | "columns" | null;
  /** Level -> its items in the order of the source, where they keep it. */
  sourceOrder: Map<string, string[]>;
  /** Language of the custom lists items are ordered by. */
  lang?: string | null;
};

/** The settings of a level, the order of its items among them. */
function orderedSettings(
  comp: PivotComputed,
  pivot: PivotTable,
  id: string
): PivotFieldSettings {
  const settings = settingsOf(pivot, id);
  const itemOrder = comp.sourceOrder.get(id);
  return itemOrder && settings.sortByValue == null
    ? { ...settings, sort: undefined, itemOrder }
    : settings;
}

/** Caption of a value field ("Sum of Sales" or its custom name). */
export function pivotValueCaption(ctx: Context, v: PivotValueField) {
  if (v.name) return v.name;
  const t = pivotLocale(ctx);
  const [name, group] = splitLevelId(v.field);
  return pivotText(t.captions[v.aggregate] ?? t.captions.sum, {
    name: group
      ? pivotText(t.dateGroupField, { group: t.dateGroups[group], name })
      : v.field,
  });
}

function sortedChildren(
  node: Tree,
  settings: PivotFieldSettings,
  total: (n: Node) => number | string | null,
  lang: string | null | undefined
) {
  const list = [...node.children.values()];
  if (settings.sortByValue != null) {
    const order = itemOrder(
      list.map((n) => n.item),
      lang
    );
    // ties are in the order of their labels, downwards as well
    const dir = settings.sort === "desc" ? -1 : 1;
    const num = (n: Node) => {
      const v = total(n);
      return typeof v === "number" ? v : -Infinity;
    };
    return list.sort(
      (a, b) => dir * (num(a) - num(b) || order(a.item, b.item))
    );
  }
  list.sort((a, b) => a.order - b.order);
  return sortItems(list, (n) => n.item, settings, lang);
}

/**
 * Groups and aggregates a PivotTable's source. Filters (report filters,
 * hidden items, label and value filters) are applied; the result's
 * accumulators only contain the visible records.
 */
export function computePivot(
  ctx: Context,
  table: PivotTable
): PivotComputed | { error: PivotError } {
  const t = pivotLocale(ctx);
  const source = readPivotSource(ctx, table.source);
  if ("error" in source) return source;
  const pivot = usablePivot(table, source, t);
  const { fields, records: all } = source;
  const levelsOf = (ids: string[]) =>
    ids
      .map((id) => resolvePivotLevel(pivot, fields, id, t, all))
      .filter((l): l is PivotLevel => l != null);
  const calcs: PivotCalc[] = [];
  const rowLevels = levelsOf(pivot.rows);
  const colLevels = levelsOf(pivot.columns);
  const values = pivot.values
    .map((v, index) => ({
      ...v,
      index,
      caption: pivotValueCaption(ctx, v),
      fieldIndex: fieldIndexOf(fields, v.field),
    }))
    .map((v) => {
      if (
        v.fieldIndex >= 0 ||
        !pivot.calculatedFields?.some(
          (f) => f.name.toUpperCase() === v.field.toUpperCase()
        )
      ) {
        // the groups of a field are counted like its values
        const level =
          v.fieldIndex < 0
            ? resolvePivotLevel(pivot, fields, v.field, t, all)
            : null;
        return level
          ? {
              ...v,
              read: (rec: (Cell | null)[]): Cell => ({
                v: levelItem(level, rec, t).raw ?? undefined,
              }),
            }
          : v;
      }
      const calc: PivotCalc = {
        parts: calcParts(pivot, fields, v.field),
        cols: new Map(),
      };
      calcs.push(calc);
      return {
        ...v,
        calculate: (accs: Acc[]) => calculate(ctx, calc, accs),
      };
    })
    .filter((v) => v.fieldIndex >= 0 || "calculate" in v || "read" in v)
    .map((v, column) => ({ ...v, column }));
  const valueCols: Parameters<typeof build>[2] = values.map((v) => ({
    field: v.fieldIndex,
    read: "read" in v ? v.read : undefined,
  }));
  // the fields calculated ones use are summed up next to the values
  calcs.forEach((calc) =>
    calc.parts.forEach((part) => {
      if (typeof part === "string" || "error" in part) return;
      if (calc.cols.has(part.sum)) return;
      calc.cols.set(part.sum, valueCols.length);
      valueCols.push({ field: part.sum });
    })
  );

  // report filters and hidden items
  const filterChecks = pivot.filters
    .map((f) => {
      const level = resolvePivotLevel(pivot, fields, f.field, t, all);
      if (!level || f.selected == null) return null;
      const set = new Set(f.selected);
      return (rec: (Cell | null)[]) => set.has(levelItem(level, rec, t).key);
    })
    .filter(Boolean) as ((rec: (Cell | null)[]) => boolean)[];
  [...rowLevels, ...colLevels].forEach((l) => {
    const { dateFilter } = settingsOf(pivot, l.id);
    if (!dateFilter) return;
    const passes = dateTest(dateFilter);
    filterChecks.push((rec) => passes(rec[l.field]));
  });
  // slicers filter by fields outside the report as well
  Object.entries(pivot.fields ?? {}).forEach(([id, settings]) => {
    const shown = [...rowLevels, ...colLevels].some((l) => l.id === id);
    if (!settings.sliced || shown) return;
    const level = resolvePivotLevel(pivot, fields, id, t, all);
    if (!level) return;
    const { hiddenItems, dateFilter } = settings;
    if (hiddenItems?.length) {
      const out = new Set(hiddenItems);
      filterChecks.push((rec) => !out.has(levelItem(level, rec, t).key));
    }
    if (dateFilter) {
      const passes = dateTest(dateFilter);
      filterChecks.push((rec) => passes(rec[level.field]));
    }
  });
  const hidden = (levels: PivotLevel[]) =>
    levels.map((l) => {
      const list = settingsOf(pivot, l.id).hiddenItems;
      return list?.length ? new Set(list) : null;
    });
  const rowHidden = hidden(rowLevels);
  const colHidden = hidden(colLevels);

  let records: (Cell | null)[][] = [];
  let keys: RecordKeys[] = [];
  source.records.forEach((rec) => {
    if (!filterChecks.every((f) => f(rec))) return;
    const row = rowLevels.map((l) => levelItem(l, rec, t));
    if (row.some((it, i) => rowHidden[i]?.has(it.key))) return;
    const col = colLevels.map((l) => levelItem(l, rec, t));
    if (col.some((it, i) => colHidden[i]?.has(it.key))) return;
    records.push(rec);
    keys.push({ row, col });
  });

  let built = build(records, keys, valueCols);

  // label and value filters hide items (and their records)
  const excluded = new Set<string>();
  const applyFilters = (
    tree: Tree,
    levels: PivotLevel[],
    axis: "row" | "col"
  ) => {
    const walk = (node: Tree, depth: number, prefix: string[]) => {
      if (depth >= levels.length) return;
      const s = settingsOf(pivot, levels[depth].id);
      const children = [...node.children.values()];
      let visible = children;
      if (s.labelFilter) {
        const passes = labelTest(s.labelFilter);
        visible = visible.filter((n) => passes(n.item));
      }
      const vf = s.valueFilter;
      if (vf && values[vf.valueIndex]) {
        const totalOf = (n: Node) => {
          const p = prefixKeys([...prefix, n.key]).pop()!;
          const k = axis === "row" ? `${p}${AXIS_SEP}` : `${AXIS_SEP}${p}`;
          return finishValue(values[vf.valueIndex], built.accs.get(k));
        };
        if (vf.op === "top" || vf.op === "bottom") {
          const keep = topItems(
            visible.flatMap((n) => {
              const v = totalOf(n);
              return typeof v === "number" ? [{ n, v }] : [];
            }),
            vf
          );
          visible = visible.filter((n) => keep.has(n));
        } else {
          visible = visible.filter((n) => matchesValueFilter(totalOf(n), vf));
        }
      }
      const keep = new Set(visible);
      children.forEach((n) => {
        const path = [...prefix, n.key];
        if (!keep.has(n)) excluded.add(`${axis}:${path.join(SEP)}`);
        else walk(n, depth + 1, path);
      });
    };
    walk(tree, 0, []);
  };
  applyFilters(built.rowTree, rowLevels, "row");
  applyFilters(built.colTree, colLevels, "col");
  if (excluded.size > 0) {
    const isExcluded = (axis: string, items: Item[]) => {
      let cur = "";
      return items.some((it, i) => {
        cur = i === 0 ? it.key : `${cur}${SEP}${it.key}`;
        return excluded.has(`${axis}:${cur}`);
      });
    };
    const nextRecords: (Cell | null)[][] = [];
    const nextKeys: RecordKeys[] = [];
    records.forEach((rec, i) => {
      if (isExcluded("row", keys[i].row) || isExcluded("col", keys[i].col))
        return;
      nextRecords.push(rec);
      nextKeys.push(keys[i]);
    });
    records = nextRecords;
    keys = nextKeys;
    built = build(records, keys, valueCols);
  }

  let valuesAxis: "rows" | "columns" | null = null;
  if (values.length > 1)
    valuesAxis = pivot.options.valuesOnRows ? "rows" : "columns";
  // an item has one place, whatever is above it
  const sourceOrder = new Map(
    [...rowLevels, ...colLevels]
      .filter(({ id }) => settingsOf(pivot, id).sort === "none")
      .map((level) => [
        level.id,
        itemsOfLevel(level, { sort: "none" }, source.records, t, null).map(
          (item) => item.key
        ),
      ])
  );
  return {
    source,
    rowLevels,
    colLevels,
    values,
    sourceOrder,
    records,
    keys,
    built,
    valuesAxis,
    lang: ctx.lang,
  };
}

/* ------------------------------------------------------------------------ */
/* Axis items                                                               */
/* ------------------------------------------------------------------------ */

type AxisEntry = PivotAxisItem & {
  /** Item labels along the path. */
  labels: string[];
  /** The values of the items that are numbers or logical ones. */
  values: Item["value"][];
  /** Item keys along the path, Σ Values included where it comes. */
  path: string[];
};

function aggregateAt(
  comp: PivotComputed,
  rowPath: string[],
  colPath: string[],
  valueIndex: number,
  aggregate?: PivotAggregate
) {
  const rp = rowPath.join(SEP);
  const cp = colPath.join(SEP);
  const v = comp.values[valueIndex];
  if (!v) return null;
  return finishValue(
    v,
    comp.built.accs.get(`${rp}${AXIS_SEP}${cp}`),
    aggregate
  );
}

function emitAxis(
  comp: PivotComputed,
  pivot: PivotTable,
  axis: "row" | "col"
): AxisEntry[] {
  const levels = axis === "row" ? comp.rowLevels : comp.colLevels;
  const tree = axis === "row" ? comp.built.rowTree : comp.built.colTree;
  const withValues = comp.valuesAxis === (axis === "row" ? "rows" : "columns");
  const { layout, subtotals } = pivot.options;
  const tabular = axis === "row" && layout === "tabular";
  const out: AxisEntry[] = [];
  const valueCount = comp.values.length;
  const sortIndex = (st: PivotFieldSettings) =>
    st.sortByValue != null && comp.values[st.sortByValue] ? st.sortByValue : 0;
  // Σ Values is a level as well, the last one unless placed elsewhere
  const sigmaAt = withValues ? sigmaPosition(pivot.options, levels.length) : -1;
  const lastDepth = levels.length - (withValues ? 0 : 1);
  // a value field's own function needs no mark
  const functionsOf = (st: PivotFieldSettings) =>
    st.subtotalFunctions?.length ? st.subtotalFunctions : [undefined];

  const push = (t: PivotAxisItem["t"], at: Place, agg?: PivotAggregate) => {
    const { p, labels, path, values, v } = at;
    out.push({
      t,
      p,
      labels,
      path,
      values,
      ...(v == null ? {} : { v }),
      ...(agg ? { agg } : {}),
    });
  };
  /** One entry, or one for each value when Σ Values comes further in. */
  const pushTotals = (
    t: PivotAxisItem["t"],
    at: Place,
    agg?: PivotAggregate
  ) => {
    if (!withValues || at.v != null) push(t, at, agg);
    else for (let v = 0; v < valueCount; v += 1) push(t, { ...at, v }, agg);
  };

  type Place = {
    node: Tree;
    p: string[];
    labels: string[];
    path: string[];
    values: Item["value"][];
    v?: number;
  };
  const walk = (at: Place, depth: number) => {
    if (depth === sigmaAt) {
      for (let v = 0; v < valueCount; v += 1) {
        const next: Place = {
          ...at,
          v,
          labels: [...at.labels, comp.values[v].caption],
          values: [...at.values, undefined],
          path: [...at.path, `${PIVOT_VALUES_FIELD}${v}`],
        };
        if (depth === lastDepth) push("item", next);
        else {
          if (axis === "row" && !tabular) push("label", next);
          walk(next, depth + 1);
        }
      }
      return;
    }
    const levelAt = withValues && depth > sigmaAt ? depth - 1 : depth;
    const level = levels[levelAt];
    const settings = orderedSettings(comp, pivot, level.id);
    const idx = at.v ?? sortIndex(settings);
    const total = (n: Node) =>
      axis === "row"
        ? aggregateAt(comp, [...at.p, n.key], [], idx)
        : aggregateAt(comp, [], [...at.p, n.key], idx);
    sortedChildren(at.node, settings, total, comp.lang).forEach((n) => {
      const next: Place = {
        ...at,
        node: n,
        p: [...at.p, n.key],
        labels: [...at.labels, n.item.label],
        values: [...at.values, n.item.value],
        path: [...at.path, n.key],
      };
      if (depth === lastDepth) {
        push("item", next);
        return;
      }
      if (
        levelAt < levels.length - 1 &&
        settings.collapsedItems?.includes(n.key)
      ) {
        // only its totals
        if (!withValues || next.v != null) push("item", next);
        else {
          if (axis === "row" && !tabular) push("label", next);
          comp.values.forEach(({ caption }, v) =>
            push("item", {
              ...next,
              v,
              labels: [...next.labels, caption],
              values: [...next.values, undefined],
              path: [...next.path, `${PIVOT_VALUES_FIELD}${v}`],
            })
          );
        }
        return;
      }
      // the innermost field has no subtotals
      const sub =
        levelAt < levels.length - 1 &&
        settings.subtotal !== false &&
        subtotals !== "off";
      const fns = functionsOf(settings);
      const top =
        sub &&
        axis === "row" &&
        !tabular &&
        subtotals === "top" &&
        fns.length === 1 &&
        (!withValues || next.v != null);
      if (axis === "row" && !tabular) {
        push(top ? "item" : "label", next, top ? fns[0] : undefined);
      }
      walk(next, depth + 1);
      if (
        sub &&
        !top &&
        (axis === "col" || tabular || subtotals === "bottom" || fns.length > 1)
      ) {
        fns.forEach((fn) => pushTotals("subtotal", next, fn));
      }
    });
  };

  const root: Place = {
    node: tree,
    p: [],
    labels: [],
    path: [],
    values: [],
  };
  if (levels.length === 0) {
    if (withValues) walk(root, 0);
    else push("item", root);
    return out;
  }
  walk(root, 0);
  const grand =
    axis === "row"
      ? pivot.options.grandTotalRow
      : pivot.options.grandTotalColumn;
  if (grand) pushTotals("grand", root);
  return out;
}

/** The level Σ Values is among the fields of its axis. */
export function sigmaPosition(options: PivotOptions, fields: number) {
  return Math.max(0, Math.min(options.valuesPosition ?? fields, fields));
}

/* ------------------------------------------------------------------------ */
/* Report                                                                   */
/* ------------------------------------------------------------------------ */

export type PivotReportCell = {
  v: string | number | boolean | null;
  /** Number format of the value (value cells). */
  fa?: string;
  bold?: boolean;
  bg?: string;
  /** Indent level (compact layout). */
  indent?: number;
  /** Left-aligned (labels). */
  left?: boolean;
};

export type PivotReport = {
  /** Body cells, starting at the anchor. */
  cells: (PivotReportCell | null)[][];
  /** Report filter rows (field name, selection), placed above the body. */
  filters: [string, string][];
  layout: Omit<PivotLayout, "row" | "col">;
};

function valueFormat(v: PivotValueField) {
  if (v.numberFormat) return v.numberFormat;
  if (v.showAs?.startsWith("percent")) return "0.00%";
  return "General";
}

function showAsValue(
  comp: PivotComputed,
  pivot: PivotTable,
  row: PivotAxisItem,
  col: PivotAxisItem,
  vi: number,
  raw: number | string | null
): number | string | null {
  const v = comp.values[vi];
  const mode = v.showAs ?? "normal";
  if (mode === "runningTotal" || mode === "percentOfRunningTotal") {
    // an item without data has the total reached so far
    if (typeof raw !== "string")
      return alongBaseField(comp, pivot, row, col, vi, raw ?? 0);
  }
  if (mode === "percentOf" && raw == null) {
    return alongBaseField(comp, pivot, row, col, vi, null);
  }
  if (mode === "normal" || raw == null) return raw;
  if (typeof raw !== "number") return raw;
  const ratio = (d: number | string | null) => {
    if (typeof d !== "number") return typeof d === "string" ? d : null;
    return d === 0 ? "#DIV/0!" : raw / d;
  };
  switch (mode) {
    case "percentOfGrandTotal":
      return ratio(aggregateAt(comp, [], [], vi));
    case "percentOfColumnTotal":
      return ratio(aggregateAt(comp, [], col.p, vi));
    case "percentOfRowTotal":
      return ratio(aggregateAt(comp, row.p, [], vi));
    case "percentOfParentRow":
      return ratio(aggregateAt(comp, row.p.slice(0, -1), col.p, vi));
    case "percentOfParentColumn":
      return ratio(aggregateAt(comp, row.p, col.p.slice(0, -1), vi));
    case "index": {
      const parts = [
        aggregateAt(comp, [], [], vi),
        aggregateAt(comp, row.p, [], vi),
        aggregateAt(comp, [], col.p, vi),
      ];
      if (parts.some((x) => typeof x !== "number")) return null;
      const [all, ofRow, ofCol] = parts as number[];
      return ofRow * ofCol === 0 ? "#DIV/0!" : (raw * all) / (ofRow * ofCol);
    }
    default:
      return alongBaseField(comp, pivot, row, col, vi, raw);
  }
}

/** The calculations that go along the items of a row or column field. */
function alongBaseField(
  comp: PivotComputed,
  pivot: PivotTable,
  row: PivotAxisItem,
  col: PivotAxisItem,
  vi: number,
  value: number | null
): number | string | null {
  const raw = value ?? 0;
  const v = comp.values[vi];
  const base = (v.baseField ?? "").toUpperCase();
  const indexIn = (levels: PivotLevel[]) =>
    levels.findIndex((l) => l.id.toUpperCase() === base);
  const rowAt = indexIn(comp.rowLevels);
  const onRow = rowAt >= 0;
  const at = onRow ? rowAt : indexIn(comp.colLevels);
  if (at < 0) return "#N/A";
  const path = onRow ? row.p : col.p;
  // totals of the outer fields have no item of the base field
  if (path.length <= at) return null;
  const valueAt = (p: string[]) =>
    onRow ? aggregateAt(comp, p, col.p, vi) : aggregateAt(comp, row.p, p, vi);
  if (v.showAs === "percentOfParent") {
    const parent = valueAt(path.slice(0, at + 1));
    if (typeof parent !== "number") return parent;
    return parent === 0 ? "#DIV/0!" : raw / parent;
  }
  let node: Tree | undefined = onRow ? comp.built.rowTree : comp.built.colTree;
  for (let i = 0; i < at && node; i += 1) node = node.children.get(path[i]);
  if (!node) return null;
  const settings = orderedSettings(
    comp,
    pivot,
    (onRow ? comp.rowLevels : comp.colLevels)[at].id
  );
  const outer = path.slice(0, at);
  const sortBy =
    settings.sortByValue != null && comp.values[settings.sortByValue]
      ? settings.sortByValue
      : vi;
  const siblings = sortedChildren(
    node,
    settings,
    (n) =>
      onRow
        ? aggregateAt(comp, [...outer, n.key], [], sortBy)
        : aggregateAt(comp, [], [...outer, n.key], sortBy),
    comp.lang
  );
  const cur = siblings.findIndex((n) => n.key === path[at]);
  /** The value next to this one at another item of the base field. */
  const beside = (key: string) =>
    valueAt([...outer, key, ...path.slice(at + 1)]);

  switch (v.showAs) {
    case "runningTotal":
    case "percentOfRunningTotal": {
      let sum = 0;
      for (let i = 0; i <= cur; i += 1) {
        const x = beside(siblings[i].key);
        if (typeof x === "string") return x;
        sum += x ?? 0;
      }
      if (v.showAs === "runningTotal") return sum;
      let total = 0;
      siblings.forEach((n) => {
        const x = beside(n.key);
        if (typeof x === "number") total += x;
      });
      return total === 0 ? "#DIV/0!" : sum / total;
    }
    case "rankAscending":
    case "rankDescending": {
      // equal values share a rank, the next one follows without a gap
      const better = new Set<number>();
      siblings.forEach((n) => {
        const x = beside(n.key);
        if (typeof x !== "number") return;
        if (v.showAs === "rankAscending" ? x < raw : x > raw) better.add(x);
      });
      return better.size + 1;
    }
    default: {
      let key: string | undefined;
      const item = v.baseItem ?? "(previous)";
      if (item === "(previous)" || item === "(next)") {
        const j = cur + (item === "(previous)" ? -1 : 1);
        if (j < 0 || j >= siblings.length) return null;
        ({ key } = siblings[j]);
      } else {
        key = siblings.find(
          (n) =>
            n.item.label.toLowerCase() === item.toLowerCase() ||
            String(n.item.raw).toLowerCase() === item.toLowerCase()
        )?.key;
        if (!key) return "#N/A";
      }
      const share = v.showAs === "percentOf";
      if (key === path[at]) return share && value != null ? 1 : null;
      // Excel: no value has no share, and of no value there is none
      if (share && value == null) return "#NULL!";
      const other = beside(key);
      if (other == null) return null;
      if (typeof other !== "number") return other;
      if (v.showAs === "difference") return raw - other;
      if (other === 0) return "#DIV/0!";
      return share ? raw / other : (raw - other) / other;
    }
  }
}

/** Lays out a computed PivotTable (without writing it). */
export function buildPivotReport(
  ctx: Context,
  table: PivotTable,
  comp: PivotComputed
): PivotReport {
  const t = pivotLocale(ctx);
  const pivot = usablePivot(table, comp.source, t);
  const { layout: layoutMode, emptyText, errorText } = pivot.options;
  const compact = layoutMode === "compact";
  const rowItems = emitAxis(comp, pivot, "row");
  const colItems = emitAxis(comp, pivot, "col");
  const V = comp.values.length;
  const rowAxisLevels =
    comp.rowLevels.length + (comp.valuesAxis === "rows" ? 1 : 0);
  const colAxisLevels =
    comp.colLevels.length + (comp.valuesAxis === "columns" ? 1 : 0);
  // Σ Values alone on the columns needs no extra header rows
  const hasColAxis = comp.colLevels.length > 0;
  const hasRowAxis = rowAxisLevels > 0;
  if (!hasRowAxis && !hasColAxis && V === 0) {
    // an empty PivotTable: Excel's placeholder area
    const cells: (PivotReportCell | null)[][] = _.times(18, () =>
      _.times(3, () => ({ v: null, bg: PIVOT_PLACEHOLDER_BG }))
    );
    cells[0][0] = {
      v: pivot.name,
      bold: true,
      bg: PIVOT_PLACEHOLDER_BG,
      left: true,
    };
    cells[2][0] = { v: t.placeholder, bg: PIVOT_PLACEHOLDER_BG, left: true };
    return {
      cells,
      filters: [],
      layout: {
        headerRows: 0,
        labelCols: 0,
        rowLevels: [],
        colLevels: [],
        rowItems: [],
        colItems: [],
        labels: {},
      },
    };
  }
  let labelCols = compact ? 1 : Math.max(1, rowAxisLevels);
  if (!hasRowAxis && !hasColAxis) labelCols = 0;
  // the values have a row of their own above their names
  const classic = !!pivot.options.classic && !compact && !hasColAxis;
  const valuesRow =
    comp.valuesAxis === "columns" &&
    !hasColAxis &&
    (classic || !!pivot.options.valuesRow);
  const classicTotal = classic && V === 1 && hasRowAxis;
  const headerRows = hasColAxis
    ? 1 + colAxisLevels
    : 1 + Number(valuesRow || classicTotal);
  const dataCols = V === 0 && !hasColAxis ? 0 : colItems.length;
  const width = Math.max(1, labelCols + dataCols);
  const height = headerRows + (V === 0 && !hasRowAxis ? 0 : rowItems.length);
  const cells: (PivotReportCell | null)[][] = _.times(height, () =>
    _.times(width, () => null)
  );
  const put = (r: number, c: number, cell: PivotReportCell) => {
    if (r < height && c < width) cells[r][c] = { ...cells[r][c], ...cell };
  };
  const valuesName = pivot.options.valuesCaption || t.values;
  // the report can do without the names of its fields
  const named = pivot.options.fieldHeaders !== false;
  const levelNames = (levels: PivotLevel[], withValues: boolean) => {
    if (!named) return [];
    const names = levels.map((l) => l.name);
    if (withValues) {
      names.splice(sigmaPosition(pivot.options, names.length), 0, valuesName);
    }
    return names;
  };
  const rowLevelNames = levelNames(comp.rowLevels, comp.valuesAxis === "rows");
  const colLevelNames = levelNames(
    comp.colLevels,
    comp.valuesAxis === "columns"
  );
  const rowCaption = named ? (pivot.rowHeaderCaption ?? t.rowLabels) : null;
  const colCaption = named ? (pivot.colHeaderCaption ?? t.columnLabels) : null;
  const single = V === 1 ? comp.values[0].caption : "";
  const fill = headerFill(pivot);
  const grandLabel = (item: AxisEntry) => {
    if (item.v == null) return pivot.options.grandTotalCaption || t.grandTotal;
    return pivotText(t.totalOf, { name: comp.values[item.v].caption });
  };
  /** What the label of an item is in its cell. */
  const labelCell = (item: AxisEntry, l: number): PivotReportCell =>
    item.values[l] ?? { v: item.labels[l] ?? null };
  /** "East Total", "East Average", "East Sum of Sales". */
  const subtotalLabel = (item: AxisEntry, axis: "row" | "col") => {
    const name = [
      ...(item.agg
        ? [t.aggregates[item.agg === "countNums" ? "count" : item.agg]]
        : []),
      ...(item.v != null && item.path.length === item.p.length
        ? [comp.values[item.v].caption]
        : []),
    ].join(" ");
    const of = item.labels[item.labels.length - 1];
    if (!name) {
      // "? Sum": the item is where the question mark is
      const levels = axis === "row" ? comp.rowLevels : comp.colLevels;
      const own = settingsOf(
        pivot,
        levels[item.p.length - 1].id
      ).subtotalCaption;
      if (own) return own.replace("?", () => of);
    }
    return name
      ? pivotText(t.itemValueTotal, { item: of, name })
      : pivotText(t.itemTotal, { item: of });
  };

  // header rows
  for (let c = 0; c < width; c += 1) {
    for (let r = 0; r < headerRows; r += 1)
      put(r, c, { v: null, bold: true, bg: fill });
  }
  if (hasColAxis) {
    // without row fields the name of the value is next to its row
    if (hasRowAxis) put(0, 0, { v: single || null, bold: true, left: true });
    if (compact) {
      put(0, labelCols, { v: colCaption, left: true });
    } else {
      colLevelNames.forEach((name, i) =>
        put(0, labelCols + i, { v: name, left: true })
      );
    }
    const lastHeader = headerRows - 1;
    if (hasRowAxis) {
      if (compact) put(lastHeader, 0, { v: rowCaption, left: true });
      else
        rowLevelNames.forEach((name, i) =>
          put(lastHeader, i, { v: name, left: true })
        );
    }
    // column item labels
    colItems.forEach((item, j) => {
      const c = labelCols + j;
      const prev = colItems[j - 1];
      if (item.t === "grand") {
        put(1, c, { v: grandLabel(item), left: true });
        return;
      }
      if (item.t === "subtotal") {
        put(item.path.length, c, {
          v: subtotalLabel(item, "col"),
          left: true,
        });
        return;
      }
      for (let l = 0; l < item.labels.length; l += 1) {
        // an item's label shows on the first column of its group
        const show =
          !prev ||
          !_.isEqual(prev.path.slice(0, l + 1), item.path.slice(0, l + 1));
        if (show) put(1 + l, c, { ...labelCell(item, l), left: true });
      }
    });
  } else {
    // row captions + value captions
    const last = headerRows - 1;
    if (hasRowAxis) {
      if (compact) put(last, 0, { v: rowCaption, left: true });
      else
        rowLevelNames.forEach((name, i) =>
          put(last, i, { v: name, left: true })
        );
    }
    if (valuesRow) put(0, labelCols, { v: valuesName, left: true });
    if (classicTotal) put(0, 0, { v: single, left: true });
    if (V > 0 && comp.valuesAxis !== "rows") {
      colItems.forEach((item, j) => {
        const vi = item.v ?? 0;
        put(last, labelCols + j, {
          v: classicTotal ? t.total : (comp.values[vi]?.caption ?? null),
          left: false,
        });
      });
    }
  }

  // rows
  let prevLabels: string[] = [];
  rowItems.forEach((item, i) => {
    const r = headerRows + i;
    const isTotal = item.t === "grand";
    const bold = item.t !== "item" || item.p.length < comp.rowLevels.length;
    if (!hasRowAxis) {
      if (labelCols > 0)
        put(r, 0, { v: single || null, left: true, bold: false });
    } else if (item.t === "grand") {
      put(r, 0, { v: grandLabel(item), left: true, bold: true });
    } else if (item.t === "subtotal") {
      const d = item.path.length - 1;
      put(r, compact ? 0 : d, {
        v: subtotalLabel(item, "row"),
        left: true,
        bold: true,
        indent: compact ? d : undefined,
      });
    } else {
      const depth = item.labels.length;
      const deepest = depth - 1;
      if (compact || layoutMode === "outline") {
        const col = compact ? 0 : deepest;
        put(r, col, {
          ...labelCell(item, deepest),
          left: true,
          bold: item.t === "label" || depth < rowAxisLevels,
          indent: compact ? deepest : undefined,
        });
        if (!compact && pivot.options.repeatLabels) {
          for (let l = 0; l < deepest; l += 1)
            put(r, l, { ...labelCell(item, l), left: true });
        }
      } else {
        // tabular: ancestors' labels on the first row of their group
        for (let l = 0; l < depth; l += 1) {
          const changed =
            pivot.options.repeatLabels ||
            !_.isEqual(
              prevLabels.slice(0, l + 1),
              item.labels.slice(0, l + 1)
            ) ||
            l === deepest;
          if (changed)
            put(r, l, {
              ...labelCell(item, l),
              left: true,
              bold: l < deepest,
            });
        }
      }
      prevLabels = item.labels;
    }
    // values
    if (item.t === "label") {
      for (let c = labelCols; c < width; c += 1)
        put(r, c, { v: null, bold: true });
      return;
    }
    colItems.forEach((col, j) => {
      const vi = item.v ?? col.v ?? 0;
      if (!comp.values[vi]) return;
      const raw = aggregateAt(comp, item.p, col.p, vi, item.agg ?? col.agg);
      let shown = showAsValue(comp, pivot, item, col, vi, raw);
      if (shown == null) shown = emptyText || null;
      else if (typeof shown === "string") shown = errorText ?? shown;
      put(r, labelCols + j, {
        v: shown,
        fa: valueFormat(comp.values[vi]),
        bold: bold || col.t === "subtotal",
      });
    });
    if (isTotal) {
      for (let c = 0; c < width; c += 1)
        put(r, c, {
          v: cells[r][c]?.v ?? null,
          bg: fill,
          bold: true,
        });
    }
  });

  // report filters
  const filters: [string, string][] = pivot.filters.map((f) => {
    const level = resolvePivotLevel(
      pivot,
      comp.source.fields,
      f.field,
      t,
      comp.source.records
    );
    const name = level?.name ?? f.field;
    if (f.selected == null) return [name, t.all];
    if (f.selected.length === 1 && level) {
      const rec = comp.source.records.find(
        (x) => levelItem(level, x, t).key === f.selected![0]
      );
      return [name, rec ? levelItem(level, rec, t).label : t.all];
    }
    return [name, t.multipleItems];
  });

  const labels: Record<string, Record<string, string>> = {};
  const collect = (items: AxisEntry[], prefix: string) => {
    items.forEach((it) => {
      const shown = it.labels.filter(
        (_label, l) => !it.path[l].startsWith(PIVOT_VALUES_FIELD)
      );
      it.p.forEach((k, l) => {
        const key = `${prefix}${l}`;
        labels[key] ??= {};
        labels[key][k] = shown[l];
      });
    });
  };
  collect(rowItems, "r");
  collect(colItems, "c");
  const strip = (items: AxisEntry[]): PivotAxisItem[] =>
    items.map(
      ({ labels: _labels, path: _path, values: _values, ...item }) => item
    );
  return {
    cells,
    filters,
    layout: {
      headerRows,
      labelCols,
      rowLevels: comp.rowLevels.map((l) => l.id),
      colLevels: comp.colLevels.map((l) => l.id),
      rowItems: strip(rowItems),
      colItems: V === 0 && !hasColAxis ? [] : strip(colItems),
      labels,
    },
  };
}

/* ------------------------------------------------------------------------ */
/* Writing the report                                                       */
/* ------------------------------------------------------------------------ */

const PIVOT_STYLE_KEYS = ["bl", "bg", "ind", "ht"] as const;

/** Removes a report's content from a cell (user formatting may stay). */
function clearPivotCell(cell: Cell | null | undefined, preserve: boolean) {
  if (!cell || !preserve) return null;
  const next: Cell = { ...cell };
  delete next.v;
  delete next.m;
  delete next.f;
  const marks = cell.pvs ?? {};
  PIVOT_STYLE_KEYS.forEach((k) => {
    if (k in marks && (next as any)[k] === marks[k]) delete (next as any)[k];
  });
  if (cell.ct) {
    const userFa = marks.fa !== undefined && cell.ct.fa !== marks.fa;
    if (userFa) next.ct = { fa: cell.ct.fa, t: "n" };
    else delete next.ct;
  }
  delete next.pvs;
  return Object.keys(next).length ? next : null;
}

function writePivotCell(
  base: Cell | null,
  rc: PivotReportCell | null
): Cell | null {
  if (!rc && !base) return null;
  const cell: Cell = { ...(base ?? {}) };
  const marks: Record<string, any> = {};
  const style = (key: string, value: any) => {
    if (value == null) return;
    if (key in cell) return; // user formatting wins (preserve formatting)
    (cell as any)[key] = value;
    marks[key] = value;
  };
  if (rc) {
    if (rc.bold) style("bl", 1);
    if (rc.bg) style("bg", rc.bg);
    if (rc.indent) {
      style("ind", rc.indent);
    }
    if (rc.left || rc.indent) style("ht", 1);
    const { v } = rc;
    if (v != null && v !== "") {
      if (typeof v === "number") {
        const userFa = base?.ct?.fa;
        const fa = userFa || rc.fa || "General";
        if (!userFa) marks.fa = fa;
        cell.ct = { fa, t: "n" };
        cell.v = v;
        cell.m = String(formatWithCode(fa, v));
      } else if (typeof v === "boolean") {
        cell.v = v;
        cell.m = v ? "TRUE" : "FALSE";
        cell.ct = { fa: "General", t: "b" };
        marks.fa = "General";
      } else {
        cell.v = v;
        cell.m = v;
        cell.ct = { fa: base?.ct?.fa || "General", t: "g" };
        if (!base?.ct?.fa) marks.fa = "General";
      }
    }
  }
  if (Object.keys(marks).length) cell.pvs = marks;
  return Object.keys(cell).length ? cell : null;
}

function ensureSize(sheet: Sheet, rows: number, cols: number) {
  const data = sheet.data!;
  const curCols = data[0]?.length ?? 0;
  if (cols > curCols) {
    data.forEach((row) => {
      for (let c = row.length; c < cols; c += 1) row.push(null);
    });
  }
  const width = Math.max(cols, curCols);
  for (let r = data.length; r < rows; r += 1)
    data.push(_.times(width, () => null));
  if (sheet.row != null && sheet.row < data.length) sheet.row = data.length;
  if (sheet.column != null && sheet.column < width) sheet.column = width;
}

/** Width and height of the drop-down buttons of a report. */
export const PIVOT_BUTTON = 16;
/** What Excel leaves around the text of a fitted column. */
const FIT_PADDING = 6;
const MAX_COLUMN_WIDTH = 2038;
/** Width of one step of a cell's indent. */
const CELL_INDENT = 9;
type CellIndent = { ind?: number };

/** A cell of a report with a drop-down button (Excel's field buttons). */
export type PivotDropdown = {
  key: string;
  r: number;
  c: number;
  /** "filter": a report filter; "axis": sort / filter a row or column field */
  kind: "filter" | "axis";
  fields: string[];
  filterIndex?: number;
};

/** Where a report has drop-down buttons. */
export function pivotDropdowns(pivot: PivotTable): PivotDropdown[] {
  const { layout, output } = pivot;
  if (!layout || !output) return [];
  const out: PivotDropdown[] = pivot.filters.map((f, i) => ({
    key: `f${i}`,
    r: output.row[0] + i,
    c: layout.col + 1,
    kind: "filter",
    fields: [f.field],
    filterIndex: i,
  }));
  // without the names of the fields there are no buttons on them
  if (pivot.options.fieldHeaders === false) return out;
  const compact = pivot.options.layout === "compact";
  const add = (id: string, levels: string[], r: number, c: number) => {
    if (!levels.length) return;
    if (compact) {
      out.push({ key: `${id}s`, r, c, kind: "axis", fields: levels });
      return;
    }
    levels.forEach((level, i) =>
      out.push({
        key: `${id.charAt(0)}${i}`,
        r,
        c: c + i,
        kind: "axis",
        fields: [level],
      })
    );
  };
  add("row", layout.rowLevels, layout.row + layout.headerRows - 1, layout.col);
  add("col", layout.colLevels, layout.row, layout.col + layout.labelCols);
  return out;
}

/**
 * Fits the columns of a report to its cells and their drop-down buttons;
 * what is above and below the report doesn't count, as in Excel.
 */
function fitReportColumns(
  ctx: Context,
  sheet: Sheet,
  pivot: PivotTable,
  measure: AutofitMeasure | null
) {
  const { output } = pivot;
  if (!output || !measure) return;
  const data = peek(sheet.data!);
  const buttons = new Set(pivotDropdowns(pivot).map(({ r, c }) => `${r}|${c}`));
  const areas = pivotAreas(pivot);
  const config = (sheet.config ??= {});
  const normal = sheet.defaultColWidth || ctx.defaultcollen;
  // most cells of a report look like others
  const widths = new Map<string, number>();
  const widthOf = (cell: Cell, r: number, c: number) => {
    const key = JSON.stringify({ ...cell, v: undefined, pvs: undefined });
    let width = widths.get(key);
    if (width == null) {
      width =
        measure.width(cell, r, c) +
        ((cell as CellIndent).ind ?? 0) * CELL_INDENT;
      widths.set(key, width);
    }
    return width;
  };
  for (let c = output.column[0]; c <= output.column[1]; c += 1) {
    let best = 0;
    for (let r = output.row[0]; r <= output.row[1]; r += 1) {
      const cell = peek(peek(data[r])?.[c]);
      if (cell && !cell.mc && !isBlankCell(cell)) {
        const button = buttons.has(`${r}|${c}`) ? PIVOT_BUTTON + 2 : 0;
        if (inAreas(areas, r, c)) {
          best = Math.max(best, widthOf(cell, r, c) + button);
        }
      }
    }
    if (best > 0 && config.colhidden?.[c] == null) {
      const width = Math.min(MAX_COLUMN_WIDTH, Math.ceil(best + FIT_PADDING));
      if (width !== (config.columnlen?.[c] ?? normal)) {
        (config.columnlen ??= {})[c] = width;
      }
      if (config.customWidth?.[c] != null) delete config.customWidth[c];
    }
  }
  if (sheet.id === ctx.currentSheetId) ctx.config = config;
}

export type RefreshOptions = {
  /** Overwrite non-empty cells in the way (after the user confirmed). */
  force?: boolean;
  /** default true */
  recalculate?: boolean;
  /** false: the columns keep their widths, whatever the report's options say */
  autofit?: boolean;
  /** How texts are measured; on a canvas by default. */
  measure?: AutofitMeasure | null;
};

type RefreshPlan = {
  report: PivotReport;
  anchor: { r: number; c: number };
  span: Span;
  top: number;
};

/**
 * Computes a PivotTable's report and where it goes, checking that it fits
 * (no other report, table, its own source or - without `force` - data in
 * the way). Changes nothing.
 */
function planRefresh(
  ctx: Context,
  sheetId: string,
  pivot: PivotTable,
  force?: boolean
): RefreshPlan | { error: PivotError } {
  const sheet = sheetOf(ctx, sheetId);
  if (!sheet?.data) return { error: "notFound" };
  const comp = computePivot(ctx, pivot);
  if ("error" in comp) return { error: comp.error };
  const report = buildPivotReport(ctx, pivot, comp);
  const filterRows = report.filters.length ? report.filters.length + 1 : 0;
  const anchor = {
    r: Math.max(pivot.anchor.r, filterRows),
    c: pivot.anchor.c,
  };
  const height = report.cells.length;
  const width = report.cells[0]?.length ?? 1;
  const top = anchor.r - filterRows;
  const span: Span = {
    row: [top, anchor.r + Math.max(1, height) - 1],
    column: [
      anchor.c,
      anchor.c + Math.max(width, report.filters.length ? 2 : 1) - 1,
    ],
  };
  if (
    anchor.r < 0 ||
    anchor.c < 0 ||
    span.row[1] >= MAX_ROWS ||
    span.column[1] >= MAX_COLUMNS
  ) {
    return { error: "location" };
  }
  if (
    comp.source.sheetId === sheetId &&
    spansOverlap(comp.source.range, span)
  ) {
    return { error: "location" };
  }
  // other reports and tables
  if (
    getPivotTables(ctx, sheetId).some(
      (p) =>
        p.pivot.id !== pivot.id &&
        p.pivot.output &&
        spansOverlap(p.pivot.output, span)
    )
  ) {
    return { error: "overlapPivot" };
  }
  if (getTables(ctx, sheetId).some((t) => spansOverlap(t.table.range, span))) {
    return { error: "overlapTable" };
  }
  const areas = areasOf(span, anchor.r);
  if (holdReadOnlyCells(ctx, areas, sheetId)) return { error: "location" };
  const data = peek(sheet.data);
  const old = pivotAreas(pivot);
  const inTheWay = ({ row, column }: Span) => {
    for (let r = row[0]; r <= row[1]; r += 1) {
      for (let c = column[0]; c <= column[1]; c += 1) {
        const cell = peek(peek(data[r])?.[c]);
        if (cell && (!isBlankCell(cell) || cell.f) && !inAreas(old, r, c)) {
          return true;
        }
      }
    }
    return false;
  };
  if (!force && areas.some(inTheWay)) return { error: "replaceData" };
  return { report, anchor, span, top };
}

/** Another PivotTable of the sheet has the new name. */
function nameTaken(
  ctx: Context,
  sheetId: string,
  id: string,
  patch: PivotPatch
) {
  const name = patch.name?.toUpperCase();
  return (
    name != null &&
    getPivotTables(ctx, sheetId).some(
      (p) => p.pivot.id !== id && p.pivot.name.toUpperCase() === name
    )
  );
}

/**
 * Whether a change to a PivotTable (or its refresh, without `patch`) can be
 * applied; the error it would give otherwise ("replaceData": ask the user,
 * then apply with `force`).
 */
export function checkPivotUpdate(
  ctx: Context,
  sheetId: string,
  id: string,
  patch?: PivotPatch
): PivotError | null {
  const pivot = findPivotTable(ctx, sheetId, id);
  if (!pivot) return "notFound";
  if (patch && nameTaken(ctx, sheetId, id, patch)) return "duplicateName";
  const next = patch ? applyPatch(pivot, patch) : pivot;
  const plan = planRefresh(ctx, sheetId, next);
  return "error" in plan ? plan.error : null;
}

/** Whether Insert › PivotTable can put an empty PivotTable there. */
export function checkNewPivotTable(
  ctx: Context,
  source: PivotSource,
  options: CreatePivotOptions = {}
): PivotError | null {
  const src = readPivotSource(ctx, source);
  if ("error" in src) return src.error;
  if (options.newSheet !== false) return null;
  const sheetId = options.sheetId ?? ctx.currentSheetId;
  const probe: PivotTable = {
    id: "\u0000probe",
    name: options.name || nextPivotTableName(ctx),
    source,
    anchor: options.anchor ?? { r: 2, c: 0 },
    rows: [],
    columns: [],
    values: [],
    filters: [],
    options: { ...DEFAULT_PIVOT_OPTIONS },
  };
  const plan = planRefresh(ctx, sheetId, probe);
  return "error" in plan ? plan.error : null;
}

/**
 * Recomputes a PivotTable and writes its report. Returns an error code and
 * changes nothing on failure ("replaceData": non-empty cells are in the
 * way; call again with `force` once the user agreed).
 */
export function refreshPivotTable(
  ctx: Context,
  sheetId: string,
  id: string,
  options: RefreshOptions = {}
): { error?: PivotError } {
  const sheet = sheetOf(ctx, sheetId);
  const pivot = sheet?.pivotTables?.find((p) => p.id === id);
  if (!sheet?.data || !pivot) return { error: "notFound" };
  const plan = planRefresh(ctx, sheetId, pivot, options.force);
  if ("error" in plan) return { error: plan.error };
  const { report, anchor, span, top } = plan;
  const { data } = sheet;
  const old = pivotAreas(pivot);
  const preserve = pivot.options.preserveFormatting !== false;
  old.forEach((area) => {
    for (let r = area.row[0]; r <= area.row[1]; r += 1) {
      const row = data[r];
      if (!row) continue;
      for (let c = area.column[0]; c <= area.column[1]; c += 1) {
        if (row[c]) row[c] = clearPivotCell(row[c], preserve);
      }
    }
  });
  ensureSize(sheet, span.row[1] + 1, span.column[1] + 1);
  report.filters.forEach(([name, sel], i) => {
    const r = top + i;
    data[r][anchor.c] = writePivotCell(data[r][anchor.c], {
      v: name,
      left: true,
    });
    data[r][anchor.c + 1] = writePivotCell(data[r][anchor.c + 1], {
      v: sel,
      left: true,
      bold: false,
    });
  });
  report.cells.forEach((row, i) => {
    row.forEach((rc, j) => {
      const r = anchor.r + i;
      const c = anchor.c + j;
      let base: Cell | null = null;
      if (inAreas(old, r, c) || !options.force) base = data[r][c];
      data[r][c] = writePivotCell(base, rc);
    });
  });
  pivot.anchor = anchor;
  pivot.output = span;
  pivot.layout = { ...report.layout, row: anchor.r, col: anchor.c };
  if (options.autofit !== false && pivot.options.autofitColumns !== false) {
    const measure = options.measure ?? canvasAutofitMeasure(ctx);
    fitReportColumns(ctx, sheet, pivot, measure);
  }
  if (options.recalculate !== false) recalculateWorkbook(ctx);
  return {};
}

/** Refreshes every PivotTable (optionally only those reading a sheet). */
export function refreshAllPivotTables(ctx: Context, sourceSheetId?: string) {
  let any = false;
  getPivotTables(ctx).forEach(({ sheetId, pivot }) => {
    if (sourceSheetId != null) {
      const src = resolvePivotSource(ctx, pivot.source);
      if (src?.sheetId !== sourceSheetId) return;
    }
    const res = refreshPivotTable(ctx, sheetId, pivot.id, {
      recalculate: false,
    });
    if (!res.error) any = true;
  });
  if (any) recalculateWorkbook(ctx);
}

/**
 * A fingerprint of a PivotTable's source values (auto refresh compares it
 * with the one of the last refresh).
 */
export function pivotSourceSignature(ctx: Context, pivot: PivotTable) {
  const src = readPivotSource(ctx, pivot.source);
  if ("error" in src) return `error:${src.error}`;
  let h = 0;
  const add = (s: string) => {
    for (let i = 0; i < s.length; i += 1) h = (h * 31 + s.charCodeAt(i)) | 0;
  };
  add(src.fields.map((f) => f.name).join("\u0001"));
  src.records.forEach((rec) => {
    rec.forEach((cell) =>
      add(`${typeof cell?.v}${cell?.v ?? ""}\u0002${cell?.ct?.fa ?? ""}\u0001`)
    );
    add("\u0002");
  });
  return `${src.records.length}:${h}`;
}

/** Removes a PivotTable and clears its report. */
export function deletePivotTable(ctx: Context, sheetId: string, id: string) {
  const sheet = sheetOf(ctx, sheetId);
  const pivot = sheet?.pivotTables?.find((p) => p.id === id);
  if (!sheet?.data || !pivot) return false;
  pivotAreas(pivot).forEach((area) => {
    for (let r = area.row[0]; r <= area.row[1]; r += 1) {
      const row = sheet.data![r];
      if (!row) continue;
      for (let c = area.column[0]; c <= area.column[1]; c += 1) row[c] = null;
    }
  });
  sheet.pivotTables = sheet.pivotTables!.filter((p) => p.id !== id);
  if (!sheet.pivotTables.length) delete sheet.pivotTables;
  recalculateWorkbook(ctx);
  return true;
}

/* ------------------------------------------------------------------------ */
/* Creation and editing                                                     */
/* ------------------------------------------------------------------------ */

/** The source Insert › PivotTable proposes (the table or current region). */
export function suggestPivotSource(ctx: Context): PivotSource | null {
  const sel =
    ctx.luckysheet_select_save?.[ctx.luckysheet_select_save.length - 1];
  if (!sel) return null;
  const r = sel.row_focus ?? sel.row[0];
  const c = sel.column_focus ?? sel.column[0];
  const table = getTables(ctx, ctx.currentSheetId).find((t) =>
    inSpan(t.table.range, r, c)
  );
  if (table) return { table: table.table.name };
  const data = sheetOf(ctx, ctx.currentSheetId)?.data;
  if (!data) return null;
  if (sel.row[0] !== sel.row[1] || sel.column[0] !== sel.column[1]) {
    return {
      sheetId: ctx.currentSheetId,
      range: {
        row: [sel.row[0], sel.row[1]],
        column: [sel.column[0], sel.column[1]],
      },
    };
  }
  // current region (Ctrl+*)
  const filled = (rr: number, cc: number) =>
    !isBlankCell(peek(peek(data[rr])?.[cc]));
  if (!filled(r, c)) return null;
  let r1 = r;
  let r2 = r;
  let c1 = c;
  let c2 = c;
  let grew = true;
  const rows = data.length;
  const cols = data[0]?.length ?? 0;
  const anyIn = (ra: number, rb: number, ca: number, cb: number) => {
    for (let i = ra; i <= rb; i += 1) {
      for (let j = ca; j <= cb; j += 1) if (filled(i, j)) return true;
    }
    return false;
  };
  while (grew) {
    grew = false;
    if (
      r1 > 0 &&
      anyIn(r1 - 1, r1 - 1, Math.max(0, c1 - 1), Math.min(cols - 1, c2 + 1))
    ) {
      r1 -= 1;
      grew = true;
    }
    if (
      r2 < rows - 1 &&
      anyIn(r2 + 1, r2 + 1, Math.max(0, c1 - 1), Math.min(cols - 1, c2 + 1))
    ) {
      r2 += 1;
      grew = true;
    }
    if (
      c1 > 0 &&
      anyIn(Math.max(0, r1 - 1), Math.min(rows - 1, r2 + 1), c1 - 1, c1 - 1)
    ) {
      c1 -= 1;
      grew = true;
    }
    if (
      c2 < cols - 1 &&
      anyIn(Math.max(0, r1 - 1), Math.min(rows - 1, r2 + 1), c2 + 1, c2 + 1)
    ) {
      c2 += 1;
      grew = true;
    }
  }
  return {
    sheetId: ctx.currentSheetId,
    range: { row: [r1, r2], column: [c1, c2] },
  };
}

function addBlankSheet(ctx: Context, id: string, beforeSheetId: string | null) {
  const name = generateRandomSheetName(ctx.luckysheetfile, false, ctx);
  const rows = Math.max(ctx.defaultrowNum || 84, 1);
  const cols = Math.max(ctx.defaultcolumnNum || 60, 1);
  const sheet: Sheet = {
    name,
    id,
    status: 0,
    order: ctx.luckysheetfile.length,
    row: rows,
    column: cols,
    config: {},
    zoomRatio: 1,
    data: _.times(rows, () => _.times(cols, () => null)),
  };
  if (ctx.hooks?.beforeAddSheet?.(sheet) === false) return null;
  ctx.luckysheetfile.push(sheet);
  moveSheet(ctx, id, beforeSheetId);
  return ctx.luckysheetfile[ctx.luckysheetfile.length - 1];
}

/**
 * Insert › PivotTable. Creates an empty PivotTable (rows / columns /
 * values are added in the Fields pane) on a new sheet placed before the
 * current one (anchor A3, as in Excel) or at `anchor` of an existing sheet.
 */
export function createPivotTable(
  ctx: Context,
  source: PivotSource,
  options: CreatePivotOptions = {}
): { pivot?: PivotTable; sheetId?: string; error?: PivotError } {
  if (ctx.allowEdit === false) return { error: "location" };
  const src = readPivotSource(ctx, source);
  if ("error" in src) return { error: src.error };
  const newSheet = options.newSheet !== false;
  let sheetId = options.sheetId ?? ctx.currentSheetId;
  let anchor = options.anchor ?? { r: 2, c: 0 };
  if (newSheet) {
    anchor = { r: 2, c: 0 };
    sheetId = options.newSheetId ?? uuidv4();
    if (!addBlankSheet(ctx, sheetId, ctx.currentSheetId))
      return { error: "location" };
  } else {
    const sheet = sheetOf(ctx, sheetId);
    if (!sheet?.data) return { error: "location" };
    const srcSpan = src.range;
    if (src.sheetId === sheetId && inSpan(srcSpan, anchor.r, anchor.c)) {
      return { error: "location" };
    }
  }
  const sheet = sheetOf(ctx, sheetId)!;
  const pivot: PivotTable = {
    id: uuidv4(),
    name: options.name || nextPivotTableName(ctx),
    source: source.table
      ? { table: source.table }
      : { sheetId: source.sheetId, range: source.range },
    anchor,
    rows: [],
    columns: [],
    values: [],
    filters: [],
    options: { ...DEFAULT_PIVOT_OPTIONS },
  };
  sheet.pivotTables = [...(sheet.pivotTables ?? []), pivot];
  const res = refreshPivotTable(ctx, sheetId, pivot.id, {
    force: options.force,
  });
  if (res.error) {
    sheet.pivotTables = sheet.pivotTables.filter((p) => p.id !== pivot.id);
    if (!sheet.pivotTables.length) delete sheet.pivotTables;
    if (newSheet) {
      ctx.luckysheetfile = ctx.luckysheetfile.filter((s) => s.id !== sheetId);
    }
    return { error: res.error };
  }
  if (newSheet) changeSheet(ctx, sheetId);
  const created = sheet.pivotTables.find((p) => p.id === pivot.id)!;
  const selection = [
    {
      row: [created.anchor.r, created.anchor.r],
      column: [created.anchor.c, created.anchor.c],
      row_focus: created.anchor.r,
      column_focus: created.anchor.c,
    },
  ];
  ctx.luckysheet_select_save = selection;
  // the UI activates a new sheet with the selection it remembers
  if (newSheet) {
    ctx.sheetScrollRecord = {
      ...(ctx.sheetScrollRecord ?? {}),
      [sheetId]: {
        scrollLeft: 0,
        scrollTop: 0,
        luckysheet_select_status: false,
        luckysheet_select_save: _.cloneDeep(selection),
      },
    };
  }
  delete ctx.pivotFieldListHidden;
  return { pivot: created, sheetId };
}

/**
 * Changes a PivotTable and refreshes it. On error (e.g. the report would
 * run into data) nothing changes.
 */
export function updatePivotTable(
  ctx: Context,
  sheetId: string,
  id: string,
  patch: PivotPatch,
  options: RefreshOptions = {}
): { error?: PivotError } {
  const sheet = sheetOf(ctx, sheetId);
  const index = sheet?.pivotTables?.findIndex((p) => p.id === id) ?? -1;
  if (!sheet || index < 0) return { error: "notFound" };
  if (nameTaken(ctx, sheetId, id, patch)) return { error: "duplicateName" };
  const prev = sheet.pivotTables![index];
  const next = applyPatch(prev, patch);
  const list = [...sheet.pivotTables!];
  list[index] = next;
  sheet.pivotTables = list;
  const res = refreshPivotTable(ctx, sheetId, id, options);
  if (res.error) {
    const back = [...sheet.pivotTables];
    back[index] = prev;
    sheet.pivotTables = back;
  }
  return res;
}

/** The change collapsing or expanding an outer item of an axis. */
export function pivotTogglePatch(
  pivot: PivotTable,
  field: string,
  key: string
): PivotPatch {
  const { collapsedItems, ...settings } = settingsOf(pivot, field);
  const collapsed = _.xor(collapsedItems ?? [], [key]);
  return {
    fields: {
      ...pivot.fields,
      [field]: collapsed.length
        ? { ...settings, collapsedItems: collapsed }
        : settings,
    },
  };
}

/** Settings of one field (merged into the existing ones). */
export function updatePivotField(
  ctx: Context,
  sheetId: string,
  id: string,
  fieldId: string,
  patch: Partial<PivotFieldSettings> | null
) {
  const pivot = findPivotTable(ctx, sheetId, id);
  if (!pivot) return { error: "notFound" as PivotError };
  const fields = { ...(pivot.fields ?? {}) };
  if (patch == null) delete fields[fieldId];
  else {
    const merged: PivotFieldSettings = { ...fields[fieldId], ...patch };
    (Object.keys(merged) as (keyof PivotFieldSettings)[]).forEach((k) => {
      if (merged[k] === undefined) delete merged[k];
    });
    fields[fieldId] = merged;
  }
  return updatePivotTable(ctx, sheetId, id, { fields });
}

/**
 * Groups a date field by years / quarters / months / days, like Excel: the
 * field shows the finest group and "Years (Date)" etc. fields are added
 * next to it on its axis. An empty list ungroups.
 */
export function groupPivotDateField(
  ctx: Context,
  sheetId: string,
  id: string,
  field: string,
  groups: PivotDateGroup[]
) {
  const pivot = findPivotTable(ctx, sheetId, id);
  if (!pivot) return { error: "notFound" as PivotError };
  return updatePivotTable(
    ctx,
    sheetId,
    id,
    pivotDateGroupPatch(pivot, field, groups)
  );
}

/** The change of a PivotTable grouping a field by dates or numbers. */
export function pivotDateGroupPatch(
  pivot: PivotTable,
  field: string,
  groups: PivotDateGroup[],
  /** Bounds and size of the groups; without date groups: number groups. */
  range?: PivotGroupRange
): PivotPatch {
  const ordered = PIVOT_DATE_GROUPS.filter((g) => groups.includes(g));
  const finest = ordered[ordered.length - 1];
  const coarser = ordered.slice(0, -1).map((g) => `${field}|${g}`);
  const isGroupLevel = (x: string) =>
    PIVOT_DATE_GROUPS.some((g) => x === `${field}|${g}`);
  const rebuild = (axis: string[]) => {
    const out: string[] = [];
    axis.forEach((x) => {
      if (isGroupLevel(x)) return;
      if (x === field) out.push(...coarser, x);
      else out.push(x);
    });
    return out;
  };
  const fields = { ...(pivot.fields ?? {}) };
  const before = fields[field] ?? {};
  const settings: PivotFieldSettings = { ...before };
  const groupRange = range ?? (finest ? before.groupRange : undefined);
  if (finest) settings.dateGroups = ordered;
  else delete settings.dateGroups;
  if (groupRange) settings.groupRange = groupRange;
  else delete settings.groupRange;
  // the field has other items now
  if (
    !_.isEqual(before.dateGroups ?? [], ordered) ||
    !_.isEqual(before.groupRange, groupRange)
  ) {
    delete settings.hiddenItems;
    delete settings.itemOrder;
    delete settings.itemCaptions;
  }
  fields[field] = settings;
  Object.keys(fields).forEach((k) => {
    if (isGroupLevel(k) && !coarser.includes(k)) delete fields[k];
  });
  return {
    fields,
    rows: rebuild(pivot.rows),
    columns: rebuild(pivot.columns),
    filters: pivot.filters.filter(
      (f) => !isGroupLevel(f.field) || coarser.includes(f.field)
    ),
  };
}

/**
 * The levels the groups of a field add next to it ("Date|years"): the
 * coarser date groups and the groups made by hand, plus those in use.
 */
export function groupLevels(pivot: PivotTable, field: string): string[] {
  const { dateGroups = [], itemGroups = [] } = settingsOf(pivot, field);
  const used = [
    ...pivot.rows,
    ...pivot.columns,
    ...pivot.filters.map((f) => f.field),
  ];
  const coarser = PIVOT_DATE_GROUPS.filter((g) => dateGroups.includes(g)).slice(
    0,
    -1
  );
  return [
    ...PIVOT_DATE_GROUPS.filter(
      (g) => coarser.includes(g) || used.includes(`${field}|${g}`)
    ),
    ...itemGroups.map((g) => g.name),
  ].map((g) => `${field}|${g}`);
}

/** The fields a PivotTable can use: source fields plus date-group levels. */
export function pivotFieldList(ctx: Context, pivot: PivotTable) {
  const t = pivotLocale(ctx);
  const src = readPivotSource(ctx, pivot.source);
  if ("error" in src) return [];
  const out: {
    id: string;
    name: string;
    isDate: boolean;
    isNumeric: boolean;
    /** Computed from the sums of other fields: for the Values area only. */
    calculated?: boolean;
  }[] = [];
  src.fields.forEach((f) => {
    out.push({
      id: f.name,
      name: settingsOf(pivot, f.name).caption || f.name,
      isDate: f.isDate,
      isNumeric: f.isNumeric,
    });
    groupLevels(pivot, f.name).forEach((id) => {
      const level = resolvePivotLevel(pivot, src.fields, id, t);
      if (!level) return;
      out.push({ id, name: level.name, isDate: false, isNumeric: false });
    });
  });
  pivot.calculatedFields?.forEach(({ name }) => {
    out.push({
      id: name,
      name,
      isDate: false,
      isNumeric: true,
      calculated: true,
    });
  });
  return out;
}

/** Default aggregate for a field: Sum for numbers, Count otherwise. */
export function defaultPivotAggregate(field?: {
  isNumeric: boolean;
}): PivotAggregate {
  return field?.isNumeric ? "sum" : "count";
}

export type PivotArea = "filters" | "rows" | "columns" | "values";

export type PivotAreaPosition = { area: PivotArea; index: number };

/** The axis entries of an area (field ids; Σ Values included). */
export function pivotAreaFields(pivot: PivotTable, area: PivotArea): string[] {
  const sigma = pivot.values.length > 1;
  const withValues = (fields: string[]) => {
    const list = [...fields];
    list.splice(
      sigmaPosition(pivot.options, list.length),
      0,
      PIVOT_VALUES_FIELD
    );
    return list;
  };
  switch (area) {
    case "filters":
      return pivot.filters.map((f) => f.field);
    case "rows":
      return sigma && pivot.options.valuesOnRows
        ? withValues(pivot.rows)
        : [...pivot.rows];
    case "columns":
      return sigma && !pivot.options.valuesOnRows
        ? withValues(pivot.columns)
        : [...pivot.columns];
    default:
      return pivot.values.map((v) => v.field);
  }
}

/** Whether a field is used on any area (the Fields pane check boxes). */
export function isPivotFieldUsed(pivot: PivotTable, field: string) {
  const up = field.toUpperCase();
  // date-group levels ("Date|years") count for their field
  const same = (x: string) => {
    const u = x.toUpperCase();
    return u === up || (!up.includes("|") && u.startsWith(`${up}|`));
  };
  return (
    pivot.rows.some(same) ||
    pivot.columns.some(same) ||
    pivot.filters.some((f) => same(f.field)) ||
    pivot.values.some((v) => same(v.field))
  );
}

/**
 * The change dragging a field makes: from an area position (null: from the
 * field list) to an area (null: removed). A field is on one of Filters /
 * Rows / Columns at a time; Values may hold it (several times) as well.
 * Σ Values moves between Rows and Columns only.
 */
export function pivotMoveField(
  pivot: PivotTable,
  field: string,
  from: PivotAreaPosition | null,
  to: { area: PivotArea; index?: number } | null,
  aggregate: PivotAggregate = "sum"
): PivotPatch {
  const up = field.toUpperCase();
  const other = (x: string) => x.toUpperCase() !== up;
  // with Σ Values where it is, so that fields can move past it
  let rows = pivotAreaFields(pivot, "rows");
  let columns = pivotAreaFields(pivot, "columns");
  const isSigma = (x: string) => x === PIVOT_VALUES_FIELD;
  /** The rows and columns without Σ Values, and its place when it moved. */
  const axes = (onRows = pivot.options.valuesOnRows): PivotPatch => {
    const at = (onRows ? rows : columns).findIndex(isSigma);
    const patch: PivotPatch = {
      rows: rows.filter((x) => !isSigma(x)),
      columns: columns.filter((x) => !isSigma(x)),
    };
    if (at < 0) return patch;
    const last = (onRows ? patch.rows : patch.columns)!.length;
    const valuesPosition = at < last ? at : undefined;
    if (valuesPosition !== pivot.options.valuesPosition) {
      patch.options = { valuesPosition };
    }
    return patch;
  };
  if (isSigma(field)) {
    if (to?.area !== "rows" && to?.area !== "columns") return {};
    const list = to.area === "rows" ? rows : columns;
    const at = list.findIndex(isSigma);
    let index = to.index ?? list.length;
    if (at >= 0) {
      list.splice(at, 1);
      if (at < index) index -= 1;
    }
    list.splice(Math.max(0, Math.min(index, list.length)), 0, field);
    const { options } = axes(to.area === "rows");
    return { options: { ...options, valuesOnRows: to.area === "rows" } };
  }
  let filters = [...pivot.filters];
  let values = [...pivot.values];
  const insertAt = <T>(list: T[], item: T, index?: number) => {
    const i =
      index == null ? list.length : Math.max(0, Math.min(index, list.length));
    list.splice(i, 0, item);
  };
  if (!to) {
    if (from?.area === "values") values.splice(from.index, 1);
    else if (from?.area === "rows") rows = rows.filter(other);
    else if (from?.area === "columns") columns = columns.filter(other);
    else if (from?.area === "filters")
      filters = filters.filter((f) => other(f.field));
    else {
      rows = rows.filter(other);
      columns = columns.filter(other);
      filters = filters.filter((f) => other(f.field));
      values = values.filter((v) => other(v.field));
    }
    return { ...axes(), filters, values };
  }
  if (to.area === "values") {
    if (from?.area === "values") {
      const [moved] = values.splice(from.index, 1);
      let index = to.index ?? values.length;
      if (to.index != null && from.index < to.index) index -= 1;
      insertAt(values, moved, index);
      return { values };
    }
    if (from) {
      rows = rows.filter(other);
      columns = columns.filter(other);
      filters = filters.filter((f) => other(f.field));
    }
    insertAt(values, { field, aggregate }, to.index);
    return { ...axes(), filters, values };
  }
  // to an axis: the field leaves the other axes
  let { index } = to;
  if (from && from.area === to.area && index != null && from.index < index) {
    index -= 1;
  }
  const keep = filters.find((f) => !other(f.field));
  rows = rows.filter(other);
  columns = columns.filter(other);
  filters = filters.filter((f) => other(f.field));
  if (from?.area === "values") values.splice(from.index, 1);
  if (to.area === "filters") insertAt(filters, keep ?? { field }, index);
  else {
    const list = to.area === "rows" ? rows : columns;
    // added at the end, a field leaves Σ Values last
    const end = list.length - (isSigma(list[list.length - 1] ?? "") ? 1 : 0);
    insertAt(list, field, index ?? end);
  }
  return { ...axes(), filters, values };
}

/* ------------------------------------------------------------------------ */
/* Report cells                                                             */
/* ------------------------------------------------------------------------ */

export type PivotCellInfo = {
  pivot: PivotTable;
  kind: "value" | "rowLabel" | "colLabel" | "header" | "filter";
  row?: PivotAxisItem;
  col?: PivotAxisItem;
  valueIndex?: number;
  /** Report filter field (kind "filter"). */
  filterIndex?: number;
};

/** What a cell of a report shows. */
export function pivotCellInfo(
  ctx: Context,
  sheetId: string,
  r: number,
  c: number
): PivotCellInfo | null {
  const pivot = pivotAt(ctx, sheetId, r, c);
  const layout = pivot?.layout;
  if (!pivot || !layout) return null;
  if (r < layout.row) {
    const top = pivot.output!.row[0];
    const i = r - top;
    if (i < pivot.filters.length && c <= layout.col + 1) {
      return { pivot, kind: "filter", filterIndex: i };
    }
    return { pivot, kind: "header" };
  }
  const i = r - layout.row - layout.headerRows;
  const j = c - layout.col - layout.labelCols;
  if (i < 0)
    return {
      pivot,
      kind: j >= 0 ? "colLabel" : "header",
      col: layout.colItems[j],
    };
  const row = layout.rowItems[i];
  if (j < 0) return { pivot, kind: "rowLabel", row };
  const col = layout.colItems[j];
  if (!row || !col || row.t === "label")
    return { pivot, kind: "rowLabel", row };
  return { pivot, kind: "value", row, col, valueIndex: row.v ?? col.v ?? 0 };
}

/** The outer item (with fields under it) whose label is in a cell. */
export function pivotOuterItemAt(
  ctx: Context,
  sheetId: string,
  r: number,
  c: number
): { field: string; key: string } | null {
  const info = pivotCellInfo(ctx, sheetId, r, c);
  const layout = info?.pivot.layout;
  if (!info || !layout) return null;
  const onRows = info.kind === "rowLabel";
  const item = onRows ? info.row : info.col;
  if (!item || (item.t !== "item" && item.t !== "label")) return null;
  if (!onRows && info.kind !== "colLabel") return null;
  const levels = onRows ? layout.rowLevels : layout.colLevels;
  const items = onRows ? layout.rowItems : layout.colItems;
  // Σ Values has a place of its own among the fields
  const sigma = items.some((it) => it.v != null)
    ? sigmaPosition(info.pivot.options, levels.length)
    : -1;
  const inPath = item.v != null;
  const compact = info.pivot.options.layout === "compact";
  const last = item.p.length - 1 + Number(inPath);
  let at = r - layout.row - 1;
  if (onRows) at = compact ? last : c - layout.col;
  if (inPath && at === sigma) return null;
  const level = at - Number(inPath && at > sigma);
  const key = item.p[level];
  return key == null || level >= levels.length - 1
    ? null
    : { field: levels[level], key };
}

/**
 * Double-clicking a value cell: a new sheet (before the report's sheet)
 * with the source rows behind the value, as a table. Returns the sheet id.
 */
export function pivotDrillDown(
  ctx: Context,
  sheetId: string,
  r: number,
  c: number,
  newSheetId?: string
): string | null {
  const info = pivotCellInfo(ctx, sheetId, r, c);
  if (!info || info.kind !== "value" || !info.row || !info.col) return null;
  const comp = computePivot(ctx, info.pivot);
  if ("error" in comp) return null;
  const rowKeys = info.row.p;
  const colKeys = info.col.p;
  const rows: (Cell | null)[][] = [];
  comp.records.forEach((rec, i) => {
    const k = comp.keys[i];
    if (rowKeys.some((key, l) => k.row[l]?.key !== key)) return;
    if (colKeys.some((key, l) => k.col[l]?.key !== key)) return;
    rows.push(rec);
  });
  const id = newSheetId ?? uuidv4();
  const { fields } = comp.source;
  const sheet = addBlankSheet(ctx, id, sheetId);
  if (!sheet) return null;
  ensureSize(sheet, rows.length + 2, fields.length + 1);
  const data = sheet.data!;
  fields.forEach((f, j) => {
    data[0][j] = { v: f.name, m: f.name, ct: { fa: "General", t: "g" } };
  });
  rows.forEach((rec, i) => {
    rec.forEach((cell, j) => {
      if (!cell || isBlankCell(cell)) return;
      const copy: Cell = { v: cell.v, m: cell.m ?? String(cell.v) };
      if (cell.ct) copy.ct = { ...cell.ct };
      data[i + 1][j] = copy;
    });
  });
  if (rows.length > 0) {
    createTable(
      ctx,
      id,
      { row: [0, rows.length], column: [0, fields.length - 1] },
      { recalculate: false }
    );
  }
  changeSheet(ctx, id);
  ctx.luckysheet_select_save = [
    { row: [0, 0], column: [0, 0], row_focus: 0, column_focus: 0 },
  ];
  return id;
}

/* ------------------------------------------------------------------------ */
/* GETPIVOTDATA                                                             */
/* ------------------------------------------------------------------------ */

function keysForItem(
  item: unknown,
  labels: Record<string, string> | undefined
) {
  const out = new Set<string>();
  if (item == null) return out;
  out.add(pivotItemKey(item));
  if (typeof item === "string") {
    const n = Number(item);
    if (item.trim() !== "" && !Number.isNaN(n)) out.add(pivotItemKey(n));
  }
  const text = String(item).toLowerCase();
  Object.entries(labels ?? {}).forEach(([k, label]) => {
    if (label.toLowerCase() === text) out.add(k);
  });
  // date groups: "y:2024", "q:1", ...
  if (typeof item === "number") {
    ["y", "q", "m", "d", "h", "min", "sec"].forEach((p) =>
      out.add(`${p}:${item}`)
    );
  }
  return out;
}

/**
 * GETPIVOTDATA(data_field, pivot_table, [field1, item1], ...): the value a
 * report shows for the given items. `r`, `c` is a cell of the report.
 * Returns the value, or an error text (#REF! when the value isn't shown).
 */
export function getPivotData(
  ctx: Context,
  sheetId: string,
  r: number,
  c: number,
  dataField: string,
  pairs: [unknown, unknown][]
): number | string | boolean | null {
  const pivot = pivotAt(ctx, sheetId, r, c);
  const layout = pivot?.layout;
  if (!pivot || !layout) return "#REF!";
  const name = String(dataField ?? "")
    .trim()
    .toLowerCase();
  const vi = pivot.values.findIndex(
    (v) =>
      pivotValueCaption(ctx, v).toLowerCase() === name ||
      v.field.toLowerCase() === name
  );
  if (vi < 0) return "#REF!";
  const want = (levels: string[], prefix: string) => {
    const map = new Map<number, Set<string>>();
    for (let i = 0; i < pairs.length; i += 1) {
      const [f, item] = pairs[i];
      const fname = String(f ?? "").toLowerCase();
      const l = levels.findIndex((id) => {
        const [base, group] = splitLevelId(id);
        if (id.toLowerCase() === fname) return true;
        if (settingsOf(pivot, id).caption?.toLowerCase() === fname) return true;
        if (!group && id.toLowerCase().endsWith(`|${fname}`)) return true;
        if (!group) return base.toLowerCase() === fname;
        const t = pivotLocale(ctx);
        return (
          pivotText(t.dateGroupField, {
            group: t.dateGroups[group],
            name: base,
          }).toLowerCase() === fname ||
          t.dateGroups[group].toLowerCase() === fname
        );
      });
      if (l >= 0) map.set(l, keysForItem(item, layout.labels[`${prefix}${l}`]));
    }
    return map;
  };
  const rowWant = want(layout.rowLevels, "r");
  const colWant = want(layout.colLevels, "c");
  if (rowWant.size + colWant.size !== pairs.length) return "#REF!";
  const matches = (
    item: PivotAxisItem,
    w: Map<number, Set<string>>,
    axisHasValues: boolean
  ) => {
    if (item.t === "label") return false;
    if (axisHasValues && item.v !== vi) return false;
    // a value of an inner field is named with the outer fields, too
    if (item.p.length !== w.size) return false;
    return [...w.entries()].every(([l, keys]) => keys.has(item.p[l]));
  };
  const rowsHaveValues = layout.rowItems.some((it) => it.v != null);
  const colsHaveValues = layout.colItems.some((it) => it.v != null);
  const pick = (
    items: PivotAxisItem[],
    w: Map<number, Set<string>>,
    hasValues: boolean,
    levels: number
  ) => {
    const found = items
      .map((it, i) => ({ it, i }))
      .filter(({ it }) => {
        if (!matches(it, w, hasValues)) return false;
        if (w.size === 0 && levels > 0) return it.t === "grand";
        return true;
      });
    return found.length ? found[0].i : -1;
  };
  const i = pick(
    layout.rowItems,
    rowWant,
    rowsHaveValues,
    layout.rowLevels.length
  );
  const j = pick(
    layout.colItems,
    colWant,
    colsHaveValues,
    layout.colLevels.length
  );
  if (i < 0 || j < 0) return "#REF!";
  const sheet = sheetOf(ctx, sheetId);
  const cell = peek(
    peek(sheet?.data?.[layout.row + layout.headerRows + i])?.[
      layout.col + layout.labelCols + j
    ]
  );
  if (cell?.v == null || cell.v === "") return "#REF!";
  return cell.v as number | string | boolean;
}

/* ------------------------------------------------------------------------ */
/* Structural changes                                                       */
/* ------------------------------------------------------------------------ */

type AdjustRange = (
  range: Span,
  sheetId: string
) => { range: Span; sheetId: string } | null;

/**
 * Keeps PivotTable sources and report positions in place when rows /
 * columns are inserted or deleted or cells move (called by the model
 * adjusters, see modelSync.ts).
 */
export function adjustPivotTablesForChange(
  ctx: Context,
  locate: AdjustRange,
  deletedSheetId?: string
) {
  const sheets = ctx.luckysheetfile ?? [];
  const carried: { sheetId: string; pivot: PivotTable }[] = [];
  sheets.forEach((sheet) => {
    if (!sheet.pivotTables?.length || !sheet.id) return;
    const hostId = sheet.id;
    const kept: PivotTable[] = [];
    sheet.pivotTables.forEach((p) => {
      let next = p;
      const { source } = p;
      if (source.sheetId && source.range) {
        const moved =
          source.sheetId === deletedSheetId
            ? null
            : locate(source.range, source.sheetId);
        if (!moved) {
          next = { ...next, source: { ...source, sheetId: undefined } };
        } else if (
          moved.sheetId !== source.sheetId ||
          !_.isEqual(moved.range, source.range)
        ) {
          next = {
            ...next,
            source: { sheetId: moved.sheetId, range: moved.range },
          };
        }
      }
      let host = hostId;
      if (p.output && hostId !== deletedSheetId) {
        const moved = locate(p.output, hostId);
        // the cells of the report are deleted, and the report with them
        if (!moved) return;
        host = moved.sheetId;
        const dr = moved.range.row[0] - p.output.row[0];
        const dc = moved.range.column[0] - p.output.column[0];
        if (!_.isEqual(moved.range, p.output)) {
          next = {
            ...next,
            anchor: { r: p.anchor.r + dr, c: p.anchor.c + dc },
            output: moved.range,
            layout: p.layout
              ? { ...p.layout, row: p.layout.row + dr, col: p.layout.col + dc }
              : p.layout,
          };
        }
      }
      if (host === hostId) kept.push(next);
      else carried.push({ sheetId: host, pivot: next });
    });
    if (
      kept.length !== sheet.pivotTables.length ||
      kept.some((p, i) => p !== sheet.pivotTables![i])
    ) {
      if (kept.length) sheet.pivotTables = kept;
      else delete sheet.pivotTables;
    }
  });
  carried.forEach(({ sheetId, pivot }) => {
    const sheet = sheetOf(ctx, sheetId);
    if (sheet) sheet.pivotTables = [...(sheet.pivotTables ?? []), pivot];
  });
}
