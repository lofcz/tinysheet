/**
 * A sheet as the writers can rely on it.
 *
 * Sheets also come from saved documents, scripts and other editors, so a
 * number may be missing, a row may lie outside the grid. One such setting
 * must not cost the whole file: what has no place in a workbook is left out
 * here, what only exceeds Excel's limits is brought within them. A sheet
 * without such settings is returned as it is.
 */
import { CF_ICON_SETS } from "@lofcz/tinysheet-core";
import { isWritableName } from "../common/definedNames";
import { MAX_COL, MAX_ROW } from "../common/formulaText";
import { excelWidthToPx, pointsToPx } from "../common/units";

type Span = [number, number];

/** Excel's largest row height and column width, in pixels. */
const MAX_ROW_PX = pointsToPx(409.5);
const MAX_COLUMN_PX = excelWidthToPx(255);
/** Far beyond the grid, well within a DrawingML coordinate. */
const MAX_DRAWING_PX = 100_000_000;
/** Office's limit of hash iterations ([MS-OI29500], spinCount). */
const MAX_SPIN_COUNT = 10_000_000;

const isIndex = (value: unknown, count: number): value is number =>
  Number.isInteger(value) && Number(value) >= 0 && Number(value) < count;

const isCell = (r: unknown, c: unknown) =>
  isIndex(r, MAX_ROW) && isIndex(c, MAX_COL);

/** A finite number within bounds, undefined for anything else. */
function bounded(value: unknown, min: number, max: number) {
  if (value == null || typeof value === "boolean" || `${value}`.trim() === "")
    return undefined;
  const number = Number(value);
  return Number.isFinite(number)
    ? Math.min(Math.max(number, min), max)
    : undefined;
}

const whole = (value: unknown, min: number, max: number) => {
  const number = bounded(value, min, max);
  return number === undefined ? undefined : Math.round(number);
};

/** First and last index of a range, cut at the end of the grid. */
function span(value: any, count: number): Span | null {
  const first = value?.[0];
  const last = value?.[1] ?? first;
  if (!isIndex(first, count) || !Number.isInteger(last) || last < first)
    return null;
  return last < count && value[1] === last
    ? value
    : [first, Math.min(last, count - 1)];
}

function area<T extends { row: any; column: any }>(range: T): T | null {
  const row = span(range?.row, MAX_ROW);
  const column = span(range?.column, MAX_COL);
  if (!row || !column) return null;
  return row === range.row && column === range.column
    ? range
    : { ...range, row, column };
}

/** The list with `fn` applied, without its nulls; itself when unchanged. */
function mapList<T>(list: T[], fn: (item: T) => T | null): T[] {
  if (!Array.isArray(list)) return [];
  const out = list.map(fn).filter((item): item is T & {} => item != null);
  return out.length === list.length && out.every((item, i) => item === list[i])
    ? list
    : out;
}

function mapRecord<T>(
  record: Record<string, T>,
  fn: (value: T, key: string) => T | null | undefined
): Record<string, T> {
  let changed = false;
  const out: Record<string, T> = {};
  Object.entries(record).forEach(([key, value]) => {
    const next = fn(value, key);
    if (next !== value) changed = true;
    if (next != null) out[key] = next;
  });
  return changed ? out : record;
}

/** `value` with the changed fields of `patch`; undefined removes one. */
function patched<T extends object>(value: T, patch: Record<string, any>): T {
  const changed = Object.entries(patch).filter(
    ([key, next]) => (value as any)[key] !== next
  );
  if (changed.length === 0) return value;
  const out: any = { ...value };
  changed.forEach(([key, next]) => {
    if (next === undefined) delete out[key];
    else out[key] = next;
  });
  return out;
}

const text = (value: unknown) =>
  value == null || typeof value === "string" ? value : String(value);

/* ------------------------------------------------------------------ */

const BASE64 =
  /^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/;

/** Password hash; an unreadable one protects nothing and is left out. */
function passwordHash<T extends Record<string, any>>(value: T): T {
  const { hashValue, saltValue, spinCount, legacyHash } = value;
  if (hashValue) {
    const valid =
      typeof hashValue === "string" &&
      BASE64.test(hashValue) &&
      (saltValue == null ||
        (typeof saltValue === "string" && BASE64.test(saltValue)));
    return valid
      ? patched(value, { spinCount: whole(spinCount, 0, MAX_SPIN_COUNT) })
      : patched(value, {
          hashValue: undefined,
          saltValue: undefined,
          spinCount: undefined,
        });
  }
  return legacyHash && !/^[0-9a-f]{1,4}$/i.test(String(legacyHash))
    ? patched(value, { legacyHash: undefined })
    : value;
}

const REFERENCE = /^[A-Z]{1,3}\d{1,7}(?::[A-Z]{1,3}\d{1,7})?$/i;

function editRanges(ranges: any[]) {
  const names = new Set<string>();
  return mapList(ranges, (range) => {
    if (!range?.name) return null;
    const sqref = String(range.sqref ?? "")
      .split(/[\s,;]+/)
      .map((ref) =>
        ref.replace(/^=/, "").replace(/^.*!/, "").replace(/\$/g, "")
      )
      .filter((ref) => REFERENCE.test(ref))
      .join(" ");
    if (!sqref) return null;
    let name = String(range.name);
    for (let n = 2; names.has(name.toLowerCase()); n += 1)
      name = `${range.name}_${n}`;
    names.add(name.toLowerCase());
    return passwordHash(patched(range, { name, sqref }));
  });
}

const overlaps = (a: Span, b: Span) => a[0] <= b[1] && b[0] <= a[1];

function exportableConfig(config: any, tables: any[]) {
  const size = (max: number) => (value: any) =>
    bounded(value, 0, max) === Number(value) ? value : bounded(value, 0, max);
  const level = (value: any) => whole(value, 0, 7);
  const patch: Record<string, any> = {};
  if (config.rowlen) patch.rowlen = mapRecord(config.rowlen, size(MAX_ROW_PX));
  if (config.columnlen)
    patch.columnlen = mapRecord(config.columnlen, size(MAX_COLUMN_PX));
  ["rowOutlineLevel", "colOutlineLevel"].forEach((key) => {
    if (config[key]) patch[key] = mapRecord(config[key], level);
  });
  if (config.merge)
    patch.merge = mapRecord(config.merge, (m: any) => {
      if (!m || !isCell(m.r, m.c)) return null;
      const row = span([m.r, m.r + m.rs - 1], MAX_ROW);
      const column = span([m.c, m.c + m.cs - 1], MAX_COL);
      if (!row || !column) return null;
      // Excel has no merged cells in a table
      const inTable = tables.some(
        ({ range }) =>
          overlaps(range.row, row) && overlaps(range.column, column)
      );
      return inTable
        ? null
        : patched(m, {
            rs: row[1] - row[0] + 1,
            cs: column[1] - column[0] + 1,
          });
    });
  if (config.borderInfo)
    patch.borderInfo = mapList(config.borderInfo, (entry: any) => {
      if (entry?.rangeType === "cell")
        return isCell(entry.value?.row_index, entry.value?.col_index)
          ? entry
          : null;
      const range = mapList<any>(entry?.range ?? [], area);
      return range.length ? patched(entry, { range }) : null;
    });
  if (config.rowPageBreaks)
    patch.rowPageBreaks = mapList<any>(config.rowPageBreaks, (id) =>
      isIndex(id, MAX_ROW) ? id : null
    );
  if (config.authority) {
    const authority = passwordHash(config.authority);
    patch.authority = authority.allowRangeList
      ? patched(authority, {
          allowRangeList: editRanges(authority.allowRangeList),
        })
      : authority;
  }
  return patched(config, patch);
}

/* ------------------------------------------------------------------ */

const VALUE_TYPES = new Set([
  "min",
  "max",
  "autoMin",
  "autoMax",
  "num",
  "percent",
  "percentile",
  "formula",
]);

const BAR_DIRECTIONS = new Set(["context", "leftToRight", "rightToLeft"]);

const COLOR_KEYS = /color$/i;

/** Settings of a rule with colours as texts and known kinds of values. */
function ruleSettings(value: any, key = ""): any {
  if (Array.isArray(value)) return mapList(value, (item) => ruleSettings(item));
  if (value === null || typeof value !== "object")
    return COLOR_KEYS.test(key) && typeof value !== "string" ? null : value;
  const out = mapRecordKeepingNull(value, ruleSettings);
  return "type" in out && !VALUE_TYPES.has(out.type)
    ? patched(out, { type: undefined })
    : out;
}

function mapRecordKeepingNull(
  record: Record<string, any>,
  fn: (value: any, key: string) => any
) {
  const entries = Object.entries(record).map(([key, value]) => [
    key,
    fn(value, key),
  ]);
  return entries.every(([key, value]) => record[key] === value)
    ? record
    : Object.fromEntries(entries);
}

function exportableRule(rule: any) {
  if (!rule || typeof rule !== "object") return null;
  const cellrange = mapList<any>(rule.cellrange ?? [], area);
  if (cellrange.length === 0) return null;
  const patch: Record<string, any> = { cellrange };
  ["format", "dataBar", "colorScale", "iconSet"].forEach((key) => {
    if (rule[key] && !Array.isArray(rule[key]))
      patch[key] = ruleSettings(rule[key]);
  });
  if (
    rule.dataBar?.direction !== undefined &&
    !BAR_DIRECTIONS.has(rule.dataBar.direction)
  )
    patch.dataBar = patched(patch.dataBar, { direction: undefined });
  if (rule.iconSet && !Object.hasOwn(CF_ICON_SETS, String(rule.iconSet.name)))
    return null;
  return patched(rule, patch);
}

function exportableFilter(filter: any) {
  const condition = filter?.condition;
  if (!condition || typeof condition !== "object") return null;
  if (!Array.isArray(condition.hidden)) return filter;
  const hidden = mapList<any>(condition.hidden, (item) =>
    item == null ? null : String(item)
  );
  return patched(filter, { condition: patched(condition, { hidden }) });
}

function exportableTables(tables: any[], names: Set<string>) {
  const kept: any[] = [];
  return mapList(tables, (table) => {
    const range = table?.range && area(table.range);
    if (!range || !isWritableName(String(table.name ?? ""))) return null;
    const key = String(table.name).toLowerCase();
    if (names.has(key)) return null;
    const meets = kept.some(
      (other) =>
        overlaps(other.range.row, range.row) &&
        overlaps(other.range.column, range.column)
    );
    if (meets) return null;
    names.add(key);
    const out = patched(table, {
      range,
      style: text(table.style) ?? undefined,
      ...(table.filters
        ? { filters: mapRecord(table.filters, exportableFilter) }
        : {}),
      ...(table.slicers
        ? {
            slicers: mapList<any>(table.slicers, (slicer) =>
              slicer?.name && isCell(slicer.r, slicer.c) ? slicer : null
            ),
          }
        : {}),
    });
    kept.push(out);
    return out;
  });
}

const PAGE_CHOICES: Record<string, string[]> = {
  orientation: ["portrait", "landscape"],
  pageOrder: ["downThenOver", "overThenDown"],
  cellErrors: ["displayed", "blank", "dash", "NA"],
};

function exportablePageSetup(setup: any) {
  const patch: Record<string, any> = {};
  const number = (key: string, min: number, max: number) => {
    if (setup[key] !== undefined) patch[key] = whole(setup[key], min, max);
  };
  number("scale", 10, 400);
  number("fitToWidth", 0, 32767);
  number("fitToHeight", 0, 32767);
  number("firstPageNumber", 0, 32767);
  number("printQuality", 1, 32767);
  Object.entries(PAGE_CHOICES).forEach(([key, values]) => {
    if (setup[key] !== undefined && !values.includes(setup[key]))
      patch[key] = undefined;
  });
  if (setup.margins)
    // Excel takes margins below 49 inches
    patch.margins = mapRecord(setup.margins, (value) => {
      const inches = bounded(value, 0, 48.99);
      return inches === Number(value) ? value : inches;
    });
  const breaks = (key: string, count: number) => {
    if (setup[key])
      patch[key] = mapList(setup[key], (id) =>
        isIndex(id, count) ? id : null
      );
  };
  breaks("rowBreaks", MAX_ROW);
  breaks("colBreaks", MAX_COL);
  if (setup.printArea) patch.printArea = mapList<any>(setup.printArea, area);
  if (setup.printTitleRows)
    patch.printTitleRows = span(setup.printTitleRows, MAX_ROW) ?? undefined;
  if (setup.printTitleColumns)
    patch.printTitleColumns =
      span(setup.printTitleColumns, MAX_COL) ?? undefined;
  return patched(setup, patch);
}

function exportableCalcSettings(settings: any) {
  const patch: Record<string, any> = {};
  if (!["auto", "autoNoTable", "manual"].includes(settings.mode))
    patch.mode = undefined;
  // Excel's dialog: 1 to 32,767 iterations
  if (settings.maxIterations !== undefined)
    patch.maxIterations = whole(settings.maxIterations, 1, 32767);
  if (settings.maxChange !== undefined)
    patch.maxChange = bounded(settings.maxChange, 0, Number.MAX_VALUE);
  return patched(settings, patch);
}

function drawingBox(item: any) {
  if (!item || typeof item !== "object") return null;
  const patch: Record<string, any> = {};
  ["left", "top", "width", "height"].forEach((key) => {
    if (item[key] === undefined) return;
    const px = bounded(item[key], 0, MAX_DRAWING_PX) ?? 0;
    if (px !== Number(item[key])) patch[key] = px;
  });
  return patched(item, patch);
}

const author = (person: any) =>
  person && patched(person, { id: text(person.id), name: text(person.name) });

/**
 * `tableNames` has the lower-case names of the tables met so far; those of
 * this sheet are added.
 */
export function exportableSheet(sheet: any, tableNames: Set<string>) {
  if (!sheet || typeof sheet !== "object") return sheet;
  const patch: Record<string, any> = {};
  const list = (key: string, fn: (item: any) => any) => {
    if (sheet[key] != null) patch[key] = mapList<any>(sheet[key], fn);
  };
  if (sheet.name != null) patch.name = text(sheet.name);
  const size = (key: string, max: number) => {
    const px = bounded(sheet[key], 0, max);
    if (sheet[key] !== undefined && px !== Number(sheet[key]))
      patch[key] = px || undefined;
  };
  size("defaultRowHeight", MAX_ROW_PX);
  size("defaultColWidth", MAX_COLUMN_PX);
  if (sheet.tables != null)
    patch.tables = exportableTables(sheet.tables, tableNames);
  if (sheet.config)
    patch.config = exportableConfig(sheet.config, patch.tables ?? []);
  list("luckysheet_conditionformat_save", exportableRule);
  list("charts", drawingBox);
  if (Array.isArray(sheet.images)) list("images", drawingBox);
  list(
    "sparklineGroups",
    (group) =>
      group &&
      patched(group, {
        sparklines: mapList<any>(group.sparklines ?? [], (item) =>
          item && isCell(item.r, item.c)
            ? patched(item, { f: text(item.f) })
            : null
        ),
      })
  );
  list("threadedComments", (thread) =>
    thread && isCell(thread.r, thread.c)
      ? patched(thread, {
          author: author(thread.author),
          ...(thread.replies
            ? {
                replies: mapList<any>(
                  thread.replies,
                  (reply) =>
                    reply && patched(reply, { author: author(reply.author) })
                ),
              }
            : {}),
        })
      : null
  );
  list("dataTables", (table) => {
    const range = table?.range && area(table.range);
    return range ? patched(table, { range }) : null;
  });
  list("definedNames", (name) =>
    name && typeof name.name === "string" && typeof name.refersTo === "string"
      ? patched(name, { comment: text(name.comment) ?? undefined })
      : null
  );
  if (sheet.pageSetup) patch.pageSetup = exportablePageSetup(sheet.pageSetup);
  if (sheet.calcSettings)
    patch.calcSettings = exportableCalcSettings(sheet.calcSettings);
  if (sheet.workbookProtection)
    patch.workbookProtection = passwordHash(sheet.workbookProtection);
  return withFields(sheet, patch);
}

/** `patched` for a sheet, whose cells may be read on demand. */
function withFields(sheet: any, patch: Record<string, any>) {
  const next = patched({ ...pick(sheet, patch) }, patch);
  const changed = Object.keys(patch).some(
    (key) => (next as any)[key] !== sheet[key]
  );
  if (!changed) return sheet;
  const out = Object.create(
    Object.getPrototypeOf(sheet),
    Object.getOwnPropertyDescriptors(sheet)
  );
  Object.keys(patch).forEach((key) => {
    Object.defineProperty(out, key, {
      value: patch[key],
      enumerable: true,
      configurable: true,
      writable: true,
    });
  });
  return out;
}

const pick = (sheet: any, patch: Record<string, any>) =>
  Object.fromEntries(Object.keys(patch).map((key) => [key, sheet[key]]));
