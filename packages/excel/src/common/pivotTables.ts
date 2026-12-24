/**
 * PivotTables in xlsx (see core modules/pivot.ts for the model).
 *
 * Export: a report's cells are ordinary cells and are written as values by
 * the cell writer. On top of that every PivotTable whose source is in the
 * workbook gets its parts, so Excel opens it as a live PivotTable:
 * `xl/pivotCache/pivotCacheDefinitionN.xml` (source range or name, the
 * fields with their shared items, groups and formulas),
 * `pivotCacheRecordsN.xml` (the source rows) and
 * `xl/pivotTables/pivotTableN.xml` (location, the fields of the areas with
 * their items, sorting and subtotals, options, style and filters). Number
 * formats of value fields are added to `xl/styles.xml`. The cache is marked
 * `refreshOnLoad`, so Excel rebuilds the report from the definition when
 * the file is opened (unless slicers, which aren't written, filter it by
 * fields outside of it).
 *
 * Import: the parts are read back into `sheet.pivotTables`; settings of
 * Excel that TinySheet has no use for are kept in `pivot.xlsx` and written
 * again. The cells keep Excel's cached values until TinySheet refreshes the
 * report.
 */
import JSZip from "jszip";
import {
  datePeriodRange,
  groupLevels,
  is_date,
  PIVOT_DATE_GROUPS,
  pivotGroupCount,
  pivotItemKey,
  pivotLevelItems,
  pivotLocale,
  pivotNumberGroup,
  readPivotSource,
  resolvePivotLevel,
  usablePivot,
  sigmaPosition,
  sortPivotValues,
  valueIsError,
} from "@lofcz/tinysheet-core";
import type {
  Cell,
  Context,
  DatePeriod,
  PivotAggregate,
  PivotAxisItem,
  PivotCalculatedField,
  PivotDateFilter,
  PivotDateGroup,
  PivotFieldSettings,
  PivotGroupRange,
  PivotLabelFilter,
  PivotLevel,
  PivotLevelRange,
  PivotOptions,
  PivotShowAs,
  PivotSourceData,
  PivotStyle,
  PivotTable,
  PivotValueField,
  PivotValueFilter,
} from "@lofcz/tinysheet-core";
import type { WorkbookImportContext } from "../ToFortuneSheet/importFeatures";
import { escapeXmlText } from "../chart/xml";
import {
  decodeXstring,
  isXmlFalse,
  isXmlTrue,
  xmlElement,
  xmlElements,
  xmlTag,
  xmlTags,
  type XmlTag,
} from "../ToFortuneSheet/xmlScan";
import { findElement } from "../ToExcel/xlsxParts";
import { numFmtDefault } from "./constant";
import {
  internalRelationships,
  readRelationships,
  relsPathFor,
  resolveTarget,
} from "./relationships";

const NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const NS_R =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const REL_BASE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
export const REL_PIVOT_TABLE = `${REL_BASE}/pivotTable`;
export const REL_CACHE_DEF = `${REL_BASE}/pivotCacheDefinition`;
export const REL_CACHE_RECORDS = `${REL_BASE}/pivotCacheRecords`;
const CT_BASE = "application/vnd.openxmlformats-officedocument.spreadsheetml";
export const CT_PIVOT_TABLE = `${CT_BASE}.pivotTable+xml`;
export const CT_CACHE_DEF = `${CT_BASE}.pivotCacheDefinition+xml`;
export const CT_CACHE_RECORDS = `${CT_BASE}.pivotCacheRecords+xml`;

/* ------------------------------------------------------------------------ */
/* Small XML helpers                                                        */
/* ------------------------------------------------------------------------ */

/** Attribute text; characters an attribute cannot carry as `_xHHHH_`. */
function esc(s: string) {
  return escapeXmlText(
    String(s)
      .replace(/_(?=x[0-9a-f]{4}_)/gi, "_x005F_")
      .replace(
        // eslint-disable-next-line no-control-regex
        /[\u0000-\u001f]/g,
        (ch) => `_x${ch.charCodeAt(0).toString(16).padStart(4, "0")}_`
      )
  );
}

function colName(c: number) {
  let s = "";
  let n = c + 1;
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function colIndex(letters: string) {
  let c = 0;
  for (let i = 0; i < letters.length; i += 1) {
    c = c * 26 + (letters.toUpperCase().charCodeAt(i) - 64);
  }
  return c - 1;
}

function a1(r: number, c: number) {
  return `${colName(c)}${r + 1}`;
}

function rangeRef(row: [number, number], column: [number, number]) {
  return `${a1(row[0], column[0])}:${a1(row[1], column[1])}`;
}

function parseRef(
  ref: string
): { row: [number, number]; column: [number, number] } | null {
  const m = /^\$?([A-Za-z]+)\$?(\d+)(?::\$?([A-Za-z]+)\$?(\d+))?$/.exec(
    ref.trim()
  );
  if (!m) return null;
  const c1 = colIndex(m[1]);
  const r1 = Number(m[2]) - 1;
  const c2 = m[3] ? colIndex(m[3]) : c1;
  const r2 = m[4] ? Number(m[4]) - 1 : r1;
  const lastRow = Math.max(r1, r2);
  const lastColumn = Math.max(c1, c2);
  if (lastRow > 1048575 || lastColumn > 16383) return null;
  return {
    row: [Math.min(r1, r2), lastRow],
    column: [Math.min(c1, c2), lastColumn],
  };
}

function nextRid(xml: string | null) {
  let n = 1;
  while ((xml ?? "").includes(`Id="rId${n}"`)) n += 1;
  return `rId${n}`;
}

function addRel(xml: string | null, id: string, type: string, target: string) {
  const rel = `<Relationship Id="${id}" Type="${type}" Target="${esc(
    target
  )}"/>`;
  if (!xml) {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel}</Relationships>`;
  }
  return xml.replace("</Relationships>", `${rel}</Relationships>`);
}

/* ------------------------------------------------------------------------ */
/* Dates, groups                                                            */
/* ------------------------------------------------------------------------ */

type Val = string | number | boolean | null;

/** Dates of the cache count from 1899-12-30, also those of early 1900. */
function serialToIso(serial: number) {
  const ms = Math.round((serial - 25569) * 86400) * 1000;
  return new Date(ms).toISOString().slice(0, 19);
}

function isoToSerial(iso: string) {
  const m = /^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2}):(\d{2}))?/.exec(iso);
  if (!m) return null;
  const [y, month, d, h = 0, min = 0, sec = 0] = m.slice(1).map(Number);
  const seconds =
    Date.UTC(y, month - 1, d, h || 0, min || 0, sec || 0) / 1000 +
    25569 * 86400;
  return seconds / 86400;
}

const leapDay = (i: number) => {
  const d = new Date(Date.UTC(2020, 0, i));
  return { month: d.getUTCMonth() + 1, day: d.getUTCDate() };
};

const MONTHS = "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split(" ");

const yearOf = (serial: number) => Number(serialToIso(serial).slice(0, 4));

const usDate = (serial: number) => {
  const [y, m, d] = serialToIso(serial).slice(0, 10).split("-").map(Number);
  return `${m}/${d}/${y}`;
};

type GroupItem = { key: string; label: string };

/**
 * The groups of a date or number field in the order of its `groupItems`,
 * without the first and the last one (the values outside of the bounds).
 */
function groupsOf(
  by: PivotDateGroup | undefined,
  range: PivotLevelRange,
  autoEnd: boolean
): GroupItem[] {
  const list = (n: number, item: (i: number) => GroupItem) =>
    Array.from({ length: n }, (_x, i) => item(i));
  const two = (n: number) => String(n).padStart(2, "0");
  switch (by) {
    case "years": {
      const from = yearOf(range.start);
      const to = yearOf(autoEnd ? range.end - 1 : range.end);
      return list(Math.max(1, to - from + 1), (i) => ({
        key: `y:${from + i}`,
        label: String(from + i),
      }));
    }
    case "quarters":
      return list(4, (i) => ({ key: `q:${i + 1}`, label: `Qtr${i + 1}` }));
    case "months":
      return list(12, (i) => ({ key: `m:${i + 1}`, label: MONTHS[i] }));
    case "days":
      if (range.by > 1) {
        const first = Math.floor(range.start);
        const last = autoEnd ? range.end - 1 : range.end;
        return list(
          Math.max(1, Math.ceil((last - first + 1) / range.by)),
          (i) => {
            const from = first + i * range.by;
            return {
              key: `r:${from}`,
              label: `${usDate(from)} - ${usDate(from + range.by - 1)}`,
            };
          }
        );
      }
      return list(366, (i) => {
        const { month, day } = leapDay(i + 1);
        return {
          key: `d:${month * 100 + day}`,
          label: `${day}-${MONTHS[month - 1]}`,
        };
      });
    case "hours":
      return list(24, (i) => ({
        key: `h:${i}`,
        label: `${i % 12 || 12} ${i < 12 ? "AM" : "PM"}`,
      }));
    case "minutes":
    case "seconds":
      return list(60, (i) => ({
        key: `${by === "minutes" ? "min" : "sec"}:${i}`,
        label: `:${two(i)}`,
      }));
    default:
      return list(pivotGroupCount(range), (i) => {
        const { from, label } = pivotNumberGroup(range, i);
        return { key: `g:${from}`, label };
      });
  }
}

/* ------------------------------------------------------------------------ */
/* Export                                                                   */
/* ------------------------------------------------------------------------ */

const SHOW_AS_XML: Record<string, string> = {
  percentOfGrandTotal: "percentOfTotal",
  percentOfRowTotal: "percentOfRow",
  percentOfColumnTotal: "percentOfCol",
  difference: "difference",
  percentDifference: "percentDiff",
  percentOf: "percent",
  runningTotal: "runTotal",
  index: "index",
};

/** Calculations Excel 2010 added; they are in an extension. */
const SHOW_AS_X14: Record<string, string> = {
  percentOfRunningTotal: "percentOfRunningTotal",
  percentOfParentRow: "percentOfParentRow",
  percentOfParentColumn: "percentOfParentCol",
  percentOfParent: "percentOfParent",
  rankAscending: "rankAscending",
  rankDescending: "rankDescending",
};

/** Excel's default data field names ("Sum of Sales"). */
const CAPTION_PREFIX: Record<string, string> = {
  sum: "Sum",
  count: "Count",
  average: "Average",
  max: "Max",
  min: "Min",
  product: "Product",
  countNums: "Count",
  stdDev: "StdDev",
  stdDevp: "StdDevp",
  var: "Var",
  varp: "Varp",
};

function defaultCaption(v: { aggregate: string; field: string }) {
  return `${CAPTION_PREFIX[v.aggregate] ?? "Sum"} of ${v.field}`;
}

/** Subtotal functions: attribute of the field, type of the item. */
const SUBTOTALS: Record<string, [attribute: string, item: string]> = {
  sum: ["sumSubtotal", "sum"],
  count: ["countASubtotal", "countA"],
  average: ["avgSubtotal", "avg"],
  max: ["maxSubtotal", "max"],
  min: ["minSubtotal", "min"],
  product: ["productSubtotal", "product"],
  countNums: ["countSubtotal", "count"],
  stdDev: ["stdDevSubtotal", "stdDev"],
  stdDevp: ["stdDevPSubtotal", "stdDevP"],
  var: ["varSubtotal", "var"],
  varp: ["varPSubtotal", "varP"],
};

const BASE_PREVIOUS = 1048828;
const BASE_NEXT = 1048829;

/** Σ Values among the row or column fields. */
const DATA_FIELD = -2;
/** The same as an unsigned number, in references. */
const DATA_FIELD_REF = "4294967294";

/** The parts slicers and timelines keep what they filter in. */
export const SLICER_CACHES = /^xl\/(slicerCaches|timelineCaches)\/[^/]+\.xml$/;
export const SLICER_ROOTS = "slicerCacheDefinition|timelineCacheDefinition";
const EXT_TABLE = "{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}";
const EXT_FIELD = "{2946ED86-A175-432a-8AC1-64E0C546D7DE}";
const EXT_DATA_FIELD = "{E15A36E0-9728-4e99-A89B-3F7291B0FE68}";
const NS_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
/** What only TinySheet knows; other applications skip it. */
const EXT_TINYSHEET = "{7D1C9A52-3B0E-4C55-9F41-6E2A8D0B7C13}";
const NS_TINYSHEET = "https://github.com/lofcz/tinysheet/pivot";

const DEFAULT_STYLE = "PivotStyleLight16";

/**
 * Settings TinySheet passes through: their value when missing in a file, and
 * the value written for a report made in TinySheet.
 */
const TABLE_ATTRIBUTES: Record<string, [missing: string, own?: string]> = {
  applyNumberFormats: ["0"],
  applyBorderFormats: ["0"],
  applyFontFormats: ["0"],
  applyPatternFormats: ["0"],
  applyAlignmentFormats: ["0"],
  applyWidthHeightFormats: ["0", "1"],
  pageStyle: [""],
  pivotTableStyle: [""],
  vacatedStyle: [""],
  tag: [""],
  asteriskTotals: ["0"],
  showItems: ["1"],
  editData: ["0"],
  disableFieldList: ["0"],
  showCalcMbrs: ["1"],
  visualTotals: ["1"],
  showMultipleLabel: ["1"],
  showDataDropDown: ["1"],
  showDrill: ["1"],
  printDrill: ["0"],
  showMemberPropertyTips: ["1"],
  showDataTips: ["1"],
  enableWizard: ["1"],
  enableDrill: ["1"],
  enableFieldProperties: ["1"],
  pageWrap: ["0"],
  pageOverThenDown: ["0"],
  subtotalHiddenItems: ["0"],
  fieldPrintTitles: ["0"],
  itemPrintTitles: ["0", "1"],
  mergeItem: ["0"],
  showDropZones: ["1"],
  indent: ["1", "0"],
  showEmptyRow: ["0"],
  showEmptyCol: ["0"],
  published: ["0"],
  immersive: ["1"],
  fieldListSortAscending: ["0"],
  customListSort: ["1"],
};

const FIELD_ATTRIBUTES: Record<string, [missing: string, own?: string]> = {
  showDropDowns: ["1"],
  dragToRow: ["1"],
  dragToCol: ["1"],
  dragToPage: ["1"],
  dragToData: ["1"],
  dragOff: ["1"],
  showAll: ["1", "0"],
  insertBlankRow: ["0"],
  insertPageBreak: ["0"],
  itemPageCount: ["10"],
  nonAutoSortDefault: ["0"],
};

/** `"true"` and `"false"` are `"1"` and `"0"`. */
const flag = (v: string) => (v === "true" ? "1" : v === "false" ? "0" : v);

function passedAttributes(
  known: Record<string, [missing: string, own?: string]>,
  own: Record<string, string> | undefined
) {
  return Object.entries(known).flatMap(([name, [missing, ours]]) => {
    const value = own?.[name] ?? ours ?? missing;
    return value === missing ? [] : [`${name}="${esc(value)}"`];
  });
}

function compareVals(a: Val, b: Val) {
  const rank = (v: Val) => {
    if (typeof v === "number") return 0;
    if (typeof v === "string") return 1;
    if (typeof v === "boolean") return 2;
    return 3;
  };
  if (rank(a) !== rank(b)) return rank(a) - rank(b);
  if (typeof a === "string" && typeof b === "string") {
    const [x, y] = [a.toLowerCase(), b.toLowerCase()];
    if (x === y) return 0;
    return x < y ? -1 : 1;
  }
  return Number(a) - Number(b);
}

const cellVal = (cell: Cell | null | undefined): Val => {
  const v = cell?.v;
  if (v == null || v === "") return null;
  if (typeof v === "number" || typeof v === "boolean") return v;
  return String(v);
};

function isDate(cell: Cell | null | undefined) {
  const fa = cell?.ct?.fa;
  if (typeof cell?.v !== "number" || cell.v < 0 || !fa) return false;
  if (cell.ct?.t === "d") return true;
  try {
    return !!is_date(fa);
  } catch {
    return false;
  }
}

function valueXml(cell: Cell | null | undefined) {
  const v = cellVal(cell);
  if (v == null) return "<m/>";
  if (typeof v === "number") {
    return isDate(cell) ? `<d v="${serialToIso(v)}"/>` : `<n v="${v}"/>`;
  }
  if (typeof v === "boolean") return `<b v="${v ? 1 : 0}"/>`;
  return valueIsError(v) ? `<e v="${esc(v)}"/>` : `<s v="${esc(v)}"/>`;
}

/** `items`: the distinct values, for fields whose records refer to them. */
function sharedItemsXml(cells: (Cell | null)[], items?: (Cell | null)[]) {
  const numbers: number[] = [];
  const dates: number[] = [];
  let text = false;
  let blank = false;
  let long = false;
  cells.forEach((cell) => {
    const v = cellVal(cell);
    if (v == null) blank = true;
    else if (typeof v !== "number") {
      text = true;
      if (typeof v === "string" && v.length > 255) long = true;
    } else if (isDate(cell)) dates.push(v);
    else numbers.push(v);
  });
  const least = (list: number[]) => list.reduce((a, b) => Math.min(a, b));
  const most = (list: number[]) => list.reduce((a, b) => Math.max(a, b));
  const a: string[] = [];
  if (!text && !blank) a.push('containsSemiMixedTypes="0"');
  if (!text && !numbers.length) a.push('containsNonDate="0"');
  if (dates.length) a.push('containsDate="1"');
  if (!text) a.push('containsString="0"');
  if (blank) a.push('containsBlank="1"');
  if (Number(text) + Number(!!numbers.length) + Number(!!dates.length) > 1) {
    a.push('containsMixedTypes="1"');
  }
  if (dates.length) {
    a.push(
      `minDate="${serialToIso(least(dates))}"`,
      // the end is the day after the last date
      `maxDate="${serialToIso(Math.floor(most(dates)) + 1)}"`
    );
  } else if (numbers.length) {
    a.push('containsNumber="1"');
    if (numbers.every((n) => Number.isInteger(n))) {
      a.push('containsInteger="1"');
    }
    a.push(`minValue="${least(numbers)}"`, `maxValue="${most(numbers)}"`);
  }
  if (items) a.push(`count="${items.length}"`);
  if (long) a.push('longText="1"');
  const head = ["<sharedItems", ...a].join(" ");
  return items?.length
    ? `${head}>${items.map(valueXml).join("")}</sharedItems>`
    : `${head}/>`;
}

const isoAttribute = (name: string, serial: number) =>
  `${name}="${serialToIso(serial)}"`;

function rangePrXml(
  by: PivotDateGroup | undefined,
  range: PivotLevelRange,
  own: PivotGroupRange | undefined
) {
  const a: string[] = [];
  if (own?.start != null) a.push('autoStart="0"');
  if (own?.end != null) a.push('autoEnd="0"');
  if (by) {
    a.push(
      `groupBy="${by}"`,
      isoAttribute("startDate", range.start),
      isoAttribute("endDate", range.end)
    );
  } else a.push(`startNum="${range.start}"`, `endNum="${range.end}"`);
  if (range.by !== 1) a.push(`groupInterval="${range.by}"`);
  return `<rangePr ${a.join(" ")}/>`;
}

/** A field of the cache and of the PivotTable. */
type OutField = {
  /** Axis entry it is ("Region", "Date|years"); undefined: calculated. */
  id?: string;
  name: string;
  /** Keys of its shared or group items, in the order the parts count them. */
  keys: string[];
  /** Item key -> place in `keys`, others included ("blank" as "before"). */
  at: Map<string, number>;
  cache: string;
  numFmtId?: number;
  isDate?: boolean;
};

const groupItemsXml = (items: string[]) =>
  `<groupItems count="${items.length}">${items.join("")}</groupItems>`;

const textItem = (s: string) => `<s v="${esc(s)}"/>`;

type FormatId = (code: string) => number;

/** Ids of the number formats every workbook has. */
const builtInFormat: FormatId = (code) => {
  const id = Object.keys(numFmtDefault).find(
    (k) => Number(k) < 50 && numFmtDefault[k] === code
  );
  return id == null ? 0 : Number(id);
};

/** The source, field by field: the cache definition's fields and records. */
function cacheFields(
  ctx: Context,
  pivot: PivotTable,
  src: PivotSourceData,
  formatId: FormatId
) {
  const t = pivotLocale(ctx);
  const settingsOf = (id: string) => pivot.fields?.[id] ?? {};
  const axis = new Set(
    [...pivot.rows, ...pivot.columns, ...pivot.filters.map((f) => f.field)].map(
      (id) => id.toUpperCase()
    )
  );
  const level = (id: string) => {
    // bounds the user left to the application are needed as well
    const [base] = splitGroupId(id, src);
    const fields = {
      ...pivot.fields,
      [base]: {
        ...settingsOf(base),
        groupRange: settingsOf(base).groupRange ?? {},
      },
    };
    return resolvePivotLevel(
      { ...pivot, fields },
      src.fields,
      id,
      t,
      src.records
    );
  };
  const out: OutField[] = [];
  const records: string[][] = src.records.map(() => []);
  const later: OutField[] = [];

  src.fields.forEach((field, i) => {
    const id = field.name;
    const settings = settingsOf(id);
    const cells = src.records.map((r) => r[i] ?? null);
    const groups = groupLevels(pivot, id);
    const own = settings.dateGroups?.length || settings.groupRange;
    const enumerate =
      axis.has(id.toUpperCase()) ||
      settings.sliced ||
      own ||
      groups.length > 0 ||
      cells.some((cell) => typeof cellVal(cell) === "string");
    let shared: Map<string, number> | undefined;
    let items: (Cell | null)[] | undefined;
    if (enumerate) {
      const seen = new Map<string, Cell | null>();
      cells.forEach((cell) => {
        const key = pivotItemKey(cellVal(cell));
        if (!seen.has(key)) seen.set(key, cell);
      });
      items = [...seen.values()].sort((a, b) =>
        compareVals(cellVal(a), cellVal(b))
      );
      shared = new Map(
        items.map((cell, j) => [pivotItemKey(cellVal(cell)), j])
      );
    }
    cells.forEach((cell, r) => {
      records[r].push(
        shared
          ? `<x v="${shared.get(pivotItemKey(cellVal(cell)))}"/>`
          : valueXml(cell)
      );
    });
    const blank = !!shared?.has("blank");

    /** The items of date and number groups, and the group they are in. */
    const grouped = (of: PivotLevel, blankLabel: boolean) => {
      const range = of.range!;
      const list = groupsOf(of.group, range, settings.groupRange?.end == null);
      const after = of.group
        ? range.end
        : Number((range.start + list.length * range.by).toPrecision(12));
      const bound = (n: number) => (of.group ? usDate(n) : String(n));
      const keys = [
        blank && blankLabel ? "blank" : "before",
        ...list.map((g) => g.key),
        "after",
      ];
      const at = new Map(keys.map((key, j) => [key, j]));
      if (!at.has("blank")) at.set("blank", 0);
      if (!at.has("before")) at.set("before", 0);
      const labels = [
        blank && blankLabel ? "(blank)" : `<${bound(range.start)}`,
        ...list.map((g) => g.label),
        `>${bound(after)}`,
      ];
      return {
        keys,
        at,
        xml:
          rangePrXml(of.group, range, settings.groupRange) +
          groupItemsXml(labels.map(textItem)),
      };
    };

    const parent = groups.length
      ? ` par="${src.fields.length + later.length + groups.length - 1}"`
      : "";
    const dateFormat = field.isDate
      ? formatId(cells.find((cell) => isDate(cell))?.ct?.fa ?? "") || 14
      : 0;
    const entry: OutField = {
      id,
      name: field.name,
      keys: [...(shared?.keys() ?? [])],
      at: shared ?? new Map(),
      cache: "",
      isDate: field.isDate,
      numFmtId: dateFormat,
    };
    let group = "";
    if (own) {
      const g = grouped(level(id)!, true);
      entry.keys = g.keys;
      entry.at = g.at;
      group = `<fieldGroup${parent} base="${i}">${g.xml}</fieldGroup>`;
    } else if (parent) group = `<fieldGroup${parent}/>`;
    entry.cache =
      `<cacheField name="${esc(field.name)}" numFmtId="${dateFormat}">` +
      `${sharedItemsXml(cells, items)}${group}</cacheField>`;
    out.push(entry);

    // finer groups come first
    [...groups].reverse().forEach((groupId) => {
      const of = level(groupId);
      const name = groupName(pivot, groupId, src);
      let g: { keys: string[]; at: Map<string, number>; xml: string };
      if (of?.group) g = grouped(of, false);
      else {
        const list = items!.map((cell) => {
          const key = pivotItemKey(cellVal(cell));
          const hand = of?.groups?.get(key);
          return hand
            ? { key: hand.key, xml: textItem(hand.label) }
            : { key, xml: valueXml(cell) };
        });
        const distinct = new Map(list.map((x) => [x.key, x.xml]));
        const keys = [...distinct.keys()];
        const at = new Map(keys.map((key, j) => [key, j]));
        g = {
          keys,
          at,
          xml:
            `<discretePr count="${list.length}">${list
              .map((x) => `<x v="${at.get(x.key)}"/>`)
              .join("")}</discretePr>` + groupItemsXml([...distinct.values()]),
        };
      }
      later.push({
        id: groupId,
        name,
        keys: g.keys,
        at: g.at,
        cache:
          `<cacheField name="${esc(name)}" numFmtId="0" databaseField="0">` +
          `<fieldGroup base="${i}">${g.xml}</fieldGroup></cacheField>`,
      });
    });
  });
  out.push(...later);
  pivot.calculatedFields?.forEach(({ name, formula }) => {
    out.push({
      name,
      keys: [],
      at: new Map(),
      cache: `<cacheField name="${esc(name)}" numFmtId="0" formula="${esc(
        formula.replace(/^\s*=/, "")
      )}" databaseField="0"/>`,
    });
  });
  return { fields: out, records };
}

/** The source field of an axis entry, and the group behind the "|". */
function splitGroupId(id: string, src: PivotSourceData): [string, string?] {
  const bar = id.lastIndexOf("|");
  const isField = src.fields.some(
    (f) => f.name.toUpperCase() === id.toUpperCase()
  );
  return bar <= 0 || isField ? [id] : [id.slice(0, bar), id.slice(bar + 1)];
}

/** Name of the field a group adds, unlike that of any other field. */
function groupName(pivot: PivotTable, id: string, src: PivotSourceData) {
  const [base, group = ""] = splitGroupId(id, src);
  const byHand = pivot.fields?.[base]?.itemGroups?.some(
    (g) => g.name === group
  );
  const own =
    pivot.fields?.[id]?.caption ??
    (byHand
      ? group
      : `${group.charAt(0).toUpperCase()}${group.slice(1)} (${base})`);
  const taken = new Set(src.fields.map((f) => f.name.toUpperCase()));
  let name = own;
  for (let n = 2; taken.has(name.toUpperCase()); n += 1) name = `${own}${n}`;
  return name;
}

const LABEL_FILTERS: Record<
  PivotLabelFilter["op"],
  [type: string, operator: string, second?: string]
> = {
  equals: ["captionEqual", "equal"],
  notEquals: ["captionNotEqual", "notEqual"],
  beginsWith: ["captionBeginsWith", "equal"],
  notBeginsWith: ["captionNotBeginsWith", "notEqual"],
  endsWith: ["captionEndsWith", "equal"],
  notEndsWith: ["captionNotEndsWith", "notEqual"],
  contains: ["captionContains", "equal"],
  notContains: ["captionNotContains", "notEqual"],
  greaterThan: ["captionGreaterThan", "greaterThan"],
  greaterOrEqual: ["captionGreaterThanOrEqual", "greaterThanOrEqual"],
  lessThan: ["captionLessThan", "lessThan"],
  lessOrEqual: ["captionLessThanOrEqual", "lessThanOrEqual"],
  between: ["captionBetween", "greaterThanOrEqual", "lessThanOrEqual"],
  notBetween: ["captionNotBetween", "lessThan", "greaterThan"],
};

const VALUE_FILTERS: Partial<
  Record<
    PivotValueFilter["op"],
    [type: string, operator: string, second?: string]
  >
> = {
  equals: ["valueEqual", "equal"],
  notEquals: ["valueNotEqual", "notEqual"],
  greaterThan: ["valueGreaterThan", "greaterThan"],
  greaterOrEqual: ["valueGreaterThanOrEqual", "greaterThanOrEqual"],
  lessThan: ["valueLessThan", "lessThan"],
  lessOrEqual: ["valueLessThanOrEqual", "lessThanOrEqual"],
  between: ["valueBetween", "greaterThanOrEqual", "lessThanOrEqual"],
  notBetween: ["valueNotBetween", "lessThan", "greaterThan"],
};

const DATE_FILTERS: Partial<
  Record<
    PivotDateFilter["op"],
    [type: string, operator: string, second?: string]
  >
> = {
  equals: ["dateEqual", "equal"],
  notEquals: ["dateNotEqual", "notEqual"],
  before: ["dateOlderThan", "lessThan"],
  beforeOrEqual: ["dateOlderThanOrEqual", "lessThanOrEqual"],
  after: ["dateNewerThan", "greaterThan"],
  afterOrEqual: ["dateNewerThanOrEqual", "greaterThanOrEqual"],
  between: ["dateBetween", "greaterThanOrEqual", "lessThanOrEqual"],
  notBetween: ["dateNotBetween", "lessThan", "greaterThan"],
};

function customFilters(
  [type, operator, second]: [string, string, string?],
  value: string,
  value2: string
) {
  const one = (op: string, val: string) =>
    `<customFilter${op === "equal" ? "" : ` operator="${op}"`} val="${esc(val)}"/>`;
  const and = type.endsWith("Between") && !type.includes("NotBetween");
  return `<customFilters${and ? ' and="1"' : ""}>${one(operator, value)}${
    second ? one(second, value2) : ""
  }</customFilters>`;
}

/** The label, date and value filters of the fields. */
function filtersXml(pivot: PivotTable, fieldOf: (id: string) => number) {
  const out: string[] = [];
  const add = (fld: number, attributes: string[], column: string) => {
    out.push(
      `<filter fld="${fld}" ${attributes.join(" ")}><autoFilter ref="A1"><filterColumn colId="0">${column}</filterColumn></autoFilter></filter>`
    );
  };
  const head = (type: string) => [
    `type="${type}"`,
    'evalOrder="-1"',
    `id="${out.length + 1}"`,
  ];
  const axes = [...pivot.rows, ...pivot.columns];
  const sliced = Object.keys(pivot.fields ?? {}).filter(
    (id) => pivot.fields![id].sliced && !axes.includes(id)
  );
  [...axes, ...sliced].forEach((id) => {
    const settings = pivot.fields?.[id];
    const fld = fieldOf(id);
    if (!settings || fld < 0) return;
    const { dateFilter: date } = settings;
    const onAxis = axes.includes(id);
    const label = onAxis ? settings.labelFilter : undefined;
    const valueFilter = onAxis ? settings.valueFilter : undefined;
    if (label) {
      const spec = LABEL_FILTERS[label.op];
      const value = String(label.value ?? "");
      const value2 = String(label.value2 ?? "");
      const a = [...head(spec[0]), `stringValue1="${esc(value)}"`];
      if (spec[2]) a.push(`stringValue2="${esc(value2)}"`);
      let pattern = value;
      if (/BeginsWith|Contains/.test(spec[0])) pattern = `${pattern}*`;
      if (/EndsWith|Contains/.test(spec[0])) pattern = `*${pattern}`;
      add(
        fld,
        a,
        label.op === "equals" && !/[*?~]/.test(value)
          ? `<filters><filter val="${esc(value)}"/></filters>`
          : customFilters(spec, pattern, value2)
      );
    }
    if (date) {
      const spec = DATE_FILTERS[date.op];
      if (spec) {
        add(
          fld,
          head(spec[0]),
          customFilters(
            spec,
            String(date.value ?? 0),
            String(date.value2 ?? date.value ?? 0)
          )
        );
      } else if (date.period) {
        const range = datePeriodRange(date.period as DatePeriod);
        const days = range ? ` val="${range[0]}" maxVal="${range[1] + 1}"` : "";
        add(
          fld,
          head(date.period),
          `<dynamicFilter type="${date.period}"${days}/>`
        );
      }
    }
    if (valueFilter && pivot.values[valueFilter.valueIndex]) {
      const { op, value, value2, valueIndex, unit } = valueFilter;
      const measure = `iMeasureFld="${valueIndex}"`;
      const spec = VALUE_FILTERS[op];
      if (spec) {
        add(
          fld,
          [...head(spec[0]), measure],
          customFilters(spec, String(value), String(value2 ?? value))
        );
      } else {
        const type = unit === "percent" || unit === "sum" ? unit : "count";
        add(
          fld,
          [...head(type), measure],
          `<top10${op === "bottom" ? ' top="0"' : ""}${
            type === "percent" ? ' percent="1"' : ""
          } val="${value}" filterVal="${value}"/>`
        );
      }
    }
  });
  return out.length
    ? `<filters count="${out.length}">${out.join("")}</filters>`
    : "";
}

/** `<name count="n">...</name>`, or nothing without children. */
const listXml = (name: string, children: string[]) =>
  children.length
    ? `<${name} count="${children.length}">${children.join("")}</${name}>`
    : "";

/** A workbook the PivotTable functions of the model can read. */
function modelOf(sheets: any[]): Context {
  return {
    luckysheetfile: sheets.map((sheet) => {
      if (sheet?.data?.length) return sheet;
      const data: any[][] = [];
      (sheet?.celldata ?? []).forEach((c: any) => {
        (data[c.r] ??= [])[c.c] = c.v;
      });
      for (let r = 0; r < data.length; r += 1) data[r] ??= [];
      return { ...sheet, data };
    }),
    currentSheetId: sheets[0]?.id,
    lang: "en",
    formulaCache: {},
  } as unknown as Context;
}

type PivotParts = { definition: string; records: string; table: string };

/**
 * The xlsx parts of a PivotTable, or null when it can't be described: its
 * source is gone, or outside of the workbook. `formatId` gives the id of a
 * number format in the workbook's styles; without it only built-in formats
 * are written.
 */
export function pivotToXlsxParts(
  report: PivotTable,
  sheets: any[],
  cacheId: number,
  formatId: (code: string) => number = builtInFormat
): PivotParts | null {
  if (!report.output) return null;
  const ctx = modelOf(sheets);
  const src = readPivotSource(ctx, report.source);
  if ("error" in src) return null;
  const t = pivotLocale(ctx);
  const pivot = usablePivot(report, src, t);
  // texts have no date or number groups
  const grouped = [
    ...pivot.rows,
    ...pivot.columns,
    ...pivot.filters.map((f) => f.field),
  ].some((id) => {
    const level = resolvePivotLevel(pivot, src.fields, id, t, src.records);
    return (
      (level?.group || level?.range) &&
      !src.records.some((r) => typeof r[level.field]?.v === "number")
    );
  });
  if (grouped) return null;
  const { fields, records } = cacheFields(ctx, pivot, src, formatId);
  const index = new Map<string, number>();
  fields.forEach((f, i) => {
    index.set((f.id ?? f.name).toUpperCase(), i);
  });
  const fieldOf = (id: string) => index.get(id.toUpperCase()) ?? -1;

  const sheetName =
    sheets.find((sheet) => sheet?.id === src.sheetId)?.name ?? "";
  // slicers aren't written: without theirs Excel would drop the filters of
  // fields outside the report
  const refresh = Object.entries(pivot.fields ?? {}).some(
    ([id, settings]) =>
      settings.sliced &&
      (settings.hiddenItems?.length || settings.dateFilter) &&
      ![...pivot.rows, ...pivot.columns].includes(id)
  )
    ? ""
    : ' refreshOnLoad="1"';
  const definition =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<pivotCacheDefinition xmlns="${NS_MAIN}" xmlns:r="${NS_R}" r:id="rId1"${refresh} refreshedBy="TinySheet" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="${records.length}">` +
    `<cacheSource type="worksheet"><worksheetSource ${
      pivot.source.table
        ? `name="${esc(pivot.source.table)}"`
        : `ref="${rangeRef(src.range.row, src.range.column)}" sheet="${esc(sheetName)}"`
    }/></cacheSource>` +
    `<cacheFields count="${fields.length}">${fields
      .map((f) => f.cache)
      .join("")}</cacheFields></pivotCacheDefinition>`;
  const recordsXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<pivotCacheRecords xmlns="${NS_MAIN}" xmlns:r="${NS_R}" count="${records.length}">` +
    `${records.map((r) => `<r>${r.join("")}</r>`).join("")}</pivotCacheRecords>`;

  // pivot fields
  const { options } = pivot;
  const tabular = options.layout === "tabular";
  const outline = options.layout === "outline";
  const same = (id: string | undefined) => {
    const upper = id?.toUpperCase();
    return (other: string) => other.toUpperCase() === upper;
  };
  const dataFieldSet = new Set(pivot.values.map((v) => fieldOf(v.field)));
  /** Item key -> place among the items of the pivot field. */
  const places: Map<string, number>[] = [];
  let several = false;
  const pivotFieldsXml = fields.map((f, i) => {
    const { id } = f;
    const settings: PivotFieldSettings = (id && pivot.fields?.[id]) || {};
    const onRows = pivot.rows.some(same(id));
    const onCols = pivot.columns.some(same(id));
    const filter = pivot.filters.find((x) => same(id)(x.field));
    const axis = onRows || onCols || !!filter;
    const a: string[] = [];
    if (settings.caption && settings.caption !== f.name) {
      a.push(`name="${esc(settings.caption)}"`);
    }
    if (settings.subtotalCaption) {
      a.push(`subtotalCaption="${esc(settings.subtotalCaption)}"`);
    }
    if (onRows) a.push('axis="axisRow"');
    else if (onCols) a.push('axis="axisCol"');
    else if (filter) a.push('axis="axisPage"');
    if (dataFieldSet.has(i)) a.push('dataField="1"');
    if (tabular || outline) a.push('compact="0"');
    if (f.isDate) a.push(`numFmtId="${f.numFmtId}"`);
    if (tabular) a.push('outline="0"');
    if (options.subtotals === "bottom" && onRows) a.push('subtotalTop="0"');
    // items the source no longer has don't count
    const kept = filter?.selected?.filter((key) => f.at.has(key));
    const selected = kept?.length ? kept : undefined;
    const pick = selected?.length === 1;
    if (selected && !pick) a.push('multipleItemSelectionAllowed="1"');
    a.push(
      ...passedAttributes(
        FIELD_ATTRIBUTES,
        id && pivot.xlsx?.fields?.[id] ? pivot.xlsx.fields[id] : undefined
      )
    );

    // items in the order of the report
    const list: string[] = [];
    let manual = false;
    if (id && (axis || settings.sliced)) {
      const level = resolvePivotLevel(pivot, src.fields, id, t, src.records)!;
      const shown = new Set(
        pivotLevelItems(ctx, pivot, src, level)
          .map((item) => f.at.get(item.key))
          .filter((n): n is number => n != null)
      );
      manual =
        settings.sortByValue == null &&
        (settings.sort === "none" || (!settings.sort && !!settings.itemOrder));
      let order = f.keys.map((_key, j) => j);
      if (manual || shown.size === order.length) {
        order = [...new Set([...shown, ...order])];
      } else if (settings.sort === "desc" && settings.sortByValue == null) {
        // groups, those without records among them
        order.reverse();
      }
      const place = new Map(order.map((j, k) => [j, k]));
      places[i] = new Map([...f.at].map(([key, j]) => [key, place.get(j)!]));
      const chosen = new Set(
        (filter ? selected : settings.hiddenItems)?.map((key) => f.at.get(key))
      );
      const collapsed = new Set(settings.collapsedItems);
      order.forEach((j) => {
        const key = f.keys[j];
        const caption = settings.itemCaptions?.[key];
        list.push(
          `<item${caption != null ? ` n="${esc(caption)}"` : ""} x="${j}"${
            chosen.has(j) !== !!selected && !pick ? ' h="1"' : ""
          }${collapsed.has(key) ? ' sd="0"' : ""}/>`
        );
      });
    }
    if (axis && !manual) {
      a.push(
        `sortType="${settings.sort === "desc" ? "descending" : "ascending"}"`
      );
    }
    if (settings.hiddenItems?.length && (onRows || onCols)) {
      a.push('includeNewItemsInFilter="1"');
    }
    if (settings.valueFilter && (onRows || onCols)) {
      a.push('measureFilter="1"');
    }
    if (
      [
        settings.hiddenItems?.length,
        settings.labelFilter ?? settings.dateFilter,
        settings.valueFilter,
      ].filter(Boolean).length > 1
    ) {
      several = true;
    }
    const functions = settings.subtotalFunctions ?? [];
    const subtotals =
      settings.subtotal !== false && !(axis && options.subtotals === "off");
    if (!subtotals || functions.length) a.push('defaultSubtotal="0"');
    if (subtotals && functions.length) {
      functions.forEach((fn) => a.push(`${SUBTOTALS[fn][0]}="1"`));
      list.push(...functions.map((fn) => `<item t="${SUBTOTALS[fn][1]}"/>`));
    } else if (subtotals && list.length) list.push('<item t="default"/>');

    let inner = listXml("items", list);
    if (
      axis &&
      settings.sortByValue != null &&
      pivot.values[settings.sortByValue]
    ) {
      inner +=
        `<autoSortScope><pivotArea dataOnly="0" outline="0" fieldPosition="0">` +
        `<references count="1"><reference field="${DATA_FIELD_REF}" count="1" selected="0"><x v="${settings.sortByValue}"/></reference></references>` +
        `</pivotArea></autoSortScope>`;
    }
    if (options.repeatLabels && (onRows || onCols)) {
      inner += `<extLst><ext uri="${EXT_FIELD}" xmlns:x14="${NS_X14}"><x14:pivotField fillDownLabels="1"/></ext></extLst>`;
    }
    const tag = ["<pivotField", ...a].join(" ");
    return inner ? `${tag}>${inner}</pivotField>` : `${tag}/>`;
  });

  // axes
  const sigma = pivot.values.length > 1;
  const sigmaRows = sigma && !!options.valuesOnRows;
  const sigmaCols = sigma && !options.valuesOnRows;
  /** Fields of an axis, Σ Values among them. */
  const axisFields = (ids: string[], withValues: boolean) => {
    const xs = ids.map(fieldOf);
    if (withValues) {
      xs.splice(sigmaPosition(options, ids.length), 0, DATA_FIELD);
    }
    return xs;
  };
  const rowFields = axisFields(pivot.rows, sigmaRows);
  const colFields = axisFields(pivot.columns, sigmaCols);
  const { layout } = pivot;
  const output = report.output!;
  const itemsXml = (items: PivotAxisItem[], axis: number[]) => {
    let before: number[] = [];
    const out: string[] = [];
    for (let n = 0; n < items.length; n += 1) {
      const item = items[n];
      const { p, v } = item;
      const at = axis.indexOf(DATA_FIELD);
      // a subtotal for each value names its item only
      const inPath =
        v != null &&
        item.t !== "grand" &&
        p.length >= at + Number(item.t === "subtotal");
      const path = p.map((key, l) =>
        places[axis[l + Number(inPath && l >= at)]]?.get(key)
      );
      if (inPath) path.splice(at, 0, v);
      if (path.some((x) => x == null)) return "";
      const xs = path as number[];
      const total = item.t === "subtotal" || item.t === "grand";
      let r = 0;
      while (r < xs.length - 1 && before[r] === xs[r]) r += 1;
      before = xs;
      const shown = total && !xs.length ? [0] : xs.slice(r);
      const a: string[] = [];
      if (item.t === "grand") a.push('t="grand"');
      else if (item.t === "subtotal") {
        a.push(`t="${item.agg ? SUBTOTALS[item.agg][1] : "default"}"`);
      }
      if (r) a.push(`r="${r}"`);
      if (item.v) a.push(`i="${item.v}"`);
      const tag = ["<i", ...a].join(" ");
      out.push(
        shown.length
          ? `${tag}>${shown.map((x) => (x ? `<x v="${x}"/>` : "<x/>")).join("")}</i>`
          : `${tag}/>`
      );
    }
    return out;
  };
  const rowItems = layout ? itemsXml(layout.rowItems, rowFields) : "";
  const colItems = layout ? itemsXml(layout.colItems, colFields) : "";
  const known = Array.isArray(rowItems) && Array.isArray(colItems);
  if (known && !colItems.length && !colFields.length && rowFields.length) {
    colItems.push("<i/>");
  }

  const pageFields = pivot.filters.map((filter) => {
    const i = fieldOf(filter.field);
    const { selected } = filter;
    const item =
      selected?.length === 1 ? places[i]?.get(selected[0]) : undefined;
    return `<pageField fld="${i}"${item != null ? ` item="${item}"` : ""} hier="-1"/>`;
  });
  const baseItemIndex = (v: PivotValueField, base: number) => {
    if (v.baseItem == null || v.baseItem === "(previous)") return BASE_PREVIOUS;
    if (v.baseItem === "(next)") return BASE_NEXT;
    const level = resolvePivotLevel(
      pivot,
      src.fields,
      v.baseField!,
      t,
      src.records
    );
    const wanted = v.baseItem.toLowerCase();
    const item =
      level &&
      pivotLevelItems(ctx, pivot, src, level).find(
        (it) =>
          it.label.toLowerCase() === wanted ||
          String(it.raw).toLowerCase() === wanted
      );
    return (item && places[base]?.get(item.key)) ?? 0;
  };
  const dataFields = pivot.values.map((v) => {
    const a = [
      `name="${esc(v.name ?? defaultCaption(v))}"`,
      `fld="${fieldOf(v.field)}"`,
    ];
    if (v.aggregate !== "sum") a.push(`subtotal="${v.aggregate}"`);
    const showAs = v.showAs && SHOW_AS_XML[v.showAs];
    const x14 = v.showAs && SHOW_AS_X14[v.showAs];
    if (showAs) a.push(`showDataAs="${showAs}"`);
    const base = Math.max(0, v.baseField == null ? 0 : fieldOf(v.baseField));
    const compares = /^(difference|percentDifference|percentOf)$/.test(
      v.showAs ?? ""
    );
    a.push(
      `baseField="${base}"`,
      `baseItem="${compares ? baseItemIndex(v, base) : 0}"`
    );
    const format =
      v.numberFormat ?? (v.showAs?.startsWith("percent") ? "0.00%" : "General");
    const id = format === "General" ? 0 : formatId(format);
    if (id) a.push(`numFmtId="${id}"`);
    const tag = `<dataField ${a.join(" ")}`;
    return x14
      ? `${tag}><extLst><ext uri="${EXT_DATA_FIELD}" xmlns:x14="${NS_X14}"><x14:dataField pivotShowAs="${x14}"/></ext></extLst></dataField>`
      : `${tag}/>`;
  });

  // location, without the report filters above
  const compact = !tabular && !outline;
  const empty = !rowFields.length && !colFields.length && !dataFields.length;
  // Σ Values and a single value on the columns, in the classic layout too
  const alone = !pivot.columns.length;
  const classic = !!options.classic && !compact && alone;
  const valuesRow = sigmaCols && alone && (classic || !!options.valuesRow);
  const classicTotal =
    classic && pivot.values.length === 1 && rowFields.length > 0;
  let headerRows = empty ? 0 : 1 + Number(valuesRow || classicTotal);
  if (!alone) headerRows = 1 + colFields.length;
  let firstHeaderRow = classicTotal ? 2 : 1;
  if (sigmaCols && alone && !valuesRow) firstHeaderRow = 0;
  const labelCols =
    layout?.labelCols ??
    (rowFields.length || pivot.columns.length
      ? compact
        ? 1
        : Math.max(1, rowFields.length)
      : 0);
  const top = layout?.row ?? pivot.anchor.r;
  const left = layout?.col ?? pivot.anchor.c;
  const right =
    layout && !empty
      ? left + Math.max(1, labelCols + layout.colItems.length) - 1
      : output.column[1];
  const a = [
    `ref="${rangeRef([top, output.row[1]], [left, right])}"`,
    `firstHeaderRow="${firstHeaderRow}"`,
    `firstDataRow="${Math.max(1, headerRows)}"`,
    `firstDataCol="${labelCols}"`,
  ];
  if (pivot.filters.length) {
    a.push(`rowPageCount="${pivot.filters.length}"`, 'colPageCount="1"');
  }

  const root: string[] = [`name="${esc(pivot.name)}"`, `cacheId="${cacheId}"`];
  if (sigmaRows) root.push('dataOnRows="1"');
  const sigmaAt = (sigmaRows ? rowFields : colFields).indexOf(DATA_FIELD);
  if (sigma && sigmaAt < (sigmaRows ? pivot.rows : pivot.columns).length) {
    root.push(`dataPosition="${sigmaAt}"`);
  }
  const text = (name: string, value: string | undefined | null) => {
    if (value != null) root.push(`${name}="${esc(value)}"`);
  };
  root.push(...passedAttributes(TABLE_ATTRIBUTES, pivot.xlsx?.table));
  text("dataCaption", options.valuesCaption || "Values");
  text("grandTotalCaption", options.grandTotalCaption || undefined);
  if (options.errorText != null) {
    text("errorCaption", options.errorText);
    root.push('showError="1"');
  }
  text("missingCaption", options.emptyText || undefined);
  root.push('updatedVersion="6" minRefreshableVersion="3" createdVersion="6"');
  if (options.preserveFormatting === false) root.push('preserveFormatting="0"');
  // rowGrandTotals: the Grand Total row
  if (!options.grandTotalRow) root.push('rowGrandTotals="0"');
  if (!options.grandTotalColumn) root.push('colGrandTotals="0"');
  if (options.fieldHeaders === false) root.push('showHeaders="0"');
  if (options.autofitColumns !== false) root.push('useAutoFormatting="1"');
  if (options.classic) root.push('gridDropZones="1"');
  if (!compact) root.push('compact="0" compactData="0"');
  if (!tabular) root.push('outline="1" outlineData="1"');
  root.push(`multipleFieldFilters="${several ? 1 : 0}"`);
  text("rowHeaderCaption", pivot.rowHeaderCaption);
  text("colHeaderCaption", pivot.colHeaderCaption);

  const extensions =
    (options.valuesRow
      ? ""
      : `<ext uri="${EXT_TABLE}" xmlns:x14="${NS_X14}"><x14:pivotTableDefinition hideValuesRow="1"/></ext>`) +
    (options.autoRefresh
      ? `<ext uri="${EXT_TINYSHEET}" xmlns:ts="${NS_TINYSHEET}"><ts:pivotTable autoRefresh="1"/></ext>`
      : "");
  const style: PivotStyle = options.style ?? { name: DEFAULT_STYLE };
  const on = (value: boolean | undefined, missing: boolean) =>
    (value ?? missing) ? 1 : 0;
  const table =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<pivotTableDefinition xmlns="${NS_MAIN}" ${root.join(" ")}>` +
    `<location ${a.join(" ")}/>` +
    listXml("pivotFields", pivotFieldsXml) +
    listXml(
      "rowFields",
      rowFields.map((n) => `<field x="${n}"/>`)
    ) +
    (known ? listXml("rowItems", rowItems) : "") +
    listXml(
      "colFields",
      colFields.map((n) => `<field x="${n}"/>`)
    ) +
    (known ? listXml("colItems", colItems) : "") +
    listXml("pageFields", pageFields) +
    listXml("dataFields", dataFields) +
    `<pivotTableStyleInfo${style.name ? ` name="${esc(style.name)}"` : ""} showRowHeaders="${on(
      style.rowHeaders,
      true
    )}" showColHeaders="${on(style.columnHeaders, true)}" showRowStripes="${on(
      style.rowStripes,
      false
    )}" showColStripes="${on(style.columnStripes, false)}" showLastColumn="${on(
      style.lastColumn,
      true
    )}"/>` +
    filtersXml(pivot, fieldOf) +
    (extensions ? `<extLst>${extensions}</extLst>` : "") +
    `</pivotTableDefinition>`;
  return { definition, records: recordsXml, table };
}

/** Adds number formats to `xl/styles.xml`: format code -> id. */
export function formatRegistry(styles: string) {
  const ids = new Map<string, number>();
  let next = 164;
  xmlTags(styles, "numFmt").forEach(({ attrs }) => {
    const id = Number(attrs.numFmtId);
    // the formats of conditional formatting have ids of their own
    if (attrs.formatCode && !ids.has(attrs.formatCode)) {
      ids.set(attrs.formatCode, id);
    }
    next = Math.max(next, id + 1);
  });
  const added: string[] = [];
  const formatId: FormatId = (code) => {
    if (!code) return 0;
    const known = builtInFormat(code) || ids.get(code);
    if (known) return known;
    ids.set(code, next);
    added.push(
      `<numFmt numFmtId="${next}" formatCode="${escapeXmlText(code)}"/>`
    );
    next += 1;
    return next - 1;
  };
  const xml = () => {
    if (!added.length) return styles;
    const open = /<numFmts\b[^>]*?(\/?)>/.exec(styles);
    // the workbook's formats come before the fonts
    const fonts = styles.search(/<fonts[\s>]/);
    if (open && !open[1] && (fonts < 0 || open.index < fonts)) {
      const end = styles.indexOf("</numFmts>", open.index);
      const all =
        styles.slice(open.index + open[0].length, end) + added.join("");
      const count = all.split("<numFmt ").length - 1;
      return `${styles.slice(0, open.index)}<numFmts count="${count}">${all}${styles.slice(end)}`;
    }
    const at = open
      ? open.index
      : styles.indexOf(">", styles.indexOf("<styleSheet")) + 1;
    const rest = open ? styles.slice(at + open[0].length) : styles.slice(at);
    return `${styles.slice(0, at)}<numFmts count="${added.length}">${added.join(
      ""
    )}</numFmts>${rest}`;
  };
  return { formatId, xml };
}

/** Lists more caches (`<pivotCache .../>`) in `xl/workbook.xml`. */
export function withPivotCaches(workbook: string, caches: string[]) {
  const listed = caches.join("");
  if (workbook.includes("</pivotCaches>")) {
    return workbook.replace("</pivotCaches>", () => `${listed}</pivotCaches>`);
  }
  let xml = workbook;
  const open = /<workbook\b[^>]*>/.exec(xml)?.[0] ?? "";
  if (!/xmlns:r=/.test(open)) {
    xml = xml.replace(/<workbook\b/, (tag) => `${tag} xmlns:r="${NS_R}"`);
  }
  // they follow these, in the order of the schema
  const before = [
    "customWorkbookViews",
    "oleSize",
    "calcPr",
    "definedNames",
    "externalReferences",
    "functionGroups",
    "sheets",
  ];
  for (let i = 0; i < before.length; i += 1) {
    const element = findElement(xml, before[i]);
    if (element) {
      return `${xml.slice(0, element.end)}<pivotCaches>${listed}</pivotCaches>${xml.slice(element.end)}`;
    }
  }
  return xml;
}

/**
 * Adds the PivotTable parts of `sheets` to an xlsx written by the cell
 * pipeline. Sheets are matched with the workbook's sheets by name.
 */
export async function addPivotTablesToZip(zip: JSZip, sheets: any[]) {
  if (!sheets.some((s) => s?.pivotTables?.length)) return;
  let workbookXml = await zip.file("xl/workbook.xml")?.async("string");
  let workbookRels = await zip
    .file("xl/_rels/workbook.xml.rels")
    ?.async("string");
  let types = await zip.file("[Content_Types].xml")?.async("string");
  if (!workbookXml || !workbookRels || !types) return;
  const wbRels = readRelationships(workbookRels);
  const sheetTags = xmlTags(workbookXml, "sheet");
  const existing = Object.keys(zip.files);
  let n = existing.filter((f) =>
    /^xl\/pivotTables\/pivotTable\d+\.xml$/.test(f)
  ).length;
  let cacheId = 100;
  const caches: string[] = [];
  let added = 0;
  const styles = (await zip.file("xl/styles.xml")?.async("string")) ?? "";
  const registry = formatRegistry(styles);

  /* eslint-disable no-await-in-loop */
  for (let s = 0; s < sheetTags.length; s += 1) {
    const { attrs } = sheetTags[s];
    const name = attrs.name ?? "";
    const sheet = sheets.find((x) => x?.name === name);
    const rel = wbRels.find((r) => r.id === attrs["r:id"]);
    if (!sheet?.pivotTables?.length || !rel) continue;
    const sheetPath = resolveTarget("xl", rel.target);
    const sheetRelsPath = relsPathFor(sheetPath);
    let sheetRels = (await zip.file(sheetRelsPath)?.async("string")) ?? null;
    for (let p = 0; p < sheet.pivotTables.length; p += 1) {
      const parts = pivotToXlsxParts(
        sheet.pivotTables[p],
        sheets,
        cacheId,
        registry.formatId
      );
      if (parts) {
        n += 1;
        const defPath = `xl/pivotCache/pivotCacheDefinition${n}.xml`;
        const recPath = `xl/pivotCache/pivotCacheRecords${n}.xml`;
        const tablePath = `xl/pivotTables/pivotTable${n}.xml`;
        zip.file(defPath, parts.definition);
        zip.file(recPath, parts.records);
        zip.file(tablePath, parts.table);
        zip.file(
          relsPathFor(defPath),
          addRel(null, "rId1", REL_CACHE_RECORDS, `pivotCacheRecords${n}.xml`)
        );
        zip.file(
          relsPathFor(tablePath),
          addRel(
            null,
            "rId1",
            REL_CACHE_DEF,
            `../pivotCache/pivotCacheDefinition${n}.xml`
          )
        );
        sheetRels = addRel(
          sheetRels,
          nextRid(sheetRels),
          REL_PIVOT_TABLE,
          `../pivotTables/pivotTable${n}.xml`
        );
        const wbRid = nextRid(workbookRels);
        workbookRels = addRel(
          workbookRels,
          wbRid,
          REL_CACHE_DEF,
          `pivotCache/pivotCacheDefinition${n}.xml`
        );
        caches.push(`<pivotCache cacheId="${cacheId}" r:id="${wbRid}"/>`);
        types = types!.replace(
          "</Types>",
          `<Override PartName="/${defPath}" ContentType="${CT_CACHE_DEF}"/>` +
            `<Override PartName="/${recPath}" ContentType="${CT_CACHE_RECORDS}"/>` +
            `<Override PartName="/${tablePath}" ContentType="${CT_PIVOT_TABLE}"/></Types>`
        );
        cacheId += 1;
        added += 1;
      }
    }
    if (sheetRels) zip.file(sheetRelsPath, sheetRels);
  }
  /* eslint-enable no-await-in-loop */
  if (!added) return;
  const withFormats = registry.xml();
  if (withFormats !== styles) zip.file("xl/styles.xml", withFormats);
  workbookXml = withPivotCaches(workbookXml, caches);
  zip.file("xl/workbook.xml", workbookXml);
  zip.file("xl/_rels/workbook.xml.rels", workbookRels);
  zip.file("[Content_Types].xml", types!);
}

/** Add the sheets' PivotTables to a written xlsx buffer. */
export async function addPivotTablesToXlsx(
  buffer: ArrayBuffer | Uint8Array,
  sheets: any[]
): Promise<ArrayBuffer | Uint8Array> {
  if (!sheets.some((s) => s?.pivotTables?.length)) return buffer;
  const zip = await JSZip.loadAsync(buffer);
  await addPivotTablesToZip(zip, sheets);
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
}

/* ------------------------------------------------------------------------ */
/* Import                                                                   */
/* ------------------------------------------------------------------------ */

const invert = (map: Record<string, string>) =>
  Object.fromEntries(Object.entries(map).map(([k, v]) => [v, k]));

const SHOW_AS_MODEL = {
  ...invert(SHOW_AS_XML),
  ...invert(SHOW_AS_X14),
} as Record<string, PivotShowAs>;

const AGGREGATES = new Set(Object.keys(CAPTION_PREFIX));

const DATE_GROUPS = new Set<string>(PIVOT_DATE_GROUPS);

function sharedValue({ name, attrs: { v } }: XmlTag): Val {
  switch (name) {
    case "n":
      return Number(v);
    case "b":
      return isXmlTrue(v);
    case "d":
      return v ? isoToSerial(v) : null;
    case "m":
      return null;
    default:
      return decodeXstring(v ?? "");
  }
}

type ImportField = {
  name: string;
  /** Axis entry ("Region", "Date|years"). */
  id: string;
  /** Keys and values of the shared or group items. */
  keys: string[];
  values: Val[];
};

const itemValues = (xml: string | undefined) =>
  xmlTags(xml ?? "", "s|n|b|d|m|e").map(sharedValue);

const bound = (iso: string | undefined, n: string | undefined) => {
  if (iso) return isoToSerial(iso) ?? 0;
  return n == null ? 0 : Number(n);
};

/** The cache definition: source, fields, groups and calculated fields. */
function parseCache(xml: string) {
  const ws = xmlTag(xml, "worksheetSource");
  const cacheFieldElements = xmlElements(xml, "cacheField");
  const settings: Record<string, PivotFieldSettings> = {};
  const calculated: PivotCalculatedField[] = [];
  const raw = cacheFieldElements.map(({ attrs, inner }) => {
    const group = xmlElement(inner, "fieldGroup");
    return {
      name: decodeXstring(attrs.name ?? ""),
      formula: attrs.formula,
      shared: itemValues(xmlElement(inner, "sharedItems")?.inner),
      group,
      range: xmlTag(group?.inner ?? "", "rangePr"),
      hand: xmlElement(group?.inner ?? "", "discretePr"),
      items: itemValues(xmlElement(group?.inner ?? "", "groupItems")?.inner),
    };
  });
  const taken = new Set<string>();
  const unique = (id: string) => {
    let own = id;
    for (let n = 2; taken.has(own.toUpperCase()); n += 1) own = `${id}${n}`;
    taken.add(own.toUpperCase());
    return own;
  };
  const fields: ImportField[] = [];
  const settingsOf = (name: string) => (settings[name] ??= {});
  raw.forEach((f, i) => {
    if (f.formula != null) {
      calculated.push({ name: f.name, formula: decodeXstring(f.formula) });
      fields.push({ name: f.name, id: unique(f.name), keys: [], values: [] });
      return;
    }
    const baseAt = f.group?.attrs.base;
    const at = baseAt == null ? i : Number(baseAt);
    const base = raw[at] ?? f;
    if (f.range) {
      const by = f.range.groupBy ?? "range";
      const date = DATE_GROUPS.has(by) ? (by as PivotDateGroup) : undefined;
      const range: PivotLevelRange = {
        start: bound(f.range.startDate, f.range.startNum),
        end: bound(f.range.endDate, f.range.endNum),
        by: Number(f.range.groupInterval ?? 1) || 1,
        // "1-5", "6-10" as whole numbers have it
        integers: false,
      };
      const labels = f.items.map(String);
      if (!date) {
        const groups = labels.length - 2;
        const second = /^(-?[\d.]+)-(-?[\d.]+)$/.exec(labels[1] ?? "");
        range.integers =
          !!second && Number(second[2]) !== Number(second[1]) + range.by;
        if (groups > 0 && groups !== pivotGroupCount(range)) {
          range.end =
            range.start + groups * range.by - (range.integers ? 1 : 0);
        }
      }
      const own: PivotGroupRange = {};
      if (isXmlFalse(f.range.autoStart)) own.start = range.start;
      if (isXmlFalse(f.range.autoEnd)) own.end = range.end;
      if (range.by !== 1 || !date) own.by = range.by;
      const list = groupsOf(date, range, own.end == null);
      // some writers leave out the groups below the start and above the end
      const ends = labels.length > list.length || /^</.test(labels[0] ?? "");
      const keys = labels.map((label, j) => {
        if (!ends) return list[j]?.key ?? pivotItemKey(label);
        if (j === 0) return label.startsWith("<") ? "before" : "blank";
        if (j === labels.length - 1 && label.startsWith(">")) return "after";
        // years have their names, whatever the bounds say
        if (date === "years" && /^\d{4}$/.test(label)) return `y:${label}`;
        return list[j - 1]?.key ?? pivotItemKey(label);
      });
      if (at === i || !date) {
        const s = settingsOf(f.name);
        if (date) s.dateGroups = [date, ...(s.dateGroups ?? [])];
        if (Object.keys(own).length) s.groupRange = own;
        fields.push({
          name: f.name,
          id: unique(f.name),
          keys,
          values: f.items,
        });
      } else {
        fields.push({
          name: f.name,
          id: unique(`${base.name}|${date}`),
          keys,
          values: f.items,
        });
      }
      return;
    }
    if (f.hand && at !== i) {
      // groups of groups lead to the items of the source
      const baseField = fields[at];
      const groupsBefore = settings[
        baseField?.id.split("|")[0] ?? ""
      ]?.itemGroups?.find((g) => baseField.id.endsWith(`|${g.name}`));
      const source = baseField?.id.split("|")[0] ?? base.name;
      const groups = f.items.map((v) => ({
        name: String(v ?? ""),
        items: [] as string[],
      }));
      const keys = f.items.map(pivotItemKey);
      xmlTags(f.hand.inner, "x").forEach(({ attrs }, j) => {
        const target = Number(attrs.v ?? 0);
        const key = baseField?.keys[j];
        if (key == null || !groups[target] || keys[target] === key) return;
        const inside = groupsBefore?.groups.find(
          (g) => pivotItemKey(g.name) === key
        );
        groups[target].items.push(...(inside ? inside.items : [key]));
      });
      const s = settingsOf(source);
      s.itemGroups = [
        ...(s.itemGroups ?? []),
        { name: f.name, groups: groups.filter((g) => g.items.length) },
      ];
      fields.push({
        name: f.name,
        id: unique(`${source}|${f.name}`),
        keys,
        values: f.items,
      });
      return;
    }
    fields.push({
      name: f.name,
      id: unique(f.name),
      keys: f.shared.map(pivotItemKey),
      values: f.shared,
    });
  });
  // the coarser groups of a field that has date groups itself
  fields.forEach(({ id }) => {
    const [base, group] = [
      id.slice(0, id.lastIndexOf("|")),
      id.slice(id.lastIndexOf("|") + 1),
    ];
    if (!DATE_GROUPS.has(group) || !settings[base]?.dateGroups) return;
    settings[base].dateGroups!.push(group as PivotDateGroup);
  });
  Object.values(settings).forEach((s) => {
    s.dateGroups?.sort(
      (a, b) => PIVOT_DATE_GROUPS.indexOf(a) - PIVOT_DATE_GROUPS.indexOf(b)
    );
  });
  const local =
    ws && !ws["r:id"] && !xmlTag(xml, "calculatedItem") ? ws : undefined;
  return {
    ref: local?.ref,
    sheet: local?.sheet != null ? decodeXstring(local.sheet) : undefined,
    tableName: local?.name != null ? decodeXstring(local.name) : undefined,
    fields,
    settings,
    calculated,
  };
}

const FILTER_SECOND = /Between$/;

/** Reads the `filters` into the settings of their fields. */
function readFilters(
  tableXml: string,
  settingsOf: (fld: number) => PivotFieldSettings | undefined
) {
  const byType = <T extends string>(
    specs: Partial<Record<T, [string, string, string?]>>
  ) =>
    new Map(
      (Object.keys(specs) as T[]).map((op) => [specs[op]![0], op] as const)
    );
  const labels = byType(LABEL_FILTERS);
  const values = byType(VALUE_FILTERS);
  const dates = byType(DATE_FILTERS);
  xmlElements(xmlElement(tableXml, "filters")?.inner ?? "", "filter").forEach(
    ({ attrs, inner }) => {
      const type = attrs.type ?? "";
      const settings = settingsOf(Number(attrs.fld));
      if (!settings) return;
      const criteria = xmlTags(inner, "customFilter|filter").map((tag) =>
        decodeXstring(tag.attrs.val ?? "")
      );
      const second = FILTER_SECOND.test(type);
      const label = labels.get(type);
      const value = values.get(type);
      const date = dates.get(type);
      if (label) {
        let pattern = criteria[0] ?? "";
        if (/EndsWith|Contains/.test(type))
          pattern = pattern.replace(/^\*/, "");
        if (/BeginsWith|Contains/.test(type)) {
          pattern = pattern.replace(/\*$/, "");
        }
        const text = (s: string | undefined, missing: string) =>
          s == null ? missing : decodeXstring(s);
        settings.labelFilter = {
          op: label,
          value: text(attrs.stringValue1, pattern),
          ...(second
            ? { value2: text(attrs.stringValue2, criteria[1] ?? "") }
            : {}),
        };
      } else if (value) {
        settings.valueFilter = {
          op: value,
          valueIndex: Number(attrs.iMeasureFld ?? 0),
          value: Number(criteria[0]),
          ...(second ? { value2: Number(criteria[1]) } : {}),
        };
      } else if (type === "count" || type === "percent" || type === "sum") {
        const top = xmlTag(inner, "top10");
        settings.valueFilter = {
          op: isXmlFalse(top?.top) ? "bottom" : "top",
          valueIndex: Number(attrs.iMeasureFld ?? 0),
          value: Number(top?.val ?? 10),
          ...(type === "count" ? {} : { unit: type }),
        };
      } else if (date) {
        const serial = (s: string | undefined) =>
          (/^\d{4}-/.test(s ?? "") ? isoToSerial(s!) : Number(s)) || 0;
        settings.dateFilter = {
          op: date,
          value: serial(criteria[0]),
          ...(second ? { value2: serial(criteria[1]) } : {}),
        };
      } else if (xmlTag(inner, "dynamicFilter")) {
        settings.dateFilter = { op: "period", period: type };
      }
    }
  );
}

/** The passed-through settings of a tag that differ from TinySheet's own. */
function attributesToPass(
  known: Record<string, [missing: string, own?: string]>,
  attrs: Record<string, string>
) {
  const out: Record<string, string> = {};
  Object.entries(known).forEach(([name, [missing, own = missing]]) => {
    const value =
      attrs[name] == null ? missing : flag(decodeXstring(attrs[name]));
    if (value !== own) out[name] = value;
  });
  return Object.keys(out).length ? out : undefined;
}

/**
 * A pivotTableDefinition + its cache -> the TinySheet model. `formatCode`
 * gives the number format of an id in the workbook's styles.
 */
export function parsePivotTableXml(
  tableXml: string,
  cacheXml: string,
  resolveSheet: (name: string | undefined) => string | undefined,
  id: string,
  formatCode: (id: string) => string | undefined = (n) => numFmtDefault[n],
  sliced: (field: string) => boolean = () => false
): PivotTable | null {
  const cache = parseCache(cacheXml);
  const root = xmlTag(tableXml, "pivotTableDefinition");
  const location = xmlTag(tableXml, "location");
  if (!root || !location) return null;
  const loc = parseRef(location.ref ?? "");
  if (!loc) return null;
  const { fields, settings } = cache;
  const settingsOf = (i: number) =>
    fields[i] && (settings[fields[i].id] ??= {});

  const axisOf = (name: string) =>
    xmlTags(xmlElement(tableXml, name)?.inner ?? "", "field").map((tag) =>
      Number(tag.attrs.x)
    );
  const rowXs = axisOf("rowFields");
  const colXs = axisOf("colFields");
  const ids = (xs: number[]) =>
    xs.filter((n) => n >= 0 && fields[n]).map((n) => fields[n].id);
  const rows = ids(rowXs);
  const columns = ids(colXs);

  /** The items of a pivot field: indexes into the cache field's items. */
  const itemsOf = (xml: string) =>
    xmlTags(xml, "item")
      .filter(({ attrs }) => attrs.x != null)
      .map(({ attrs }) => ({
        x: Number(attrs.x),
        hidden: isXmlTrue(attrs.h),
        collapsed: isXmlFalse(attrs.sd),
        caption: attrs.n == null ? undefined : decodeXstring(attrs.n),
      }));
  const pivotFields = xmlElements(tableXml, "pivotField").map((field) => ({
    ...field,
    items: itemsOf(xmlElement(field.inner, "items")?.inner ?? ""),
  }));
  const passed: Record<string, Record<string, string>> = {};
  let subtotalsBottom = false;
  let repeatLabels = false;
  /** Row and column fields but the innermost, which have subtotals. */
  const outer = new Set(
    [rowXs, colXs].flatMap((xs) => xs.filter((n) => n >= 0).slice(0, -1))
  );
  const axisFields = [...rowXs, ...colXs].filter((n) => n >= 0);
  const pageSelected = new Map<number, string[]>();
  pivotFields.forEach(({ attrs, inner, items }, i) => {
    const s = settingsOf(i);
    if (!s) return;
    const field = fields[i];
    const { axis } = attrs;
    const onAxis = axis === "axisRow" || axis === "axisCol";
    if (attrs.name) {
      const caption = decodeXstring(attrs.name);
      if (caption !== field.name) s.caption = caption;
    }
    if (attrs.subtotalCaption && onAxis) {
      s.subtotalCaption = decodeXstring(attrs.subtotalCaption);
    }
    if (sliced(field.name)) s.sliced = true;
    const keyOf = (n: number) => field.keys[n] ?? "blank";
    if (onAxis || axis === "axisPage") {
      const sortRef = xmlElements(inner, "reference").find(
        (ref) => ref.attrs.field === DATA_FIELD_REF
      );
      const byValue = xmlTag(sortRef?.inner ?? "", "x")?.v;
      if (byValue != null) s.sortByValue = Number(byValue);
      if (attrs.sortType === "descending") s.sort = "desc";
      else if (attrs.sortType !== "ascending" && byValue == null) {
        // moved by hand: other than from A to Z
        const grouped = field.id !== field.name || !!s.dateGroups;
        const present = items.map((it) => it.x);
        const sorted =
          grouped || s.groupRange
            ? [...present].sort((a, b) => a - b)
            : sortPivotValues(present.map((n) => field.values[n] ?? null)).map(
                (v) => field.keys.indexOf(pivotItemKey(v))
              );
        if (present.some((n, j) => n !== sorted[j])) {
          s.itemOrder = present.map(keyOf);
        }
      }
      items.forEach((it) => {
        if (it.caption != null)
          (s.itemCaptions ??= {})[keyOf(it.x)] = it.caption;
      });
      if (
        xmlTags(inner, "pivotField").some((f) =>
          isXmlTrue(f.attrs.fillDownLabels)
        )
      ) {
        repeatLabels = true;
      }
      const pass = attributesToPass(FIELD_ATTRIBUTES, attrs);
      if (pass) passed[field.id] = pass;
    }
    const hiddenKeys = items.filter((it) => it.hidden).map((it) => keyOf(it.x));
    if (axis === "axisPage") {
      if (hiddenKeys.length) {
        pageSelected.set(
          i,
          items.filter((it) => !it.hidden).map((it) => keyOf(it.x))
        );
      }
    } else if (hiddenKeys.length && (onAxis || s.sliced)) {
      s.hiddenItems = hiddenKeys;
    }
    const collapsed = items.filter((it) => it.collapsed);
    if (outer.has(i) && collapsed.length) {
      s.collapsedItems = collapsed.map((it) => keyOf(it.x));
    }
    if (onAxis) {
      // in the order of their items
      const order = xmlTags(inner, "item").map((tag) => tag.attrs.t);
      const functions = (Object.keys(SUBTOTALS) as PivotAggregate[])
        .filter((fn) => isXmlTrue(attrs[SUBTOTALS[fn][0]]))
        .sort(
          (a, b) =>
            order.indexOf(SUBTOTALS[a][1]) - order.indexOf(SUBTOTALS[b][1])
        );
      if (functions.length) s.subtotalFunctions = functions;
      else if (isXmlFalse(attrs.defaultSubtotal)) s.subtotal = false;
      if (isXmlFalse(attrs.subtotalTop)) subtotalsBottom = true;
    }
  });
  // no field has them: "Do Not Show Subtotals"
  const without = (list: Iterable<number>) =>
    [...list].every((n) => settings[fields[n]?.id]?.subtotal === false);
  const subtotalsOff =
    axisFields.length > 0 && without(outer.size ? outer : axisFields);
  if (subtotalsOff) {
    axisFields.forEach((n) => delete settings[fields[n]?.id]?.subtotal);
  }

  const sigmaAt = [rowXs, colXs].map((xs) => xs.indexOf(DATA_FIELD));
  const valuesOnRows = sigmaAt[0] >= 0;
  const pageEl = xmlElement(tableXml, "pageFields");
  const filters = xmlTags(pageEl?.inner ?? "", "pageField").flatMap(
    ({ attrs }) => {
      const fld = Number(attrs.fld);
      const field = fields[fld];
      if (!field) return [];
      let selected = pageSelected.get(fld);
      if (attrs.item != null) {
        const n =
          pivotFields[fld]?.items[Number(attrs.item)]?.x ?? Number(attrs.item);
        if (field.keys[n] != null) selected = [field.keys[n]];
      }
      return [selected ? { field: field.id, selected } : { field: field.id }];
    }
  );
  const values = xmlElements(
    xmlElement(tableXml, "dataFields")?.inner ?? "",
    "dataField"
  ).map(({ attrs, inner }) => {
    const subtotal = attrs.subtotal ?? "sum";
    const field = fields[Number(attrs.fld)];
    const v: PivotValueField = {
      field: field?.id ?? "",
      aggregate: (AGGREGATES.has(subtotal)
        ? subtotal
        : "sum") as PivotAggregate,
    };
    const name = attrs.name && decodeXstring(attrs.name);
    if (!name) v.name = field?.name;
    else if (name.trim() !== defaultCaption(v)) v.name = name;
    const showAs =
      SHOW_AS_MODEL[xmlTag(inner, "dataField")?.pivotShowAs ?? ""] ??
      SHOW_AS_MODEL[attrs.showDataAs ?? ""];
    if (showAs) {
      v.showAs = showAs;
      if (
        !/Total$|ParentRow$|ParentColumn$|^index$/.test(showAs) ||
        showAs.endsWith("unningTotal")
      ) {
        const base = Number(attrs.baseField ?? 0);
        v.baseField = fields[base]?.id;
        if (/^(difference|percentDifference|percentOf)$/.test(showAs)) {
          const item = Number(attrs.baseItem ?? BASE_PREVIOUS);
          if (item === BASE_NEXT) v.baseItem = "(next)";
          else if (item === BASE_PREVIOUS) v.baseItem = "(previous)";
          else {
            const n = pivotFields[base]?.items[item]?.x ?? item;
            const label =
              settings[fields[base]?.id]?.itemCaptions?.[
                fields[base]?.keys[n] ?? ""
              ] ?? fields[base]?.values[n];
            v.baseItem = label == null ? "(previous)" : String(label);
          }
        }
      }
    }
    const code = attrs.numFmtId ? formatCode(attrs.numFmtId) : undefined;
    const own = showAs?.startsWith("percent") ? "0.00%" : "General";
    if ((code || "General") !== own) v.numberFormat = code || "General";
    return v;
  });
  readFilters(tableXml, settingsOf);

  const pageRows = filters.length
    ? Number(location.rowPageCount ?? filters.length) + 1
    : 0;
  const output = {
    row: [loc.row[0] - pageRows, loc.row[1]] as [number, number],
    column: [
      loc.column[0],
      Math.max(loc.column[1], loc.column[0] + (pageRows ? 1 : 0)),
    ] as [number, number],
  };
  let layout: "compact" | "outline" | "tabular" = "compact";
  if (!isXmlTrue(root.outline)) layout = "tabular";
  const form = (attrs: Record<string, string>) => {
    if (isXmlFalse(attrs.outline)) return "tabular";
    return isXmlFalse(attrs.compact) ? "outline" : "compact";
  };
  // the fields have the last word, the row fields first
  const first = [...rowXs, ...colXs].find((n) => n >= 0);
  const own = first == null ? undefined : pivotFields[first]?.attrs;
  // a writer that says no outline and nothing about the field means it
  const silent = own?.outline == null && own?.compact == null;
  if (own && !(silent && isXmlFalse(root.outline))) {
    layout = form(own);
  } else if (isXmlTrue(root.outline) && isXmlFalse(root.compact)) {
    layout = "outline";
  }
  let subtotals: PivotOptions["subtotals"] = "top";
  if (subtotalsOff) subtotals = "off";
  else if (subtotalsBottom) subtotals = "bottom";
  const pivot: PivotTable = {
    id,
    name: root.name ? decodeXstring(root.name) : "PivotTable1",
    source: cache.tableName
      ? { table: cache.tableName }
      : {
          sheetId: cache.ref ? resolveSheet(cache.sheet) : undefined,
          range: cache.ref ? (parseRef(cache.ref) ?? undefined) : undefined,
        },
    anchor: { r: loc.row[0], c: loc.column[0] },
    rows,
    columns,
    values,
    filters,
    options: {
      layout,
      subtotals,
      grandTotalRow: !isXmlFalse(root.rowGrandTotals),
      grandTotalColumn: !isXmlFalse(root.colGrandTotals),
      preserveFormatting: !isXmlFalse(root.preserveFormatting),
      autoRefresh: isXmlTrue(xmlTag(tableXml, "pivotTable")?.autoRefresh),
    },
    output,
  };
  const { options } = pivot;
  if (valuesOnRows) options.valuesOnRows = true;
  const place = Math.max(...sigmaAt);
  if (place >= 0 && place < (valuesOnRows ? rows : columns).length) {
    options.valuesPosition = place;
  }
  if (repeatLabels) options.repeatLabels = true;
  if (isXmlFalse(root.showHeaders)) options.fieldHeaders = false;
  if (!isXmlTrue(root.useAutoFormatting)) options.autofitColumns = false;
  if (isXmlTrue(root.gridDropZones)) options.classic = true;
  else if (
    sigmaAt[1] === 0 &&
    !columns.length &&
    Number(location.firstDataRow) === 2
  ) {
    options.valuesRow = true;
  }
  const valuesCaption = decodeXstring(root.dataCaption ?? "");
  if (valuesCaption && valuesCaption !== "Values") {
    options.valuesCaption = valuesCaption;
  }
  // without a text of their own empty cells show zeros
  if (isXmlFalse(root.showMissing)) options.emptyText = "0";
  else if (root.missingCaption) {
    options.emptyText = decodeXstring(root.missingCaption);
  }
  if (isXmlTrue(root.showError)) {
    options.errorText = decodeXstring(root.errorCaption ?? "");
  }
  if (root.grandTotalCaption) {
    options.grandTotalCaption = decodeXstring(root.grandTotalCaption);
  }
  const look = xmlTag(tableXml, "pivotTableStyleInfo");
  if (look) {
    const style: PivotStyle = { name: look.name ?? "" };
    const other = (
      name:
        | "rowHeaders"
        | "columnHeaders"
        | "rowStripes"
        | "columnStripes"
        | "lastColumn",
      value: string | undefined,
      own: boolean
    ) => {
      if (isXmlTrue(value) !== own && value != null) style[name] = !own;
    };
    other("rowHeaders", look.showRowHeaders, true);
    other("columnHeaders", look.showColHeaders, true);
    other("rowStripes", look.showRowStripes, false);
    other("columnStripes", look.showColStripes, false);
    other("lastColumn", look.showLastColumn, true);
    if (style.name !== DEFAULT_STYLE || Object.keys(style).length > 1) {
      options.style = style;
    }
  }
  if (root.rowHeaderCaption != null) {
    pivot.rowHeaderCaption = decodeXstring(root.rowHeaderCaption);
  }
  if (root.colHeaderCaption != null) {
    pivot.colHeaderCaption = decodeXstring(root.colHeaderCaption);
  }
  if (cache.calculated.length) pivot.calculatedFields = cache.calculated;
  const known = Object.entries(settings).filter(
    ([, s]) => Object.keys(s).length > 0
  );
  if (known.length) pivot.fields = Object.fromEntries(known);
  const table = attributesToPass(TABLE_ATTRIBUTES, root);
  if (table || Object.keys(passed).length) {
    pivot.xlsx = {
      ...(table ? { table } : {}),
      ...(Object.keys(passed).length ? { fields: passed } : {}),
    };
  }
  return pivot;
}

/** The fields slicers and timelines filter reports by: "tabId|report|field". */
function slicedFields(files: WorkbookImportContext["files"]) {
  const out = new Set<string>();
  Object.keys(files)
    .filter((path) => SLICER_CACHES.test(path))
    .forEach((path) => {
      const source = xmlTag(files[path], SLICER_ROOTS)?.sourceName;
      xmlTags(files[path], "pivotTable").forEach(({ attrs }) =>
        out.add(`${attrs.tabId}|${attrs.name}|${source}`.toLowerCase())
      );
    });
  return out;
}

/** Workbook import reader: every sheet's PivotTables -> `pivotTables`. */
export function readPivotTables(ctx: WorkbookImportContext) {
  const { files, sheets } = ctx;
  const workbookXml = files["xl/workbook.xml"];
  if (!workbookXml) return;
  const wbRels = new Map(
    internalRelationships(files, "xl/workbook.xml").map((r) => [r.id, r])
  );
  const byName = new Map<string, any>();
  sheets.forEach((s: any) => {
    if (!byName.has(String(s.name))) byName.set(String(s.name), s);
  });
  const formats = new Map(
    xmlTags(files["xl/styles.xml"] ?? "", "numFmt").map(({ attrs }) => [
      attrs.numFmtId,
      attrs.formatCode,
    ])
  );
  const sliced = slicedFields(files);
  let counter = 0;
  xmlTags(workbookXml, "sheet").forEach(({ attrs }) => {
    const rel = wbRels.get(attrs["r:id"]);
    const sheet = byName.get(attrs.name ?? "");
    if (!rel || !sheet) return;
    const pivots: PivotTable[] = [];
    internalRelationships(files, rel.target)
      .filter((r) => /\/pivotTable$/.test(r.type))
      .forEach((r) => {
        const tableXml = files[r.target];
        const cacheRel = internalRelationships(files, r.target).find((x) =>
          /\/pivotCacheDefinition$/.test(x.type)
        );
        const cacheXml = cacheRel ? files[cacheRel.target] : undefined;
        if (!tableXml || !cacheXml) return;
        const report = xmlTag(tableXml, "pivotTableDefinition")?.name;
        counter += 1;
        try {
          const pivot = parsePivotTableXml(
            tableXml,
            cacheXml,
            (n) => {
              const source = n == null ? sheet : byName.get(n);
              return source && String(source.id);
            },
            `xlsx-pivot-${counter}`,
            (n) => formats.get(n) ?? numFmtDefault[n],
            (field) =>
              sliced.has(`${attrs.sheetId}|${report}|${field}`.toLowerCase())
          );
          if (pivot) pivots.push(pivot);
        } catch {
          // a definition we can't read: the cells keep their values
        }
      });
    if (pivots.length) sheet.pivotTables = pivots;
  });
}
