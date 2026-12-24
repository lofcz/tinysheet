/**
 * xlsx -> TinySheet: the table details beyond range, columns and style
 * (see importFeatures.ts `readTables`):
 *
 * - the table's filter state (`<autoFilter>` filter columns: value lists,
 *   custom criteria, top 10, dynamic filters), the filter-button option;
 * - calculated column formulas and custom total formulas;
 * - table slicers: `xl/slicers/` parts of the sheet, their x15
 *   `tableSlicerCache` in `xl/slicerCaches/` and their drawing anchors.
 *
 * Fidelity: value lists become TinySheet value filters (the rows they hide
 * are recomputed from the cells); other criteria keep the rows the file
 * hides. Colour and icon filters, pivot-table slicers and timeline slicers
 * are skipped.
 */
import { fromExcelFormula } from "../common/formulaText";
import { unqualifyStructuredReferences } from "../common/structuredRefs";
import type { IuploadfileList } from "../common/ICommon";
import {
  decodeXstring,
  isXmlFalse,
  isXmlTrue,
  xmlElement,
  xmlElements,
  xmlTag,
  xmlTags,
  xmlText,
  type XmlElement,
  type XmlTag,
} from "./xmlScan";
import { peekCell, type CellMatrix } from "@lofcz/tinysheet-core";

const EMU_PER_PX = 9525;

/* ------------------------------------------------------------------------ */
/* Table part                                                               */
/* ------------------------------------------------------------------------ */

export type RawTableFilter = {
  colId: number;
  condition: any;
  /** value lists: the shown texts and whether blanks are shown */
  shown?: string[];
  /** shown date groups: "2024", "2024-3", "2024-3-15", ... */
  dates?: string[];
  blank?: boolean;
};

export type TablePartExtras = {
  /** `id` of the table part (slicer caches refer to it). */
  id: string;
  /** `id` of each table column, in order. */
  columnIds: string[];
  hasAutoFilter: boolean;
  filters: RawTableFilter[];
  calculated: Record<number, string>;
  totals: Record<number, string>;
};

const DATE_PARTS = ["year", "month", "day", "hour", "minute", "second"];

const OPERATORS: Record<string, string> = {
  equal: "equals",
  notEqual: "notEquals",
  greaterThan: "greaterThan",
  greaterThanOrEqual: "greaterOrEqual",
  lessThan: "lessThan",
  lessThanOrEqual: "lessOrEqual",
};

/** A custom criterion (`equal` with wildcards -> beginsWith, ...). */
function criterion({ attrs: a }: XmlTag) {
  const op = OPERATORS[a.operator ?? "equal"] ?? "equals";
  const value = decodeXstring(a.val ?? "");
  // "~" escapes a wildcard: such a text stays a pattern for equals
  const affix = /^(\*?)([^*?~]+)(\*?)$/.exec(value);
  if ((op === "equals" || op === "notEquals") && (affix?.[1] || affix?.[3])) {
    const not = op === "notEquals";
    const [, before, text, after] = affix;
    if (before && after) {
      return { op: not ? "notContains" : "contains", value: text };
    }
    return after
      ? { op: not ? "notBeginsWith" : "beginsWith", value: text }
      : { op: not ? "notEndsWith" : "endsWith", value: text };
  }
  return { op, value };
}

/** One `<filterColumn>` as a TinySheet condition, or null. */
export function parseFilterColumn({
  attrs,
  inner,
}: XmlElement): RawTableFilter | null {
  const colId = Number(attrs.colId);
  if (!Number.isInteger(colId) || colId < 0) return null;
  const filters = xmlTag(inner, "filters");
  if (filters) {
    const dates = xmlTags(inner, "dateGroupItem").map((item) =>
      DATE_PARTS.map((part) => item.attrs[part])
        .slice(0, DATE_PARTS.indexOf(item.attrs.dateTimeGrouping) + 1)
        .map(Number)
        .join("-")
    );
    return {
      colId,
      condition: { type: "values" },
      shown: xmlTags(inner, "filter").map((item) =>
        decodeXstring(item.attrs.val ?? "")
      ),
      ...(dates.length ? { dates } : {}),
      blank: isXmlTrue(filters.blank),
    };
  }
  const custom = xmlTag(inner, "customFilters");
  if (custom) {
    const items = xmlTags(inner, "customFilter", 2).map(criterion);
    if (items.length === 0) return null;
    const condition: any = {
      type: "custom",
      op1: items[0].op,
      value1: items[0].value,
    };
    if (items[1]) {
      condition.join = isXmlTrue(custom.and) ? "and" : "or";
      condition.op2 = items[1].op;
      condition.value2 = items[1].value;
    }
    return { colId, condition };
  }
  const top = xmlTag(inner, "top10");
  if (top) {
    const condition: any = { type: "top10", count: Number(top.val) || 10 };
    if (isXmlFalse(top.top)) condition.bottom = true;
    if (isXmlTrue(top.percent)) condition.percent = true;
    return { colId, condition };
  }
  const dynamic = xmlTag(inner, "dynamicFilter");
  if (dynamic) {
    const type = dynamic.type ?? "";
    if (type === "aboveAverage") {
      return { colId, condition: { type: "average" } };
    }
    if (type === "belowAverage") {
      return { colId, condition: { type: "average", below: true } };
    }
    return { colId, condition: { type: "datePeriod", period: type } };
  }
  return null;
}

/** The extras of a table part (filters, formulas, ids). */
export function parseTablePartExtras(
  xml: string,
  tableName: string
): TablePartExtras {
  const autoFilter = xmlElement(xml, "autoFilter");
  const filters = xmlElements(autoFilter?.inner ?? "", "filterColumn")
    .map(parseFilterColumn)
    .filter((f): f is RawTableFilter => f != null);
  const columnIds: string[] = [];
  const calculated: Record<number, string> = {};
  const totals: Record<number, string> = {};
  const formula = (text: string) =>
    unqualifyStructuredReferences(
      fromExcelFormula(decodeXstring(text)),
      tableName
    );
  xmlElements(xml, "tableColumn").forEach(({ attrs, inner }, i) => {
    columnIds.push(attrs.id ?? "");
    const calc = xmlText(inner, "calculatedColumnFormula");
    if (calc) calculated[i] = formula(calc);
    const total = xmlText(inner, "totalsRowFormula");
    if (total) totals[i] = formula(total);
  });
  return {
    id: xmlTag(xml, "table")?.id ?? "",
    columnIds,
    hasAutoFilter: !!autoFilter,
    filters,
    calculated,
    totals,
  };
}

/* ------------------------------------------------------------------------ */
/* Filters on the imported cells                                            */
/* ------------------------------------------------------------------------ */

function cellText(v: any) {
  if (v == null) return "";
  if (typeof v !== "object") return String(v);
  if (v.ct?.t === "inlineStr") {
    return (v.ct.s || []).map((x: any) => x?.v ?? "").join("");
  }
  const t = v.m ?? v.v;
  return t == null ? "" : String(t);
}

/** The date groups ("2024", "2024-3", ...) the date of a cell belongs to. */
function dateGroupsOf(v: any): string[] {
  const serial = v != null && typeof v === "object" ? v.v : v;
  if (typeof serial !== "number" || !Number.isFinite(serial)) return [];
  const date = new Date(Math.round((serial - 25569) * 86400) * 1000);
  const parts = [
    date.getUTCFullYear(),
    date.getUTCMonth() + 1,
    date.getUTCDate(),
    date.getUTCHours(),
    date.getUTCMinutes(),
    date.getUTCSeconds(),
  ];
  return parts.map((_part, i) => parts.slice(0, i + 1).join("-"));
}

/**
 * The table's filters (`table.filters`) from the raw filter columns: value
 * lists hide the rows whose text is not shown; other criteria keep the
 * rows the file hides.
 */
export function tableFiltersFromXlsx(
  sheet: { celldata?: any[]; data?: CellMatrix; config?: any },
  table: any,
  raw: RawTableFilter[]
) {
  if (raw.length === 0) return undefined;
  const [r1, r2] = table.range.row;
  const dataStart = r1 + (table.headerRow !== false ? 1 : 0);
  const dataEnd = r2 - (table.totalRow ? 1 : 0);
  const c1 = table.range.column[0];
  const values = new Map<string, any>();
  (sheet.data ? [] : (sheet.celldata ?? [])).forEach((cell) => {
    if (cell.r >= dataStart && cell.r <= dataEnd) {
      values.set(`${cell.r}_${cell.c}`, cell.v);
    }
  });
  const sheetHidden = sheet.config?.rowhidden ?? {};
  const out: Record<string, any> = {};
  // one filter per column: of several the last counts
  new Map(raw.map((f) => [f.colId, f])).forEach((f) => {
    if (f.colId < 0 || f.colId >= table.columns.length) return;
    const c = c1 + f.colId;
    const rowhidden: Record<string, number> = {};
    if (f.condition.type === "values") {
      const shown = new Set(f.shown ?? []);
      if (f.blank) shown.add("");
      const dates = f.dates && new Set(f.dates);
      const hidden = new Set<string>();
      for (let r = dataStart; r <= dataEnd; r += 1) {
        const value = sheet.data
          ? peekCell(sheet.data, r, c)
          : values.get(`${r}_${c}`);
        const text = cellText(value);
        if (
          !shown.has(text) &&
          !(dates && dateGroupsOf(value).some((group) => dates.has(group)))
        ) {
          hidden.add(text);
          rowhidden[r] = 0;
        }
      }
      out[f.colId] = {
        condition: { type: "values", hidden: Array.from(hidden) },
        rowhidden,
      };
      return;
    }
    for (let r = dataStart; r <= dataEnd; r += 1) {
      if (sheetHidden[r] != null) rowhidden[r] = 0;
    }
    out[f.colId] = { condition: f.condition, rowhidden };
  });
  return Object.keys(out).length > 0 ? out : undefined;
}

/* ------------------------------------------------------------------------ */
/* Slicers                                                                  */
/* ------------------------------------------------------------------------ */

export type SlicerCacheInfo = {
  name: string;
  tableId: string;
  columnId: string;
  sortOrder?: string;
  crossFilter?: string;
};

/** Every table slicer cache of the workbook, by name. */
export function readSlicerCaches(files: IuploadfileList) {
  const caches = new Map<string, SlicerCacheInfo>();
  Object.keys(files)
    .filter((path) => /^xl\/slicerCaches\/[^/]+\.xml$/.test(path))
    .forEach((path) => {
      const xml = files[path];
      const d = xmlTag(xml, "slicerCacheDefinition");
      const t = xmlTag(xml, "tableSlicerCache");
      if (!d?.name || !t) return;
      caches.set(d.name.toUpperCase(), {
        name: d.name,
        tableId: t.tableId ?? "",
        columnId: t.column ?? "",
        sortOrder: t.sortOrder,
        crossFilter: t.crossFilter,
      });
    });
  return caches;
}

export type SlicerAnchor = {
  r: number;
  c: number;
  offsetX: number;
  offsetY: number;
  width?: number;
  height?: number;
  toR?: number;
  toC?: number;
};

/** Anchors of the slicer shapes of a drawing part, by shape name. */
export function readSlicerAnchors(drawingXml: string) {
  const out = new Map<string, SlicerAnchor>();
  xmlElements(drawingXml, "twoCellAnchor|oneCellAnchor").forEach(
    ({ inner }) => {
      const name = xmlTag(inner, "slicer")?.name;
      if (name == null) return;
      const pos = (tag: string) => {
        const marker = xmlElement(inner, tag);
        if (!marker) return null;
        const num = (part: string) =>
          Number(xmlText(marker.inner, part) ?? 0) || 0;
        return {
          col: num("col"),
          colOff: num("colOff") / EMU_PER_PX,
          row: num("row"),
          rowOff: num("rowOff") / EMU_PER_PX,
        };
      };
      const from = pos("from");
      if (!from) return;
      const to = pos("to");
      const size = xmlTags(inner, "ext")
        .map(({ attrs }) => [Number(attrs.cx), Number(attrs.cy)])
        .filter(([cx, cy]) => cx > 0 && cy > 0)
        .pop();
      out.set(name.toUpperCase(), {
        r: from.row,
        c: from.col,
        offsetX: Math.round(from.colOff),
        offsetY: Math.round(from.rowOff),
        width: size ? Math.round(size[0] / EMU_PER_PX) : undefined,
        height: size ? Math.round(size[1] / EMU_PER_PX) : undefined,
        toR: to?.row,
        toC: to?.col,
      });
    }
  );
  return out;
}

/** The `<slicer>` elements of a slicers part. */
export function readSlicerPart(xml: string) {
  return xmlTags(xml, "slicer")
    .map(({ attrs }) => attrs)
    .filter((a) => a.name && a.cache);
}
