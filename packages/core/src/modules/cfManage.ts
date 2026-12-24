import _ from "lodash";
import type { Context } from "../context";
import type { Sheet, SingleRange } from "../types";
import { getSheetIndex } from "../utils";
import type {
  CFColorScaleStop,
  CFDataBar,
  CFIconSet,
  CFRule,
  CFStyle,
} from "./cfTypes";
import { cfFormulaCell, cleanCFRanges, cfRangesIntersect } from "./cfRules";
import { checkProtection } from "./protection";
import { shiftCFFormula } from "./cfFormula";
import { createSheetLookup, rewriteFormula } from "./refAdjust";
import { LineDeletion, lineAfter, nextLineLeft } from "./lineChanges";
import type { ReferenceChange } from "./refAdjust";

/*
 * Editing conditional-formatting rules. Every function mutates `ctx` and is
 * meant to run inside `setContext`, so each edit is one undo step (the rules
 * live in `luckysheetfile[i].luckysheet_conditionformat_save`, which the
 * history records).
 *
 * Indexes are array indexes: the last rule has the highest priority.
 */

function sheetIndexOf(ctx: Context, sheetId?: string) {
  return getSheetIndex(ctx, sheetId ?? ctx.currentSheetId);
}

function canFormatSheet(ctx: Context, sheetId = ctx.currentSheetId) {
  if (ctx.allowEdit === false) return false;
  return checkProtection(ctx, "formatCells", null, sheetId);
}

export function getCFRules(ctx: Context, sheetId?: string): CFRule[] {
  const i = sheetIndexOf(ctx, sheetId);
  if (i == null) return [];
  return (ctx.luckysheetfile[i].luckysheet_conditionformat_save ??
    []) as CFRule[];
}

/** Replace the rule list of a sheet (the Manage Rules dialog's OK). */
export function setCFRules(ctx: Context, rules: CFRule[], sheetId?: string) {
  if (!canFormatSheet(ctx, sheetId)) return false;
  const i = sheetIndexOf(ctx, sheetId);
  if (i == null) return false;
  ctx.luckysheetfile[i].luckysheet_conditionformat_save = _.cloneDeep(rules);
  return true;
}

/** Add a rule with the highest priority. Returns its index or -1. */
export function addCFRule(ctx: Context, rule: CFRule, sheetId?: string) {
  if (!canFormatSheet(ctx, sheetId)) return -1;
  const i = sheetIndexOf(ctx, sheetId);
  if (i == null) return -1;
  const file = ctx.luckysheetfile[i];
  if (!file.luckysheet_conditionformat_save) {
    file.luckysheet_conditionformat_save = [];
  }
  const copy = _.cloneDeep(rule);
  copy.cellrange = cleanCFRanges(copy.cellrange);
  file.luckysheet_conditionformat_save.push(copy);
  return file.luckysheet_conditionformat_save.length - 1;
}

export function updateCFRule(
  ctx: Context,
  index: number,
  rule: CFRule,
  sheetId?: string
) {
  if (!canFormatSheet(ctx, sheetId)) return false;
  const rules = getCFRules(ctx, sheetId);
  if (index < 0 || index >= rules.length) return false;
  const copy = _.cloneDeep(rule);
  copy.cellrange = cleanCFRanges(copy.cellrange);
  rules[index] = copy;
  return true;
}

export function deleteCFRule(ctx: Context, index: number, sheetId?: string) {
  if (!canFormatSheet(ctx, sheetId)) return false;
  const rules = getCFRules(ctx, sheetId);
  if (index < 0 || index >= rules.length) return false;
  rules.splice(index, 1);
  return true;
}

/**
 * Move a rule by `delta` places in priority (+1 = higher priority, i.e.
 * towards the end of the array). Returns the new index.
 */
export function moveCFRule(
  ctx: Context,
  index: number,
  delta: number,
  sheetId?: string
) {
  if (!canFormatSheet(ctx, sheetId)) return index;
  const rules = getCFRules(ctx, sheetId);
  const to = Math.max(0, Math.min(rules.length - 1, index + delta));
  if (index < 0 || index >= rules.length || to === index) return index;
  const [rule] = rules.splice(index, 1);
  rules.splice(to, 0, rule);
  return to;
}

/** `a` minus `b` as up to four rectangles. */
export function subtractCFRange(a: SingleRange, b: SingleRange): SingleRange[] {
  if (!cfRangesIntersect(a, b)) return [a];
  const out: SingleRange[] = [];
  const [ar1, ar2] = a.row;
  const [ac1, ac2] = a.column;
  const r1 = Math.max(ar1, b.row[0]);
  const r2 = Math.min(ar2, b.row[1]);
  if (ar1 < r1) out.push({ row: [ar1, r1 - 1], column: [ac1, ac2] });
  if (r2 < ar2) out.push({ row: [r2 + 1, ar2], column: [ac1, ac2] });
  if (ac1 < b.column[0]) {
    out.push({ row: [r1, r2], column: [ac1, b.column[0] - 1] });
  }
  if (b.column[1] < ac2) {
    out.push({ row: [r1, r2], column: [b.column[1] + 1, ac2] });
  }
  return out;
}

/** Array indexes of the rules whose applies-to meets `ranges`. */
export function cfRulesInRanges(
  ctx: Context,
  ranges: SingleRange[],
  sheetId?: string
) {
  const rules = getCFRules(ctx, sheetId);
  const out: number[] = [];
  rules.forEach((rule, i) => {
    if (
      (rule.cellrange ?? []).some((a) =>
        ranges.some((b) => cfRangesIntersect(a, b))
      )
    ) {
      out.push(i);
    }
  });
  return out;
}

/**
 * `rule` applied to other ranges, with its formulas rewritten for the top left
 * cell of those.
 */
export function moveCFRuleTo(rule: CFRule, cellrange: SingleRange[]): CFRule {
  const known = !!rule.cellrange?.length && cellrange.length > 0;
  const from = cfFormulaCell(rule.cellrange ?? []);
  const to = cfFormulaCell(cellrange);
  const dr = known ? to.r - from.r : 0;
  const dc = known ? to.c - from.c : 0;
  if ((dr === 0 && dc === 0) || !rule.conditionValue) {
    return { ...rule, cellrange };
  }
  const conditionValue = rule.conditionValue.map((value) => {
    if (typeof value !== "string") return value;
    return value.trim().startsWith("=") || rule.conditionName === "formula"
      ? shiftCFFormula(value, dr, dc)
      : value;
  });
  return { ...rule, cellrange, conditionValue };
}

/** The rules without the cells of `cut`, except those in `keep`. */
export function subtractCFRules(
  rules: CFRule[],
  cut: SingleRange[],
  keep: SingleRange[] = []
): CFRule[] {
  const next: CFRule[] = [];
  rules.forEach((rule) => {
    const before = cleanCFRanges(rule.cellrange);
    let ranges = before;
    cut.forEach((range) => {
      ranges = _.flatMap(ranges, (r) => subtractCFRange(r, range));
    });
    if (_.isEqual(ranges, before)) {
      next.push(rule);
      return;
    }
    before.forEach((a) =>
      keep.forEach((b) => {
        if (!cfRangesIntersect(a, b)) return;
        ranges.push({
          row: [Math.max(a.row[0], b.row[0]), Math.min(a.row[1], b.row[1])],
          column: [
            Math.max(a.column[0], b.column[0]),
            Math.min(a.column[1], b.column[1]),
          ],
        });
      })
    );
    if (ranges.length > 0) next.push(moveCFRuleTo(rule, ranges));
  });
  return next;
}

const isFormula = (value: unknown): value is string =>
  typeof value === "string" && value.trim().startsWith("=");

/**
 * The formulas of a rule are written for its first cell. When that cell or one
 * it refers to is deleted, they are rewritten for another cell of the rule,
 * which keeps its references, and then for the first cell left. To be called
 * before the references are adjusted; the function returned puts the formulas
 * in place afterwards. `lines` are the deleted rows or columns, `band` the
 * columns or rows of deleted cells.
 */
export function keepCFFormulas(
  ctx: Context,
  file: Sheet,
  change: ReferenceChange,
  axis: "row" | "column",
  lines: LineDeletion,
  band?: [number, number]
) {
  const across = axis === "row" ? "column" : "row";
  const deletion = { ...lines, type: "delete" } as const;
  const rules = file.luckysheet_conditionformat_save as CFRule[] | undefined;
  const kept = new Map<number, any[]>();
  if (!rules?.some((rule) => _.some(rule.conditionValue, isFormula))) {
    return () => {};
  }
  const lookup = createSheetLookup(ctx.luckysheetfile, change);
  const rewrite = (values: any[]) =>
    values.map((value) =>
      isFormula(value) ? rewriteFormula(value, change, file.id!, lookup) : value
    );
  const shift = (values: any[], by: number) =>
    values.map((value) =>
      isFormula(value) && by !== 0
        ? shiftCFFormula(
            value,
            axis === "row" ? by : 0,
            axis === "column" ? by : 0
          )
        : value
    );
  const lost = (values: any[]) =>
    _.sumBy(values, (value) => `${value}`.split("#REF!").length);
  rules.forEach((rule, i) => {
    const values = rule.conditionValue;
    if (!_.some(values, isFormula)) return;
    const ranges = cleanCFRanges(rule.cellrange);
    if (
      band &&
      ranges.some((g) => g[across][0] < band[0] || g[across][1] > band[1])
    ) {
      return;
    }
    const from = Math.min(...ranges.map((g) => g[axis][0]));
    const isDeleted = lineAfter(deletion, from) == null;
    if (!isDeleted && lost(rewrite(values!)) === lost(values!)) return;
    const left = ranges.flatMap(({ [axis]: [a, b] }) => {
      const ends = [nextLineLeft(lines, a, 1), nextLineLeft(lines, b, -1)];
      return ends[0] <= ends[1] ? ends : [];
    });
    if (left.length === 0) return;
    const moved = (line: number) => lineAfter(deletion, line)!;
    const first = Math.min(...left);
    const results = [first, Math.max(...left)].map((line) =>
      shift(rewrite(shift(values!, line - from)), moved(first) - moved(line))
    );
    kept.set(i, _.minBy(results, lost)!);
    rule.conditionValue = [];
  });
  return () =>
    kept.forEach((values, i) => {
      file.luckysheet_conditionformat_save![i].conditionValue = values;
    });
}

/**
 * Excel's "Clear Rules": from the selected cells (the selection is cut out
 * of every applies-to range) or from the entire sheet.
 */
export function clearCFRules(
  ctx: Context,
  scope: "selection" | "sheet",
  sheetId?: string
) {
  if (!canFormatSheet(ctx, sheetId)) return false;
  const i = sheetIndexOf(ctx, sheetId);
  if (i == null) return false;
  const file = ctx.luckysheetfile[i];
  if (scope === "sheet") {
    file.luckysheet_conditionformat_save = [];
    return true;
  }
  file.luckysheet_conditionformat_save = subtractCFRules(
    (file.luckysheet_conditionformat_save ?? []) as CFRule[],
    cleanCFRanges(ctx.luckysheet_select_save)
  );
  return true;
}

function selectionRanges(ctx: Context) {
  return cleanCFRanges(ctx.luckysheet_select_save);
}

/* Rules for the toolbar galleries, applied to the selection */

export function addDataBarRule(ctx: Context, dataBar: CFDataBar) {
  return addCFRule(ctx, {
    type: "dataBar",
    cellrange: selectionRanges(ctx),
    format: [dataBar.color],
    dataBar,
  });
}

export function addColorScaleRule(ctx: Context, stops: CFColorScaleStop[]) {
  return addCFRule(ctx, {
    type: "colorGradation",
    cellrange: selectionRanges(ctx),
    format: stops.map((s) => s.color).reverse(),
    colorScale: { stops },
  });
}

export function addIconSetRule(ctx: Context, iconSet: CFIconSet) {
  return addCFRule(ctx, {
    type: "icons",
    cellrange: selectionRanges(ctx),
    iconSet,
  });
}

/** A highlight rule ("Format only cells that ...") on the selection. */
export function addHighlightRule(
  ctx: Context,
  conditionName: CFRule["conditionName"],
  conditionValue: any[],
  format: CFStyle,
  extra: Partial<CFRule> = {}
) {
  return addCFRule(ctx, {
    type: "default",
    cellrange: selectionRanges(ctx),
    conditionName,
    conditionValue,
    conditionRange: [],
    format,
    ...extra,
  });
}
