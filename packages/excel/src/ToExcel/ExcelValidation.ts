/**
 * Data validation export (TinySheet `sheet.dataVerification` -> Excel).
 *
 * TinySheet keeps one rule per cell (`"r_c"` keys); export groups equal
 * neighbouring rules back into ranges. Supported: dropdown (list or range),
 * checkbox (as a two-value list), number / integer / decimal, text length,
 * date, time, text contains / excludes / equals (as custom formulas) and custom
 * formulas (`type: "custom"`, value1 = formula). ID card / phone validity
 * has no Excel equivalent and is skipped.
 *
 * A rule applied to a range keeps the range's top-left cell as `anchor`;
 * its relative references (custom formula, list source, formula bounds) are
 * relative to that cell, as in Excel. The cells of each rule are written as
 * rectangles whose formulas are shifted from the anchor to the rectangle's
 * top-left cell (Excel reads a rule's formulas relative to that cell).
 * Error styles (stop / warning / information), error and input titles and
 * messages, and "ignore blank" are kept. A dropdown without the in-cell
 * arrow (`showDropdown: false`) gets Excel's inverted `showDropDown="1"`
 * from the "data-validation" zip post-processor.
 */
import type * as Xlsx from "@lofcz/ts-xlsx/core";
import { genarate } from "@lofcz/tinysheet-core";
import {
  cellAddress,
  shiftFormula,
  textLiteral,
  toExcelFormula,
} from "../common/formulaText";
import { validationListFormula } from "../common/validationLists";
import type { XlsxPostProcessInfo } from "./postProcess";
import type { XlsxPostProcessContext } from "./postProcessors";
import { isWritableFormula } from "./writableFormula";
import { setTagAttr, tagAttr } from "./xlsxParts";

const FEATURE = "data-validation";

export const DV_OPERATOR_TO_EXCEL: Record<string, string> = {
  between: "between",
  notBetween: "notBetween",
  equal: "equal",
  notEqualTo: "notEqual",
  moreThanThe: "greaterThan",
  lessThan: "lessThan",
  greaterOrEqualTo: "greaterThanOrEqual",
  lessThanOrEqualTo: "lessThanOrEqual",
  // date rules
  earlierThan: "lessThan",
  noEarlierThan: "greaterThanOrEqual",
  laterThan: "greaterThan",
  noLaterThan: "lessThanOrEqual",
};

const RANGE_RE =
  /^=?(?:(?:'[^']+'|[^!'"]+)!)?\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?$/;

/** Office's limits for the messages of a rule ([MS-OI29500] 18.3.1.32). */
const MAX_TITLE = 32;
const MAX_PROMPT = 255;
const MAX_ERROR = 224;

function clip(text: any, max: number) {
  const s = String(text);
  // never keep half of a surrogate pair
  return s.length > max ? s.slice(0, max).replace(/[\uD800-\uDBFF]$/, "") : s;
}

function needsTwo(operator: string) {
  return operator === "between" || operator === "notBetween";
}

const ERROR_STYLES = new Set(["stop", "warning", "information"]);

/**
 * A bound (value1 / value2): a formula ("=B1") as its text, or the number
 * Excel stores (dates and times as serials), read the way the editor does.
 */
function bound(v: any): number | string | null {
  const text = String(v ?? "").trim();
  if (text.startsWith("=") && text.length > 1) return text.slice(1);
  if (text === "") return null;
  const value = Number.isNaN(Number(text)) ? genarate(text)?.[2] : Number(text);
  return typeof value === "number" && Number.isFinite(value) ? value : null;
}

/**
 * The Excel rule for a TinySheet rule written at (r, c). `shift` moves the
 * rule's relative references by (dr, dc) first (from its anchor to r, c).
 * `post` takes the lists that are too long for a rule.
 */
export function getExcelValidation(
  item: any,
  r: number,
  c: number,
  shift: [number, number] = [0, 0],
  post?: XlsxPostProcessInfo
): Xlsx.DataValidation | null {
  if (!item?.type) return null;
  const moved = (text: string) =>
    toExcelFormula(
      shift[0] || shift[1] ? shiftFormula(text, shift[0], shift[1]) : text
    ).formula;
  const prompt = item.hintValue || item.hintText || undefined;
  const promptTitle = item.hintTitle || item.promptTitle || undefined;
  const base: any = {
    allowBlank: item.ignoreBlank !== false,
    showInputMessage: !!item.hintShow && !!(prompt || promptTitle),
    prompt: prompt && clip(prompt, MAX_PROMPT),
    showErrorMessage: !!item.prohibitInput,
    errorStyle: item.prohibitInput ? "stop" : undefined,
  };
  if (promptTitle) base.promptTitle = clip(promptTitle, MAX_TITLE);
  if (item.errorTitle) base.errorTitle = clip(item.errorTitle, MAX_TITLE);
  if (item.errorMessage) base.error = clip(item.errorMessage, MAX_ERROR);
  if (item.errorStyle && ERROR_STYLES.has(item.errorStyle)) {
    base.errorStyle = item.errorStyle;
    base.showErrorMessage = true;
  }
  const operator = DV_OPERATOR_TO_EXCEL[item.type2] || "between";
  const self = cellAddress(r, c);

  switch (item.type) {
    case "any":
      return base.showInputMessage ? { ...base, type: "none" } : null;
    case "dropdown": {
      const v = String(item.value1 ?? "").trim();
      let formula: string | null;
      if (v.startsWith("=") && v.length > 1) formula = moved(v.slice(1));
      else if (RANGE_RE.test(v)) formula = moved(v);
      else formula = validationListFormula(String(item.value1 ?? ""), post);
      if (formula == null) return null;
      const dv: any = { ...base, type: "list", formulae: [formula] };
      // Keep rules with and without the arrow
      // apart when it merges equal neighbouring rules
      if (item.showDropdown === false) dv.showDropDown = true;
      return dv;
    }
    case "checkbox": {
      const list = validationListFormula(
        `${item.value1 ?? ""},${item.value2 ?? ""}`,
        post
      );
      return list == null ? null : { ...base, type: "list", formulae: [list] };
    }
    case "number":
    case "number_decimal":
    case "number_integer":
    case "date":
    case "time":
    case "text_length": {
      const types: Record<string, Xlsx.DataValidation["type"]> = {
        number_integer: "whole",
        text_length: "textLength",
        date: "date",
        time: "time",
      };
      const type = types[item.type] ?? "decimal";
      const formulae: (number | string)[] = [];
      // [MS-XLSX] CT_DataValidation: every operand of the operator must exist
      for (const value of [item.value1, item.value2].slice(
        0,
        needsTwo(operator) ? 2 : 1
      )) {
        const b = bound(value);
        if (b == null) return null;
        formulae.push(typeof b === "string" ? moved(b) : b);
      }
      return { ...base, type, operator, formulae };
    }
    case "text_content": {
      // the editor's rules tell capitals from small letters, as FIND and
      // EXACT do; SEARCH and = do not
      const text = textLiteral(String(item.value1 ?? ""));
      let formula: string;
      if (item.type2 === "exclude") formula = `ISERROR(FIND(${text},${self}))`;
      else if (item.type2 === "equal") formula = `EXACT(${self},${text})`;
      else formula = `ISNUMBER(FIND(${text},${self}))`;
      return { ...base, type: "custom", formulae: [formula] };
    }
    case "custom": {
      const formula = String(item.value1 ?? "").replace(/^=/, "");
      if (!formula) return null;
      return { ...base, type: "custom", formulae: [moved(formula)] };
    }
    default:
      return null;
  }
}

type Rect = { r1: number; c1: number; r2: number; c2: number };

/** Cover a set of cells ("r_c" keys) with rectangles, top to bottom. */
export function cellRectangles(cells: [number, number][]): Rect[] {
  const key = (r: number, c: number) => `${r}_${c}`;
  const free = new Set(cells.map(([r, c]) => key(r, c)));
  const sorted = cells.slice().sort((a, b) => a[0] - b[0] || a[1] - b[1]);
  const rects: Rect[] = [];
  sorted.forEach(([r, c]) => {
    if (!free.has(key(r, c))) return;
    let c2 = c;
    while (free.has(key(r, c2 + 1))) c2 += 1;
    let r2 = r;
    const rowFree = (row: number) => {
      for (let x = c; x <= c2; x += 1) if (!free.has(key(row, x))) return false;
      return true;
    };
    while (rowFree(r2 + 1)) r2 += 1;
    for (let y = r; y <= r2; y += 1) {
      for (let x = c; x <= c2; x += 1) free.delete(key(y, x));
    }
    rects.push({ r1: r, c1: c, r2, c2 });
  });
  return rects;
}

export function setDataValidations(
  sheet: any,
  worksheet: Xlsx.Worksheet,
  post?: XlsxPostProcessInfo
) {
  const rules = sheet?.dataVerification;
  if (!rules) return;
  // cells sharing a rule (same settings, same anchor) are written together
  const groups = new Map<string, { item: any; cells: [number, number][] }>();
  Object.keys(rules).forEach((key) => {
    const [r, c] = key.split("_").map(Number);
    const item = rules[key];
    if (!Number.isInteger(r) || !Number.isInteger(c) || !item) return;
    const id = JSON.stringify(item);
    let group = groups.get(id);
    if (!group) {
      group = { item, cells: [] };
      groups.set(id, group);
    }
    group.cells.push([r, c]);
  });
  groups.forEach(({ item, cells }) => {
    const { anchor } = item;
    cellRectangles(cells).forEach((rect) => {
      const shift: [number, number] =
        anchor && Number.isInteger(anchor.r) && Number.isInteger(anchor.c)
          ? [rect.r1 - anchor.r, rect.c1 - anchor.c]
          : [0, 0];
      const dv = getExcelValidation(item, rect.r1, rect.c1, shift, post);
      if (!dv) return;
      const formulas = (dv as { formulae?: unknown[] }).formulae ?? [];
      if (
        formulas.some(
          (f) => typeof f === "string" && !isWritableFormula(f, post)
        )
      )
        return;
      if ((dv as any).showDropDown && post) {
        const features = (post.features ||= {});
        const hidden = (features[FEATURE] ||= { hiddenDropdowns: {} })
          .hiddenDropdowns as Record<number, string[]>;
        (hidden[worksheet.id] ||= []).push(cellAddress(rect.r1, rect.c1));
      }
      worksheet.addDataValidation(
        `${cellAddress(rect.r1, rect.c1)}:${cellAddress(rect.r2, rect.c2)}`,
        { ...dv, suppressDropDown: !!(dv as any).showDropDown }
      );
    });
  });
}

/**
 * Zip post-processor: `showDropDown="1"` (Excel's name for "hide the
 * in-cell dropdown arrow") on the list rules recorded while writing.
 */
export async function markHiddenDropdowns(ctx: XlsxPostProcessContext) {
  const hidden: Record<number, string[]> | undefined =
    ctx.post.features?.[FEATURE]?.hiddenDropdowns;
  if (!hidden) return;
  await Promise.all(
    Object.entries(hidden).map(async ([id, cells]) => {
      const path = `xl/worksheets/sheet${id}.xml`;
      const xml = await ctx.readText(path);
      if (xml == null || cells.length === 0) return;
      const wanted = new Set(cells);
      const out = xml.replace(/<dataValidation\b[^>]*>/g, (tag) => {
        if (tagAttr(tag, "type") !== "list") return tag;
        const first = (tagAttr(tag, "sqref") ?? "").split(/\s+/)[0];
        const topLeft = first.split(":")[0].replace(/\$/g, "");
        return wanted.has(topLeft) ? setTagAttr(tag, "showDropDown", "1") : tag;
      });
      if (out !== xml) ctx.writeText(path, out);
    })
  );
}
