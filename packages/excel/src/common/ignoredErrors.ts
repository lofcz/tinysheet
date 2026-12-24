/**
 * Error indicators switched off for a cell (Ignore Error):
 * `<ignoredErrors>` (ECMA-376 Part 1, 18.3.1.50) <-> `cell.ie`.
 */
import type { ErrorRuleKey } from "@lofcz/tinysheet-core";
import type { SheetExportContext } from "../ToExcel/buildWorkbook";
import { cellRectangles } from "../ToExcel/ExcelValidation";
import { insertWorksheetElement } from "../ToExcel/xlsxParts";
import { isXmlTrue, xmlElement, xmlTags } from "../ToFortuneSheet/xmlScan";
import { sourceRangeLookup } from "../parse/sourceRanges";
import { cellAddress } from "./formulaText";
import { getcellrange } from "./method";

const RULES: [string, ErrorRuleKey][] = [
  ["evalError", "evaluationError"],
  ["formula", "inconsistentFormula"],
  ["formulaRange", "omitsCells"],
  ["unlockedFormula", "unlockedFormula"],
  ["emptyCellReference", "emptyCellRef"],
  ["numberStoredAsText", "numberAsText"],
];

/** The rules ignored in a cell of a worksheet part; null when there are none. */
export function ignoredErrorLookup(xml: string) {
  const element = xmlElement(xml, "ignoredErrors");
  if (!element) return null;
  const ranges = RULES.map(() => [] as Parameters<typeof sourceRangeLookup>[0]);
  xmlTags(element.inner, "ignoredError").forEach(({ attrs }) => {
    const areas = (attrs.sqref ?? "").split(/\s+/).flatMap((ref) => {
      const area = ref ? getcellrange(ref) : null;
      if (!area) return [];
      const [r, r2] = area.row;
      const [c, c2] = area.column;
      return [{ r, c, rs: r2 - r + 1, cs: c2 - c + 1 }];
    });
    RULES.forEach(([name], i) => {
      if (isXmlTrue(attrs[name])) areas.forEach((area) => ranges[i].push(area));
    });
  });
  const lookups = RULES.flatMap(([, rule], i) =>
    ranges[i].length ? [{ rule, at: sourceRangeLookup(ranges[i]) }] : []
  );
  return (r: number, c: number) => {
    const rules = lookups.filter(({ at }) => at(r, c)).map(({ rule }) => rule);
    return rules.length ? rules : null;
  };
}

export function writeIgnoredErrors(ctx: SheetExportContext) {
  const groups = new Map<string, [number, number][]>();
  ctx.data.forEach((row, r) =>
    row?.forEach((cell, c) => {
      if (!Array.isArray(cell?.ie)) return;
      const attrs = RULES.filter(([, rule]) => cell.ie.includes(rule))
        .map(([name]) => ` ${name}="1"`)
        .join("");
      if (!attrs) return;
      const cells = groups.get(attrs);
      if (cells) cells.push([r, c]);
      else groups.set(attrs, [[r, c]]);
    })
  );
  if (groups.size === 0) return;
  const errors = [...groups].map(([attrs, cells]) => {
    const sqref = cellRectangles(cells)
      .map(({ r1, c1, r2, c2 }) => {
        const first = cellAddress(r1, c1);
        const last = cellAddress(r2, c2);
        return first === last ? first : `${first}:${last}`;
      })
      .join(" ");
    return `<ignoredError sqref="${sqref}"${attrs}/>`;
  });
  const element = `<ignoredErrors>${errors.join("")}</ignoredErrors>`;
  const fixups = (ctx.post.sheetXmlFixups ||= {});
  (fixups[ctx.worksheet.id] ||= []).push((xml) =>
    insertWorksheetElement(xml, "ignoredErrors", element)
  );
}
