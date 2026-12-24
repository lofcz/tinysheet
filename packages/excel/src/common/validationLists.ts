/**
 * Dropdown lists too long to be written into their rule.
 *
 * Excel takes a list of up to 255 characters inside a validation rule
 * (Validation.Add, Formula1) and any range of cells. TinySheet has no such
 * limit, so longer lists are exported as cells of a very hidden sheet, one
 * below the other in column A, and the rule refers to them. The import reads
 * them back into the rule and leaves the sheet out.
 */
import type * as Xlsx from "@lofcz/ts-xlsx/core";
import type { Sheet } from "@lofcz/tinysheet-core";
import type { WorkbookExportContext } from "../ToExcel/buildWorkbook";
import type { XlsxPostProcessInfo } from "../ToExcel/postProcess";

const FEATURE = "validation-lists";
const SHEET_NAME = "_TinySheetLists";
const SHEET_NAME_RE = /^_TinySheetLists\d*$/;

/** Longest list Excel takes inside a rule. */
const MAX_INLINE_LIST = 255;

type ListSheet = {
  name: string;
  /** Items of all lists, in row order. */
  items: string[];
  /** Reference of each list written so far. */
  references: Map<string, string>;
};

/** The name for the lists' sheet next to sheets of these names. */
function listSheetName(sheetNames: string[]) {
  const used = new Set(sheetNames.map((name) => String(name).toLowerCase()));
  let name = SHEET_NAME;
  for (let n = 2; used.has(name.toLowerCase()); n += 1)
    name = `${SHEET_NAME}${n}`;
  return name;
}

export function isListSheetName(name: string | undefined) {
  return SHEET_NAME_RE.test(name ?? "");
}

export function prepareValidationLists(
  post: XlsxPostProcessInfo,
  sheetNames: string[]
) {
  const name = listSheetName(sheetNames);
  const lists: ListSheet = { name, items: [], references: new Map() };
  (post.features ||= {})[FEATURE] = lists;
  return name;
}

/** formula1 of a rule choosing from "a,b,c"; null when there is no item. */
export function validationListFormula(
  list: string,
  post?: XlsxPostProcessInfo
): string | null {
  const quoted = `"${list.replace(/"/g, '""')}"`;
  if (quoted.length - 2 <= MAX_INLINE_LIST) return quoted;
  const lists: ListSheet | undefined = post?.features?.[FEATURE];
  if (!lists) return null;
  let reference = lists.references.get(list);
  if (!reference) {
    // blank cells in the source would make Excel accept any input
    const items = list
      .split(",")
      .map((item) => item.trim())
      .filter((item) => item !== "");
    if (items.length === 0) return null;
    const first = lists.items.length + 1;
    items.forEach((item) => lists.items.push(item));
    reference = `${lists.name}!$A$${first}:$A$${lists.items.length}`;
    lists.references.set(list, reference);
  }
  return reference;
}

/** An item as the value Excel makes of the same text typed into a cell. */
function itemValue(item: string): Xlsx.CellValue {
  if (item === "TRUE" || item === "FALSE") return item === "TRUE";
  const number = Number(item);
  return Number.isFinite(number) && String(number) === item ? number : item;
}

/** Workbook writer: the sheet with the lists, after all others. */
export function writeValidationLists(ctx: WorkbookExportContext) {
  const lists: ListSheet | undefined = ctx.post.features?.[FEATURE];
  if (!lists?.items.length) return;
  const worksheet = ctx.workbook.addWorksheet(lists.name, {
    state: "veryHidden",
  });
  lists.items.forEach((item, i) => {
    worksheet.getCell(`A${i + 1}`).value = itemValue(item);
  });
}

const REFERENCE_RE = /^=?'?(\w+)'?!\$A\$(\d+)(?::\$A\$(\d+))?$/;

/**
 * Put the lists of the list sheet back into the rules that refer to it.
 * Returns the sheets without it. `read` gives the value of a cell in its
 * column A (0-based row).
 */
export function restoreValidationLists(
  sheets: Sheet[],
  read: (sheet: Sheet, row: number) => unknown
): Sheet[] {
  const sources = new Map(
    sheets
      .filter((sheet) => sheet.hide === 1 && isListSheetName(sheet.name))
      .map((sheet) => [sheet.name, sheet])
  );
  if (sources.size === 0) return sheets;
  const restored = new Map<string, string>();
  const used = new Set<string>();
  sheets.forEach((sheet) => {
    Object.values<any>(sheet.dataVerification ?? {}).forEach((rule) => {
      if (rule?.type !== "dropdown") return;
      const reference = REFERENCE_RE.exec(String(rule.value1 ?? ""));
      const source = reference && sources.get(reference[1]);
      if (!source) return;
      let list = restored.get(reference[0]);
      if (list == null) {
        const items: string[] = [];
        const last = Number(reference[3] ?? reference[2]);
        for (let row = Number(reference[2]) - 1; row < last; row += 1) {
          const value = read(source, row);
          if (value == null) break;
          items.push(
            typeof value === "boolean"
              ? String(value).toUpperCase()
              : String(value)
          );
        }
        list = items.join(",");
        restored.set(reference[0], list);
      }
      rule.value1 = list;
      used.add(source.name);
    });
  });
  const rest = sheets.filter((sheet) => !used.has(sheet.name));
  if (rest.length < sheets.length)
    rest.forEach((sheet, order) => {
      sheet.order = order;
    });
  return rest;
}
