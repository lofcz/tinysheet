/**
 * The names the sheets get in the file, and the references to the sheets
 * that could not keep theirs.
 */
import {
  adjustReferences,
  FormulaCache,
  occupiedCells,
  type Context,
  type Sheet,
} from "@lofcz/tinysheet-core";
import { xmlText } from "./xlsxParts";

/**
 * Excel sheet names: max 31 chars, none of : \ / ? * [ ], no apostrophe at
 * either end, not the reserved "History", unique.
 */
function excelSheetName(name: string, used: Set<string>) {
  let base = xmlText(
    xmlText(String(name ?? "Sheet"))
      .replace(/[:\\/?*[\]]/g, "_")
      .replace(/^'+/, "")
      .slice(0, 31)
  ).replace(/'+$/, "");
  if (!base.trim()) base = "Sheet";
  if (base.toLowerCase() === "history") base += "_";
  let candidate = base;
  let n = 2;
  while (used.has(candidate.toLowerCase())) {
    const suffix = ` (${n})`;
    candidate = xmlText(base.slice(0, 31 - suffix.length)) + suffix;
    n += 1;
  }
  used.add(candidate.toLowerCase());
  return candidate;
}

const copyCell = (cell: any) =>
  cell && typeof cell === "object" ? { ...cell } : cell;

function copyDeep(value: any): any {
  if (Array.isArray(value)) return value.map(copyDeep);
  if (value === null || typeof value !== "object") return value;
  const proto = Object.getPrototypeOf(value);
  if (proto !== Object.prototype && proto !== null) return value;
  return Object.fromEntries(
    Object.entries(value).map(([key, item]) => [key, copyDeep(item)])
  );
}

/** The sheet with cells and settings of its own, to rewrite references in. */
function copySheet(sheet: any, index: number) {
  const { data, ...rest } = sheet;
  const loaded = data?.length > 0;
  const { celldata, ...settings } = loaded
    ? { ...rest, celldata: undefined }
    : { ...rest, celldata: sheet.celldata };
  return {
    ...copyDeep(settings),
    id: sheet.id ?? `sheet-${index}`,
    ...(loaded
      ? { data: occupiedCells(data).map((row: any) => row?.map(copyCell)) }
      : {}),
    ...(celldata
      ? { celldata: celldata.map((d: any) => ({ ...d, v: copyCell(d.v) })) }
      : {}),
  };
}

/**
 * The sheets under the names the file gives them. `used` has the lower-case
 * names that are taken; the names given are added to it.
 */
export function withExcelSheetNames(sheets: any[], used: Set<string>): any[] {
  const names = sheets.map((sheet) => excelSheetName(sheet?.name, used));

  const lower = (sheet: any) => String(sheet?.name ?? "").toLowerCase();
  const count = new Map<string, number>();
  sheets.forEach((sheet) =>
    count.set(lower(sheet), (count.get(lower(sheet)) ?? 0) + 1)
  );
  const renamed = sheets.flatMap((sheet, i) =>
    sheet?.name && sheet.name !== names[i] ? [i] : []
  );
  if (renamed.length === 0)
    return sheets.map((sheet, i) =>
      sheet?.name === names[i]
        ? sheet
        : { ...copySheet(sheet ?? {}, i), name: names[i] }
    );
  const copies = sheets.map((sheet, i) => copySheet(sheet ?? {}, i));
  const context = {
    luckysheetfile: copies as Sheet[],
    formulaCache: new FormulaCache(),
  } as Context;
  const rename = (i: number, newName: string) => {
    // of several sheets with a name, references mean the first
    if (count.get(lower(sheets[i])) === 1)
      adjustReferences(context, {
        type: "renameSheet",
        sheetId: copies[i].id,
        oldName: copies[i].name,
        newName,
      });
    copies[i].name = newName;
  };
  // by way of names nobody has: a new name may be another sheet's old one
  renamed.forEach((i) => rename(i, `\uE000${i}`));
  renamed.forEach((i) => rename(i, names[i]));
  return copies;
}
