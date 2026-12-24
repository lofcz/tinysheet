/**
 * What a package may unfold to. The package reader refuses one of more than
 * 512 MB; the same bytes can still stand for far more in memory, when they are
 * millions of empty elements or one long formula shared by a column. The
 * limits lie beyond what Excel writes within those 512 MB.
 */
import type { Sheet } from "@lofcz/tinysheet-core";
import type { IuploadfileList } from "../common/ICommon";
import { ExcelImportError } from "./importError";

/** Elements of a part that is read as a whole (Excel has 65,490 formats). */
const MAX_ELEMENTS = 10_000_000;

/** Characters of the formulas that shared formulas stand for. */
const MAX_FORMULA_TEXT = 512 * 1024 * 1024;

/** Parts read piece by piece, or not at all. */
const LARGE_PARTS =
  /(?:^|\/)(?:worksheets\/[^/]*|sharedStrings|calcChain|pivotCacheRecords\d*|externalLink\d*)\.xml$/i;

const tooLarge = (what: string) =>
  new ExcelImportError(
    "too-large",
    `The workbook is too large to open (${what})`
  );

export function checkPartSizes(files: IuploadfileList) {
  for (const [path, xml] of Object.entries(files)) {
    // the shortest element is "<a/>"
    if (
      typeof xml !== "string" ||
      xml.length < MAX_ELEMENTS * 4 ||
      !/\.(?:xml|rels|vml)$/i.test(path) ||
      LARGE_PARTS.test(path)
    )
      continue;
    let count = 0;
    for (let at = xml.indexOf("<"); at >= 0; at = xml.indexOf("<", at + 1))
      if (xml.charCodeAt(at + 1) !== 0x2f) count += 1;
    if (count > MAX_ELEMENTS) throw tooLarge(`${path} has ${count} elements`);
  }
}

export function checkFormulaTexts(sheets: Sheet[]) {
  let length = 0;
  for (const sheet of sheets) {
    const { sharedFormulas } = sheet as { sharedFormulas?: string[] };
    if (!sharedFormulas?.length) continue;
    for (const { v } of sheet.celldata ?? []) {
      const shared = (v as { sharedFormula?: number[] } | null)?.sharedFormula;
      if (shared) length += sharedFormulas[shared[0]].length;
    }
  }
  if (length > MAX_FORMULA_TEXT)
    throw tooLarge(`its shared formulas are ${length} characters`);
}
