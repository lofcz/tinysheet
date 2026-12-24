/**
 * What Excel accepts in a formula of a file. It repairs a workbook, or
 * refuses it, for an empty formula, one over 8,192 characters, one it cannot
 * parse and one that refers to a sheet or a workbook the file does not have.
 */
import { FormulaCache } from "@lofcz/tinysheet-core";
import { referencedSheets } from "../common/formulaText";
import type { XlsxPostProcessInfo } from "./postProcess";

/** Excel's limit for the contents of a formula. */
const MAX_FORMULA_TEXT = 8192;

let parser: any;

/** The parser of the editor's formulas (created on first use). */
export function formulaParser() {
  parser ??= new FormulaCache().parser;
  return parser;
}

export function isSyntaxError(formula: string) {
  try {
    formulaParser().getAst(formula.trim().replace(/^=/, ""));
    return false;
  } catch {
    return true;
  }
}

export function isWritableFormula(
  formula: string,
  post?: XlsxPostProcessInfo
): boolean {
  const text = formula.trim().replace(/^=/, "");
  if (text.trim() === "" || text.length > MAX_FORMULA_TEXT) return false;
  const known = post?.sheetNames;
  if (!known || !text.includes("!")) return true;
  const { names, external } = referencedSheets(text);
  if (external && !post.externalReferences) return false;
  return names.every((name) => known.has(name.toLowerCase()));
}
