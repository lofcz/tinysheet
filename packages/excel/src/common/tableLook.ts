import { tableCellFormatter, type SheetTable } from "@lofcz/tinysheet-core";

const sameColor = (a: string | undefined, b: string | undefined) =>
  (a ?? "").toUpperCase() === (b ?? "").toUpperCase();

/**
 * A table's look for the cells of a file. Excel draws it below what a cell
 * sets itself: its fill, bold, and a font colour other than the one of the
 * workbook's Normal style.
 */
export function importedTableFormatter(
  table: SheetTable,
  normalColor: string | undefined
): ReturnType<typeof tableCellFormatter> {
  const format = tableCellFormatter(table);
  return (r, c, cell) => {
    const { bg, fc, bl } = cell;
    const out = format(r, c, cell);
    if (bg != null) out.bg = bg;
    if (fc != null && !sameColor(fc, normalColor)) out.fc = fc;
    if (bl === 1) out.bl = 1;
    return out;
  };
}
