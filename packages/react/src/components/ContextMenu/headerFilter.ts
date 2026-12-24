import _ from "lodash";
import {
  activeCellTable,
  Context,
  tableFilterRange,
} from "@lofcz/tinysheet-core";

type FilterMenu = Omit<
  NonNullable<Context["filterContextMenu"]>,
  "x" | "y" | "listBoxMaxHeight"
>;

const rowsOf = (entry: { rowhidden?: object } | null | undefined) =>
  _.keys(entry?.rowhidden).map(Number);

/**
 * The filter menu of the active cell (r, c), when it is a header cell with a
 * filter button: of its table, or of the sheet's AutoFilter.
 */
export function headerFilterMenu(
  ctx: Context,
  r: number,
  c: number
): { menu: FilterMenu; scope: Context["filterScope"] } | null {
  const table = activeCellTable(ctx)?.table;
  if (table && table.filterButton !== false && r === table.range.row[0]) {
    const { str, edr, stc, edc } = tableFilterRange(table);
    return {
      menu: {
        col: c,
        startRow: str,
        endRow: edr,
        startCol: stc,
        endCol: edc,
        hiddenRows: rowsOf(table.filters?.[c - stc]),
      },
      scope: { sheetId: ctx.currentSheetId, table: table.name },
    };
  }
  const range = ctx.luckysheet_filter_save;
  if (!range || r !== range.row[0]) return null;
  const [startCol, endCol] = range.column;
  if (c < startCol || c > endCol) return null;
  return {
    menu: {
      col: c,
      startRow: range.row[0],
      endRow: range.row[1],
      startCol,
      endCol,
      hiddenRows: rowsOf(ctx.filter?.[c - startCol]),
    },
    scope: undefined,
  };
}
