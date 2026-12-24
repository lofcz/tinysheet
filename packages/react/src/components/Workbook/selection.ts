import type { CellMatrix, SingleRange } from "@lofcz/tinysheet-core";
import _ from "lodash";

/**
 * The part of the ranges that lies in the sheet: a host or a file may select
 * cells past its end, which hold nothing to edit.
 */
export function selectionInside<T extends SingleRange>(
  ranges: T[] | undefined,
  data: CellMatrix | null | undefined
): T[] {
  const rows = data?.length ?? 0;
  const columns = data?.[0]?.length ?? 0;
  return (ranges ?? []).flatMap((range) => {
    const { row, column } = range;
    if (!(row[0] < rows && column[0] < columns)) return [];
    if ((row[1] ?? 0) < rows && (column[1] ?? 0) < columns) return [range];
    const { row_focus, column_focus } = range as {
      row_focus?: number;
      column_focus?: number;
    };
    const lastRow = Math.min(row[1] ?? row[0], rows - 1);
    const lastColumn = Math.min(column[1] ?? column[0], columns - 1);
    return [
      {
        ...range,
        row: [row[0], lastRow],
        column: [column[0], lastColumn],
        ...(row_focus == null
          ? null
          : { row_focus: _.clamp(row_focus, row[0], lastRow) }),
        ...(column_focus == null
          ? null
          : { column_focus: _.clamp(column_focus, column[0], lastColumn) }),
      },
    ];
  });
}
