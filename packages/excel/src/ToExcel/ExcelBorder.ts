/**
 * Cell borders (`config.borderInfo` -> `<border>`), as the editor draws them.
 */
import type * as Xlsx from "@lofcz/ts-xlsx/core";
import {
  getBorderInfoComputeRange,
  type Context,
  type Sheet,
} from "@lofcz/tinysheet-core";
import { cellAddress } from "../common/formulaText";
import { colorToArgb } from "../common/units";

type BorderLine = { style?: string | number; color?: string } | null;

const BORDER_STYLES: Record<number, Xlsx.BorderStyle> = {
  1: "thin",
  2: "hair",
  3: "dotted",
  4: "dashed",
  5: "dashDot",
  6: "dashDotDot",
  7: "double",
  8: "medium",
  9: "mediumDashed",
  10: "mediumDashDot",
  11: "mediumDashDotDot",
  12: "slantDashDot",
  13: "thick",
};

function borderEdge(line: BorderLine | undefined) {
  const style = line && BORDER_STYLES[Number(line.style)];
  if (!style) return undefined;
  return { style, color: { argb: colorToArgb(line.color) ?? "FF000000" } };
}

/** Size of an unloaded sheet's grid when it names none (as core loads it). */
const DEFAULT_ROWS = 84;
const DEFAULT_COLUMNS = 60;

export function setBorder(sheet: Sheet, worksheet: Xlsx.Worksheet) {
  const { config, data } = sheet ?? {};
  if (!config || !data) return;
  // cells read from celldata end at the last cell, the grid does not
  const sized = Number(sheet.row) > 0 && Number(sheet.column) > 0;
  const rows = Math.max(data.length, sized ? sheet.row! : DEFAULT_ROWS);
  const columns = data.reduce(
    (count, row) => Math.max(count, row?.length ?? 0),
    sized ? sheet.column! : DEFAULT_COLUMNS
  );
  /** Borders that imported cells have themselves. */
  const own: any[] = [];
  if (config.sourceBorders)
    data.forEach((row, r) =>
      row?.forEach((cell: any, c) => {
        if (cell?.sourceBorder)
          own.push({
            rangeType: "cell",
            value: { ...cell.sourceBorder, row_index: r, col_index: c },
          });
      })
    );
  const borderInfo = own.concat(
    (config.borderInfo ?? []).filter(
      (entry: any) => entry && (entry.rangeType !== "cell" || entry.value)
    )
  );
  // a hidden row keeps its borders, it only does not show them
  const drawn = {
    id: "sheet",
    data,
    config: {
      ...config,
      borderInfo,
      sourceBorders: undefined,
      rowhidden: undefined,
      colhidden: undefined,
    },
  };
  const borders = getBorderInfoComputeRange(
    { luckysheetfile: [drawn] } as unknown as Context,
    0,
    rows - 1,
    0,
    columns - 1,
    drawn.id
  );
  Object.entries(borders).forEach(([key, lines]) => {
    const [row, column] = key.split("_").map(Number);
    const border: Record<string, any> = {};
    const edges = {
      top: lines.t,
      right: lines.r,
      bottom: lines.b,
      left: lines.l,
      // one style for both diagonals of a cell
      diagonal: lines.s ?? lines.u,
    };
    Object.entries(edges).forEach(([name, line]) => {
      const edge = borderEdge(line);
      if (edge) border[name] = edge;
    });
    if (border.diagonal) {
      if (lines.s) border.diagonalDown = true;
      if (lines.u) border.diagonalUp = true;
    }
    worksheet.getCell(cellAddress(row, column)).border = border;
  });
}
