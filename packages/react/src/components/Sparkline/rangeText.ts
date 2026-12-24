import {
  getSheetIndex,
  parseSparklineRange,
  sparklineRangeText,
} from "@lofcz/tinysheet-core";
import type { Context, SparklineGroup } from "@lofcz/tinysheet-core";

/** Bounding range text of the group's data (Excel's "Edit Group Data"). */
export function groupDataText(
  context: Context,
  group: SparklineGroup,
  sheetId: string
) {
  let sheet: string | null = null;
  let r1 = Infinity;
  let c1 = Infinity;
  let r2 = -Infinity;
  let c2 = -Infinity;
  let sameSheet = true;
  group.sparklines.forEach((s) => {
    const range = parseSparklineRange(context, s.f, sheetId);
    if (!range) return;
    if (sheet == null) sheet = range.sheetId;
    else if (sheet !== range.sheetId) sameSheet = false;
    r1 = Math.min(r1, range.row[0]);
    c1 = Math.min(c1, range.column[0]);
    r2 = Math.max(r2, range.row[1]);
    c2 = Math.max(c2, range.column[1]);
  });
  if (sheet == null || !sameSheet) return group.sparklines[0]?.f ?? "";
  const idx = getSheetIndex(context, sheet);
  const name =
    sheet !== sheetId && idx != null ? context.luckysheetfile[idx].name : null;
  return sparklineRangeText(name, r1, c1, r2, c2);
}

/** Bounding range text of the group's location cells. */
export function groupLocationText(group: SparklineGroup) {
  let r1 = Infinity;
  let c1 = Infinity;
  let r2 = 0;
  let c2 = 0;
  group.sparklines.forEach(({ r, c }) => {
    r1 = Math.min(r1, r);
    c1 = Math.min(c1, c);
    r2 = Math.max(r2, r);
    c2 = Math.max(c2, c);
  });
  return sparklineRangeText(null, r1, c1, r2, c2);
}
