import { Context, getSheetIndex } from "@lofcz/tinysheet-core";

const SHEET_PREFIX = /(?:'((?:[^']|'')+)'|([^\s,;:!'=]+))!/g;

/** Whether one of the references typed names another sheet than `sheetId`. */
export function namesOtherSheet(
  context: Context,
  sheetId: string,
  text: string
) {
  const index = getSheetIndex(context, sheetId);
  const own = index == null ? "" : context.luckysheetfile[index].name;
  return Array.from(text.matchAll(SHEET_PREFIX)).some(
    ([, quoted, plain]) =>
      (quoted?.replace(/''/g, "'") ?? plain).toLowerCase() !== own.toLowerCase()
  );
}
