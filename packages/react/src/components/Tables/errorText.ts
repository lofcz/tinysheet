import { locale, tableToolsLocale } from "@lofcz/tinysheet-core";
import type { Context, TableError } from "@lofcz/tinysheet-core";

const ERROR_KEYS: Record<Exclude<TableError, "protected">, string> = {
  overlap: "errorOverlap",
  merged: "errorMerged",
  invalidRange: "errorInvalidRange",
  notFound: "errorNotFound",
  invalidName: "errorInvalidName",
  duplicateName: "errorDuplicateName",
  noRoom: "errorNoRoom",
  noRoomAbove: "errorNoRoomAbove",
};

/** Error text of a table error code; null when the user was told already. */
export function errorText(ctx: Context, err: TableError) {
  if (err === "protected") return null;
  const key = ERROR_KEYS[err];
  const texts = {
    ...locale(ctx).tables,
    ...tableToolsLocale(ctx),
  } as Record<string, unknown>;
  return typeof texts[key] === "string" ? texts[key] : key;
}
