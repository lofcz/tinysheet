import { worksheetSourceCell, type WorksheetSource } from "@lofcz/ts-xlsx/xlsx";

/** A cell of one plain text or without content; other cells do not match. */
const TEXT_CELL =
  /^<c\b([^>]*?)(?:\/>|>(?:<is><t(?:\s[^>]*)?>([^<&\r\n]*)<\/t><\/is>|<v>([^<&\r\n]*)<\/v>)?<\/c>)\s*$/;

/**
 * Reads the text of a cell from its XML, for searches through a whole sheet:
 * null for a cell without content, undefined when only the decoded cell tells
 * (numbers, dates, formulas, rich text). `decode` is asked once for a shared
 * string.
 */
export function sourceTextReader(
  source: WorksheetSource,
  decode: (r: number, c: number) => any
) {
  const shared = new Map<string, string | undefined>();
  return (r: number, c: number): string | null | undefined => {
    const xml = worksheetSourceCell(source, r + 1, c + 1);
    if (!xml) return null;
    const match = TEXT_CELL.exec(xml);
    if (!match) return undefined;
    const [, attrs, inline, value] = match;
    if (inline === undefined && value === undefined) return null;
    const type = /\st="(\w+)"/.exec(attrs)?.[1];
    if (type === "s" && value) {
      if (!shared.has(value)) {
        const cell = decode(r, c);
        shared.set(
          value,
          typeof cell?.v === "string" && cell.m === cell.v ? cell.v : undefined
        );
      }
      return shared.get(value);
    }
    const text =
      type === "inlineStr" ? inline : type === "str" ? value : undefined;
    // (_xHHHH_ is an escaped character)
    return text?.includes("_x") ? undefined : text;
  };
}
