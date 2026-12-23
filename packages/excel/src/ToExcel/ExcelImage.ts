import type * as Xlsx from "@lofcz/ts-xlsx/core";
import { pixelToCell } from "../chart/exportXlsx";

const EMU_PER_PX = 9525;
const MAX_ROWS = 1048576;
const MAX_COLUMNS = 16384;

const DATA_IMAGE_RE = /^data:image\/([a-z0-9.+-]+)(?:;[a-z0-9=.+-]+)*;base64,/i;

/** Bytes and file kind of a base64 image data URL, null for anything else. */
export function decodeImageDataUrl(
  src: unknown
): { buffer: Uint8Array; extension: string } | null {
  const text = String(src ?? "");
  const head = DATA_IMAGE_RE.exec(text);
  if (!head) return null;
  const subtype = head[1].toLowerCase();
  let binary: string;
  try {
    binary = atob(text.slice(head[0].length).replace(/\s/g, ""));
  } catch {
    return null;
  }
  return {
    buffer: Uint8Array.from(binary, (ch) => ch.charCodeAt(0)),
    extension:
      { "svg+xml": "svg", jpg: "jpeg", "x-ms-bmp": "bmp" }[subtype] ?? subtype,
  };
}

/** Kinds Excel shows as pictures; SVG needs a PNG next to it. */
const PICTURE_KINDS = new Set(["png", "jpeg", "gif", "bmp", "webp"]);

/** Floating pictures, anchored at the cell under their top-left corner. */
export function setImages(
  sheet: any,
  worksheet: Xlsx.Worksheet,
  workbook: Xlsx.Workbook
) {
  if (sheet?.images == null || typeof sheet.images !== "object") return;
  const config = sheet.config ?? {};
  const columnWidth = (c: number) =>
    Number(config.columnlen?.[c] ?? sheet.defaultColWidth ?? 73);
  const rowHeight = (r: number) =>
    Number(config.rowlen?.[r] ?? sheet.defaultRowHeight ?? 19);
  const columnHidden = (c: number) => config.colhidden?.[c] != null;
  const rowHidden = (r: number) => config.rowhidden?.[r] != null;
  const px = (value: unknown) => Math.max(0, Number(value) || 0);

  Object.values<any>(sheet.images).forEach((item) => {
    // charts (chartSpec) are exported by the chart feature
    if (!item || item.chartSpec) return;
    const image = decodeImageDataUrl(item.src);
    if (!image || !PICTURE_KINDS.has(image.extension)) return;
    const column = pixelToCell(
      px(item.left),
      columnWidth,
      columnHidden,
      MAX_COLUMNS - 1
    );
    const row = pixelToCell(px(item.top), rowHeight, rowHidden, MAX_ROWS - 1);
    // a fixed size keeps the aspect ratio whatever the cells below measure
    worksheet.addImage(workbook.addImage(image), {
      tl: {
        col: column.index,
        colOff: Math.round(column.offsetPx * EMU_PER_PX),
        row: row.index,
        rowOff: Math.round(row.offsetPx * EMU_PER_PX),
      },
      ext: { width: px(item.width), height: px(item.height) },
    });
  });
}
