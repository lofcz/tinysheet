import type * as Xlsx from "@lofcz/ts-xlsx/core";
import { pixelToCell } from "../chart/exportXlsx";
import type { XlsxPostProcessInfo } from "./postProcess";
import { placeholderPicture, registerSvgPicture } from "./svgPictures";

const EMU_PER_PX = 9525;
const MAX_ROWS = 1048576;
const MAX_COLUMNS = 16384;

const DATA_IMAGE_RE =
  /^data:image\/([a-z0-9.+-]+)(?:;[a-z0-9=.+-]+)*?(;base64)?,/i;

/** Bytes and file kind of an image data URL, null for anything else. */
export function decodeImageDataUrl(
  src: unknown
): { buffer: Uint8Array; extension: string } | null {
  const text = String(src ?? "");
  const head = DATA_IMAGE_RE.exec(text);
  if (!head) return null;
  const subtype = head[1].toLowerCase();
  const content = text.slice(head[0].length);
  let buffer: Uint8Array;
  try {
    buffer = head[2]
      ? Uint8Array.from(atob(content.replace(/\s/g, "")), (ch) =>
          ch.charCodeAt(0)
        )
      : new TextEncoder().encode(decodeURIComponent(content));
  } catch {
    return null;
  }
  return {
    buffer,
    extension:
      { "svg+xml": "svg", jpg: "jpeg", "x-ms-bmp": "bmp", tif: "tiff" }[
        subtype
      ] ?? subtype,
  };
}

/** Kinds Excel shows as pictures; SVG needs a PNG next to it. */
const PICTURE_KINDS = new Set(["png", "jpeg", "gif", "bmp", "webp", "tiff"]);

/** Floating pictures, anchored at the cell under their top-left corner. */
export function setImages(
  sheet: any,
  worksheet: Xlsx.Worksheet,
  workbook: Xlsx.Workbook,
  post?: XlsxPostProcessInfo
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
    const svg = image?.extension === "svg" && post ? image.buffer : null;
    if (!image || !(svg || PICTURE_KINDS.has(image.extension))) return;
    const size = { width: px(item.width), height: px(item.height) };
    const column = pixelToCell(
      px(item.left),
      columnWidth,
      columnHidden,
      MAX_COLUMNS - 1
    );
    const row = pixelToCell(px(item.top), rowHeight, rowHidden, MAX_ROWS - 1);
    // a fixed size keeps the aspect ratio whatever the cells below measure
    const picture = svg ? placeholderPicture() : image;
    const anchor = {
      tl: {
        col: column.index,
        colOff: Math.round(column.offsetPx * EMU_PER_PX),
        row: row.index,
        rowOff: Math.round(row.offsetPx * EMU_PER_PX),
      },
      ext: size,
    };
    worksheet.addImage(
      workbook.addImage(picture),
      anchor,
      svg && post
        ? { description: registerSvgPicture(post, { svg, ...size }) }
        : undefined
    );
  });
}
