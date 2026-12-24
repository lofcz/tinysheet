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

type Picture = {
  buffer: Uint8Array;
  extension: string;
  /** The picture's id once it is part of the workbook. */
  id?: ReturnType<Xlsx.Workbook["addImage"]>;
};

const pictures = new WeakMap<Xlsx.Workbook, Map<string, Picture | null>>();

/** The picture of a data URL, decoded once however many places show it. */
export function pictureOf(workbook: Xlsx.Workbook, src: unknown) {
  let known = pictures.get(workbook);
  if (!known) {
    known = new Map();
    pictures.set(workbook, known);
  }
  const key = String(src ?? "");
  let picture = known.get(key);
  if (picture === undefined) {
    picture = decodeImageDataUrl(key);
    known.set(key, picture);
  }
  return picture;
}

export const pictureId = (workbook: Xlsx.Workbook, picture: Picture) =>
  (picture.id ??= workbook.addImage(picture));

/** Kinds Excel shows as pictures; SVG needs a PNG next to it. */
const PICTURE_KINDS = new Set(["png", "jpeg", "gif", "bmp", "webp", "tiff"]);

/** How imported pictures follow their cells (xdr editAs). */
const PLACEMENTS: Record<string, "twoCell" | "oneCell" | "absolute"> = {
  "1": "twoCell",
  "2": "oneCell",
  "3": "absolute",
};

type Offset = { index: number; offsetPx: number };

const anchorPoint = (column: Offset, row: Offset) => ({
  col: column.index,
  colOff: Math.round(column.offsetPx * EMU_PER_PX),
  row: row.index,
  rowOff: Math.round(row.offsetPx * EMU_PER_PX),
});

/** Floating pictures, anchored to the cells under them. */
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

  /** A corner in the cell at a position, or at an offset in a cell (px). */
  const corner = (left: number, top: number) =>
    anchorPoint(
      pixelToCell(left, columnWidth, columnHidden, MAX_COLUMNS - 1),
      pixelToCell(top, rowHeight, rowHidden, MAX_ROWS - 1)
    );
  const anchoredCorners = ({ anchor, ...item }: any) => {
    const sides = ["left", "top", "width", "height"];
    const points = [anchor?.from, anchor?.to];
    // an anchor counts for the box it was made for (core's imageAnchor.ts)
    if (
      !sides.every((side) => anchor?.box?.[side] === item[side]) ||
      !points.every(
        (p) =>
          Number.isInteger(p?.row) &&
          Number.isInteger(p.col) &&
          p.row >= 0 &&
          p.col >= 0 &&
          p.row < MAX_ROWS &&
          p.col < MAX_COLUMNS
      )
    ) {
      return null;
    }
    const [from, to] = points.map((p) =>
      anchorPoint(
        { index: p.col, offsetPx: Math.min(px(p.colOff), columnWidth(p.col)) },
        { index: p.row, offsetPx: Math.min(px(p.rowOff), rowHeight(p.row)) }
      )
    );
    return { from, to };
  };

  Object.values<any>(sheet.images).forEach((item) => {
    // charts (chartSpec) are exported by the chart feature
    if (!item || item.chartSpec) return;
    const image = pictureOf(workbook, item.src);
    const svg = image?.extension === "svg" && post ? image.buffer : null;
    if (!image || !(svg || PICTURE_KINDS.has(image.extension))) return;
    const size = { width: px(item.width), height: px(item.height) };
    // a fixed size keeps the aspect ratio whatever the cells below measure
    const placement =
      Object.values(PLACEMENTS).find((kind) => kind === item.placement) ??
      PLACEMENTS[item.type] ??
      "oneCell";
    const at = placement !== "absolute" && anchoredCorners(item);
    const left = px(item.left);
    const top = px(item.top);
    const tl = at ? at.from : corner(left, top);
    const properties =
      svg && post
        ? { description: registerSvgPicture(post, { svg, ...size }) }
        : undefined;
    const id = svg
      ? workbook.addImage(placeholderPicture())
      : pictureId(workbook, image);
    if (placement === "oneCell") {
      worksheet.addImage(id, { tl, ext: size }, properties);
    } else {
      const br = at ? at.to : corner(left + size.width, top + size.height);
      worksheet.addImage(id, { tl, br, editAs: placement }, properties);
    }
  });
}
