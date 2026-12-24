/**
 * Placement of floating pictures (Excel's Format Picture › Properties). They
 * are anchored to cells like charts (chartAnchor.ts), but by default they
 * move and don't size with them, as Excel inserts pictures. Imported ones
 * say it in `type` ("1" move and size, "2" move only, "3" neither).
 */
import type { Context } from "../context";
import type { Image, Sheet } from "../types";
import type { Chart } from "./chart";
import {
  adjustChartPlacements,
  boxToAnchor,
  ChartAnchor,
  ChartBox,
  ChartPlacement,
  getChartBox,
} from "./chartAnchor";
import { computeAxisPositions } from "./geometry";
import { oneByOne } from "./lineChanges";
import type { ReferenceChange } from "./refAdjust";

export type AnchoredImage = Image & {
  placement?: ChartPlacement;
  /**
   * The cells under the picture, and its stored box they were found for: when
   * that was changed since (by an older client, say), it counts.
   */
  anchor?: ChartAnchor & { box: ChartBox };
  type?: string;
};

const IMPORTED: Record<string, ChartPlacement> = {
  "1": "twoCell",
  "2": "oneCell",
  "3": "absolute",
};

export function imagePlacement(img: Image): ChartPlacement {
  const { placement, type } = img as AnchoredImage;
  return placement ?? IMPORTED[`${type}`] ?? "oneCell";
}

/** A picture as the chart functions take it. */
const asChart = (img: Image) =>
  ({ ...img, placement: imagePlacement(img) }) as unknown as Chart;

const boxOf = ({ left, top, width, height }: ChartBox): ChartBox => ({
  left,
  top,
  width,
  height,
});

/** Whether the picture is anchored to the cells under its stored box. */
export function isImageAnchored(img: Image) {
  const at = (img as AnchoredImage).anchor?.box;
  const { left, top, width, height } = img;
  return (
    !!at &&
    Object.is(at.left, left) &&
    Object.is(at.top, top) &&
    Object.is(at.width, width) &&
    Object.is(at.height, height)
  );
}

/** The picture's box in sheet pixels at 100% zoom for the current geometry. */
export function getImageBox(
  ctx: Context,
  sheetId: string,
  img: Image
): ChartBox {
  return isImageAnchored(img)
    ? getChartBox(ctx, sheetId, asChart(img))
    : boxOf(img);
}

const anchoredAt = (ctx: Context, sheetId: string, box: ChartBox) => ({
  ...box,
  anchor: { ...boxToAnchor(ctx, sheetId, box), box },
});

/** Set a picture's box and anchor it to the cells under it. */
export function setImageBox(
  ctx: Context,
  sheetId: string,
  img: Image,
  box: ChartBox
) {
  Object.assign(img, anchoredAt(ctx, sheetId, boxOf(box)));
}

/**
 * The context with `sheet` laid out from its own sizes at 100% zoom: the
 * positions of the shown sheet are still those of the last one, or of the
 * last zoom, until it is laid out.
 */
function laidOutContext(ctx: Context, sheet: Sheet): Context {
  const { config = {}, data } = sheet;
  const positions = (
    count: number | undefined,
    size: number,
    sizes: Record<string, number> | undefined,
    hidden: Record<string, number> | undefined
  ) => computeAxisPositions(count ?? 0, size, sizes, hidden, 1).positions;
  const defaultrowlen = Number(sheet.defaultRowHeight ?? ctx.defaultrowlen);
  const defaultcollen = Number(sheet.defaultColWidth ?? ctx.defaultcollen);
  return {
    ...ctx,
    currentSheetId: sheet.id!,
    config,
    defaultrowlen,
    defaultcollen,
    zoomRatio: 1,
    visibledatarow: positions(
      data?.length,
      defaultrowlen,
      config.rowlen,
      config.rowhidden
    ),
    visibledatacolumn: positions(
      data?.[0]?.length,
      defaultcollen,
      config.columnlen,
      config.colhidden
    ),
  };
}

/** Give the pictures of a sheet without an anchor one (from their boxes). */
export function ensureImageAnchors(ctx: Context, sheetId: string) {
  const sheet = ctx.luckysheetfile.find((s) => s.id === sheetId);
  if (!sheet?.images || sheet.images.every(isImageAnchored)) return;
  const laidOut = laidOutContext(ctx, sheet);
  setImages(
    ctx,
    sheet,
    sheet.images.map((img) =>
      isImageAnchored(img)
        ? img
        : { ...img, ...anchoredAt(laidOut, sheetId, boxOf(img)) }
    )
  );
}

function setImages(ctx: Context, sheet: Sheet, images: Image[]) {
  sheet.images = images;
  if (sheet.id === ctx.currentSheetId) ctx.insertedImgs = images;
}

/** Whether a picture that sizes with its cells lies in deleted ones only. */
function goesWithLines(img: AnchoredImage, change: ReferenceChange) {
  if (change.type !== "delete" || imagePlacement(img) !== "twoCell") {
    return false;
  }
  const { start, end, axis } = change;
  const { from, to } = img.anchor!;
  const [first, last, off] =
    axis === "row"
      ? [from.row, to.row, to.rowOff]
      : [from.col, to.col, to.colOff];
  return first >= start && (off > 0 ? last : last - 1) <= end;
}

/**
 * Moves the pictures with their cells through a structural change (a
 * reference adjuster, run before the cells move).
 */
export function adjustImagesForChange(ctx: Context, change: ReferenceChange) {
  if (change.type === "renameSheet" || change.type === "deleteSheet") return;
  const source = ctx.luckysheetfile.find((s) => s.id === change.sheetId);
  if (!source?.images?.length) return;
  if (change.type === "insert" || change.type === "delete") {
    const changes = oneByOne(change);
    if (changes.length > 1) {
      changes.forEach((one) => adjustImagesForChange(ctx, one));
      return;
    }
  }
  ensureImageAnchors(ctx, change.sheetId);
  // the chart rules, on copies of the pictures standing in for the charts
  const originals = new Map<string, Image>();
  const files = ctx.luckysheetfile.map((sheet) => {
    const pictures = sheet === source ? sheet.images! : [];
    const charts = pictures
      .filter((img) => !goesWithLines(img as AnchoredImage, change))
      .map((img) => {
        originals.set(img.id, img);
        const { from, to } = (img as AnchoredImage).anchor!;
        return {
          ...asChart(img),
          anchor: { from: { ...from }, to: { ...to } },
        };
      });
    return { ...sheet, charts };
  });
  adjustChartPlacements({ ...ctx, luckysheetfile: files }, change);
  files.forEach(({ charts }, i) => {
    const sheet = ctx.luckysheetfile[i];
    if (sheet !== source && charts.length === 0) return;
    const moved = charts.map((chart) => ({
      ...originals.get(chart.id)!,
      ...boxOf(chart),
      anchor: { ...chart.anchor!, box: boxOf(chart) },
    }));
    const others = sheet === source ? [] : (sheet.images ?? []);
    setImages(ctx, sheet, [...others, ...moved]);
  });
  if (
    ctx.activeImg &&
    source.id === ctx.currentSheetId &&
    !source.images.some((img) => img.id === ctx.activeImg)
  ) {
    ctx.activeImg = undefined;
  }
}
