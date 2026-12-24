import type { Context } from "../context";
import type { Freezen } from "../types";
import { colLocation, rowLocation } from "./location";
import {
  fixColumnStyleOverflowInFreeze,
  fixRowStyleOverflowInFreeze,
} from "./selection";

type Box = { left: number; top: number; width: number; height: number };

/**
 * Where the box of a range, given in the sheet, is drawn: the frozen panes
 * stay put while the overlays scroll with the sheet.
 */
export function boxInFrozenPanes(
  ctx: Context,
  freeze: Freezen | undefined,
  { left, top, width, height }: Box
): Box & { display?: string } {
  const rowAt = (y: number) => rowLocation(y, ctx.visibledatarow)[2];
  const colAt = (x: number) => colLocation(x, ctx.visibledatacolumn)[2];
  return {
    left,
    top,
    width,
    height,
    ...fixRowStyleOverflowInFreeze(
      ctx,
      rowAt(top + 1),
      rowAt(top + height),
      freeze
    ),
    ...fixColumnStyleOverflowInFreeze(
      ctx,
      colAt(left + 1),
      colAt(left + width),
      freeze
    ),
  };
}
