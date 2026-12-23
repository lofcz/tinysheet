/**
 * Anchors of rotated shapes. Excel anchors the frame a shape has before its
 * rotation, except from 45° to 135° and from 225° to 315°: then it anchors that
 * frame turned by 90° about its centre.
 */
import type { ShapeBox } from "@lofcz/tinysheet-core";

export function isQuarterTurn(rot: number | undefined) {
  const half = (((rot ?? 0) % 180) + 180) % 180;
  return half >= 45 && half < 135;
}

/** The box turned by 90° about its centre, kept on the sheet. */
export function turnedBox(box: ShapeBox): ShapeBox {
  const { width, height } = box;
  return {
    left: Math.max(0, box.left + (width - height) / 2),
    top: Math.max(0, box.top + (height - width) / 2),
    width: height,
    height: width,
  };
}
