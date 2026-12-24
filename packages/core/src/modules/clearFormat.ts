import _ from "lodash";
import { Cell } from "../types";
import { update } from "./format";
import { isInlineStringCell } from "./inline-string";
import { isRealNum } from "./validation";

/** The fields of a cell that are not formats. */
const CELL_CONTENT = [
  "v",
  "m",
  "mc",
  "f",
  "ct",
  "qp",
  "ps",
  "hl",
  "img",
] as const;

/** The cell after Clear Formats: its content in the General format. */
export function cellWithoutFormats(cell: Cell): Cell {
  const next: Cell = _.pick(cell, CELL_CONTENT);
  const { ct } = next;
  if (!ct) return next;
  if (isInlineStringCell(next)) {
    // rich text: one run without formats
    const text = _.map(ct.s, (run) => run.v ?? "").join("");
    next.ct = { ...ct, fa: "General", s: [{ v: text }] };
    return next;
  }
  if (ct.fa === "General") return next;
  let { t } = ct;
  if (t === "n" || t === "d") t = isRealNum(next.v) ? "n" : "g";
  next.ct = { fa: "General", t };
  if (next.v != null) {
    next.m = `${update("General", t === "n" ? Number(next.v) : next.v)}`;
  }
  return next;
}
