import { cellAddress } from "../common/formulaText";
import { findAll, parseXml, XmlNode } from "../chart/xml";
import type { SheetExportContext } from "./buildWorkbook";

export const FEATURE_BAG_PATH = "xl/featurePropertyBag/featurePropertyBag.xml";

export function collectCheckboxes(ctx: SheetExportContext) {
  ctx.data.forEach((row, r) =>
    row?.forEach((cell, c) => {
      if (cell?.cb) ctx.worksheet.addCheckbox(cellAddress(r, c));
    })
  );
}

function splitXfs(inner: string): string[] {
  return [...(inner.match(/<xf\b[^>]*\/>|<xf\b[^>]*>[\s\S]*?<\/xf>/g) ?? [])];
}

/* ------------------------------------------------------------------ */
/* Import                                                              */
/* ------------------------------------------------------------------ */

function bagIds(node: XmlNode | undefined) {
  return findAll(node, "bagId")
    .map((id) => id.text.trim())
    .filter((id) => /^\d+$/.test(id))
    .map(Number);
}

/**
 * Indexes of the `cellXfs` formats that are checkboxes, from styles.xml and
 * the feature property bag part (empty when either is missing).
 */
export function checkboxXfIndexes(
  stylesXml: string | undefined,
  bagXml: string | undefined
): Set<number> {
  const out = new Set<number>();
  if (!stylesXml || !bagXml) return out;
  const bags = findAll(parseXml(bagXml), "bag");
  const mapper = bags.find((b) => b.attrs.type === "XFComplements");
  const mapped = bagIds(
    findAll(mapper, "a").find((a) => a.attrs.k === "MappedFeaturePropertyBags")
  );
  const reachesCheckbox = (start: number) => {
    const seen = new Set<number>();
    const stack = [start];
    while (stack.length) {
      const i = stack.pop()!;
      if (seen.has(i) || !bags[i]) continue;
      seen.add(i);
      if (bags[i].attrs.type === "Checkbox") return true;
      stack.push(...bagIds(bags[i]));
    }
    return false;
  };
  const cellXfs = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(stylesXml);
  if (!cellXfs) return out;
  splitXfs(cellXfs[1]).forEach((xf, index) => {
    const i = /<(?:\w+:)?xfComplement\b[^>]*\bi="(\d+)"/.exec(xf)?.[1];
    if (i == null) return;
    const bag = mapped[Number(i)];
    if (bag != null && reachesCheckbox(bag)) out.add(index);
  });
  return out;
}

function decodeAddress(a: string) {
  const m = /^([A-Z]+)(\d+)$/.exec(a);
  if (!m) return null;
  let c = 0;
  for (let i = 0; i < m[1].length; i += 1) c = c * 26 + m[1].charCodeAt(i) - 64;
  return { r: Number(m[2]) - 1, c: c - 1 };
}

/** The checkbox cells of a worksheet part, given the checkbox formats. */
export function checkboxCellsOf(sheetXml: string, xfs: Set<number>) {
  const out: { r: number; c: number }[] = [];
  if (xfs.size === 0) return out;
  const re = /<c\b([^>]*)>/g;
  let m = re.exec(sheetXml);
  while (m) {
    const s = /\ss="(\d+)"/.exec(m[1])?.[1];
    const r = /\sr="([A-Z]+\d+)"/.exec(m[1])?.[1];
    if (s != null && r && xfs.has(Number(s))) {
      const pos = decodeAddress(r);
      if (pos) out.push(pos);
    }
    m = re.exec(sheetXml);
  }
  return out;
}
