/**
 * Place and size of notes: the anchor of a note's shape in the sheet's legacy
 * drawing (`<x:Anchor>`: column, offset, row, offset of the top left and of
 * the bottom right corner, in pixels) <-> `cell.ps`. A note where Excel puts
 * a new one, or of the size it gives it, has none of its own.
 */
import type { SheetExportContext } from "../ToExcel/buildWorkbook";
import type { XlsxPostProcessContext } from "../ToExcel/postProcessors";
import { xmlElement, xmlElements } from "../ToFortuneSheet/xmlScan";
import { MAX_COL, MAX_ROW } from "./formulaText";
import { internalRelationships, relsPathFor } from "./relationships";

/** Excel's new note: 108 x 59.25 points. */
const WIDTH = 144;
const HEIGHT = 79;
/** Widths differ by the columns below a note, which are whole pixels. */
const SIZE_TOLERANCE = 20;

export type NoteBox = {
  left: number | null;
  top: number | null;
  width: number | null;
  height: number | null;
};

type AxisStart = (axis: "column" | "row", index: number) => number;

/** Boxes of the notes of a VML part, by "row_column". */
export function readNoteBoxes(vml: string, startOf: AxisStart) {
  const boxes = new Map<string, NoteBox>();
  xmlElements(vml, "shape").forEach(({ inner }) => {
    const data = xmlElement(inner, "ClientData");
    if (data?.attrs.ObjectType !== "Note") return;
    const number = (name: string) =>
      Number(xmlElement(data.inner, name)?.inner.trim() || NaN);
    const [r, c] = [number("Row"), number("Column")];
    const anchor = (xmlElement(data.inner, "Anchor")?.inner ?? "")
      .split(",")
      .map(Number);
    if (!(r >= 0 && c >= 0) || anchor.length !== 8) return;
    if (anchor.some((n) => !Number.isInteger(n) || n < 0)) return;
    const [c1, x1, r1, y1, c2, x2, r2, y2] = anchor;
    if (c1 >= MAX_COL || c2 >= MAX_COL || r1 >= MAX_ROW || r2 >= MAX_ROW)
      return;
    const left = startOf("column", c1) + x1;
    const top = startOf("row", r1) + y1;
    const width = startOf("column", c2) + x2 - left;
    const height = startOf("row", r2) + y2 - top;
    const moved = c1 !== c + 1 || Math.abs(r1 - r) > 1;
    const own = (size: number, usual: number) =>
      size > 0 && Math.abs(size - usual) > SIZE_TOLERANCE ? size : null;
    boxes.set(`${r}_${c}`, {
      left: moved ? left : null,
      top: moved ? top : null,
      width: own(width, WIDTH),
      height: own(height, HEIGHT),
    });
  });
  return boxes;
}

const FEATURE = "noteBoxes";

/** Collect the anchors of the notes that have a box of their own. */
export function writeNoteBoxes(ctx: SheetExportContext) {
  const { sheet, data } = ctx;
  const config = sheet.config ?? {};
  // a cell is its size and the line after it
  const size = {
    column: (i: number) =>
      config.colhidden?.[i] != null
        ? 0
        : Number(config.columnlen?.[i] ?? sheet.defaultColWidth ?? 73) + 1,
    row: (i: number) =>
      config.rowhidden?.[i] != null
        ? 0
        : Number(config.rowlen?.[i] ?? sheet.defaultRowHeight ?? 19) + 1,
  };
  /** Where the cells begin, as far as was asked for. */
  const starts = { column: [0], row: [0] };
  const startOf = (axis: "column" | "row", index: number) => {
    const known = starts[axis];
    for (let i = known.length; i <= index; i += 1)
      known.push(known[i - 1] + size[axis](i - 1));
    return known[index];
  };
  const cellAt = (axis: "column" | "row", position: number) => {
    const last = (axis === "column" ? MAX_COL : MAX_ROW) - 1;
    const known = starts[axis];
    while (known.length <= last && known[known.length - 1] <= position)
      startOf(axis, known.length);
    let index = 0;
    let end = known.length;
    while (index + 1 < end) {
      const middle = (index + end) >> 1;
      if (known[middle] <= position) index = middle;
      else end = middle;
    }
    return [index, Math.round(position - known[index])];
  };
  const anchors: Record<string, string> = {};
  data.forEach((row, r) =>
    row?.forEach((cell, c) => {
      const box = cell?.ps as NoteBox | undefined;
      if (!box) return;
      const own = [box.left, box.top, box.width, box.height].map((v) =>
        v == null || !Number.isFinite(Number(v)) ? null : Number(v)
      );
      if (own.every((v) => v == null)) return;
      const left = Math.max(0, own[0] ?? startOf("column", c + 1) + 15);
      const top = Math.max(
        0,
        own[1] ?? (r > 0 ? startOf("row", r - 1) + 10 : 2)
      );
      anchors[`${r}_${c}`] = [
        ...cellAt("column", left),
        ...cellAt("row", top),
        ...cellAt("column", left + (own[2] ?? WIDTH)),
        ...cellAt("row", top + (own[3] ?? HEIGHT)),
      ].join(", ");
    })
  );
  if (Object.keys(anchors).length === 0) return;
  const features = (ctx.post.features ||= {});
  (features[FEATURE] ||= {})[ctx.worksheet.id] = anchors;
}

const NOTE_SHAPE = /<v:shape\b[\s\S]*?<\/v:shape>/g;

const cellOfShape = (shape: string) => {
  const row = /<x:Row>\s*(\d+)\s*</.exec(shape)?.[1];
  const column = /<x:Column>\s*(\d+)\s*</.exec(shape)?.[1];
  return row != null && column != null ? `${row}_${column}` : null;
};

const ANCHOR = /<x:Anchor>[\s\S]*?<\/x:Anchor>/;
const VISIBLE = /<x:Visible\s*(?:\/>|>\s*<\/x:Visible>)/;

/**
 * The legacy drawing of a preserved workbook with the places of the notes
 * that were moved, resized, shown or hidden since: what `edited` has other
 * than `baseline`, both written by the export.
 */
export function mergeNoteShapes(
  merged: string,
  baseline: string,
  edited: string
) {
  const shapesOf = (vml: string) => {
    const shapes = new Map<string, { anchor?: string; visible: boolean }>();
    for (const [shape] of vml.matchAll(NOTE_SHAPE)) {
      const key = cellOfShape(shape);
      if (key)
        shapes.set(key, {
          anchor: ANCHOR.exec(shape)?.[0],
          visible: VISIBLE.test(shape),
        });
    }
    return shapes;
  };
  const before = shapesOf(baseline);
  const after = shapesOf(edited);
  return merged.replace(NOTE_SHAPE, (shape) => {
    const key = cellOfShape(shape);
    const from = key && before.get(key);
    const to = key && after.get(key);
    if (!from || !to) return shape;
    let out = shape;
    if (to.anchor && to.anchor !== from.anchor)
      out = out.replace(ANCHOR, to.anchor);
    if (to.visible === from.visible) return out;
    out = out
      .replace(VISIBLE, "")
      .replace(
        /visibility:\s*\w+/,
        `visibility:${to.visible ? "visible" : "hidden"}`
      );
    return to.visible
      ? out.replace("</x:ClientData>", "<x:Visible/></x:ClientData>")
      : out;
  });
}

/** Zip post-processor: the anchors in the legacy drawings. */
export async function placeNotes(ctx: XlsxPostProcessContext) {
  const sheets: Record<string, Record<string, string>> = ctx.post.features?.[
    FEATURE
  ] ?? {};
  await Promise.all(
    Object.entries(sheets).map(async ([id, anchors]) => {
      const part = `xl/worksheets/sheet${id}.xml`;
      const rels = relsPathFor(part);
      const path = internalRelationships(
        { [rels]: (await ctx.readText(rels)) ?? "" },
        part
      ).find(({ type }) => type.endsWith("/vmlDrawing"))?.target;
      const vml = path && (await ctx.readText(path));
      if (!vml) return;
      ctx.writeText(
        path,
        vml.replace(NOTE_SHAPE, (shape) => {
          const anchor = anchors[cellOfShape(shape) ?? ""];
          return anchor
            ? shape.replace(ANCHOR, `<x:Anchor>${anchor}</x:Anchor>`)
            : shape;
        })
      );
    })
  );
}
