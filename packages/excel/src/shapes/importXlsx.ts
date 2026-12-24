/**
 * Read DrawingML shapes, text boxes, connectors and groups from a sheet's
 * drawing part (`xdr:sp`, `xdr:cxnSp`, `xdr:grpSp` in two-cell, one-cell or
 * absolute anchors) into live TinySheet shapes (`sheet.shapes`).
 *
 * Preset geometry, adjust values, rotation and flips, fill (solid, first
 * gradient stop, or the shape style's fill reference), outline (width,
 * colour, dash, arrow ends), outer shadow, and rich text (runs, paragraph
 * alignment, vertical anchor, wrap) are kept. Theme colours resolve against
 * the workbook theme with their transforms (./color.ts). Anchors with
 * custom geometry stay static pictures (FortuneSheet renders them).
 */
import {
  anchorsToBox,
  anchorToPoint,
  AxisGeometry,
  boxToAnchors,
  configGeometry,
  generateShapeId,
  LINE_PRESETS,
  Shape,
  ShapeAnchor,
  ShapeArrowHead,
  ShapeBox,
  ShapeDash,
  ShapeParagraph,
  ShapeText,
  ShapeTextAlign,
  ShapeTextRun,
} from "@lofcz/tinysheet-core";
import { child, children, find, parseXml, XmlNode } from "../chart/xml";
import type { SheetImportContext } from "../ToFortuneSheet/importFeatures";
import { internalRelationships } from "../common/relationships";
import { isQuarterTurn, turnedBox } from "./anchor";
import {
  colorIn,
  DEFAULT_THEME_COLORS,
  DrawingColor,
  readThemeColors,
  ThemeColors,
} from "./color";

export { DEFAULT_THEME_COLORS, readThemeColors };
export type { ThemeColors };

const EMU_PER_PX = 9525;

/** xsd:boolean attribute that is set. */
const isOn = (v: string | undefined) => v === "1" || v === "true";

/** Fill of a spPr-like node: null = no fill, undefined = not specified. */
function readFill(
  node: XmlNode | undefined,
  theme: ThemeColors,
  placeholder?: DrawingColor
): DrawingColor | null | undefined {
  if (!node) return undefined;
  if (child(node, "noFill")) return null;
  const solid = child(node, "solidFill");
  if (solid) return colorIn(solid, theme, placeholder) ?? null;
  const grad = child(node, "gradFill");
  if (grad) {
    const stop = child(grad, "gsLst", "gs");
    return colorIn(stop, theme, placeholder) ?? null;
  }
  const patt = child(node, "pattFill");
  if (patt) return colorIn(child(patt, "fgClr"), theme, placeholder) ?? null;
  return undefined;
}

const DASHES = new Set<ShapeDash>([
  "solid",
  "dash",
  "dot",
  "dashDot",
  "lgDash",
  "sysDash",
  "sysDot",
]);

const DASH_ALIASES: Record<string, ShapeDash> = {
  sysDashDot: "dashDot",
  sysDashDotDot: "dashDot",
  lgDashDot: "dashDot",
  lgDashDotDot: "dashDot",
};

/** The preset dash of a line (a:ln), one that shapes and charts can draw. */
export function readDash(ln: XmlNode | undefined): ShapeDash | undefined {
  const dash = child(ln, "prstDash")?.attrs.val;
  if (!dash) return undefined;
  if (DASHES.has(dash as ShapeDash)) return dash as ShapeDash;
  return Object.prototype.hasOwnProperty.call(DASH_ALIASES, dash)
    ? DASH_ALIASES[dash]
    : undefined;
}

const HEADS = new Set<ShapeArrowHead>([
  "triangle",
  "arrow",
  "stealth",
  "diamond",
  "oval",
]);

function readText(
  txBody: XmlNode | undefined,
  theme: ThemeColors,
  fontColor: string | undefined
): ShapeText | undefined {
  if (!txBody) return undefined;
  const bodyPr = child(txBody, "bodyPr");
  const anchorAttr = bodyPr?.attrs.anchor;
  const runFormat = (rPr: XmlNode | undefined) => {
    const fmt: Omit<ShapeTextRun, "text"> = {};
    if (!rPr) return fmt;
    const sz = Number(rPr.attrs.sz);
    if (Number.isFinite(sz) && sz > 0) fmt.size = sz / 100;
    if (isOn(rPr.attrs.b)) fmt.b = true;
    if (isOn(rPr.attrs.i)) fmt.i = true;
    if (rPr.attrs.u && rPr.attrs.u !== "none") fmt.u = true;
    if (rPr.attrs.strike && rPr.attrs.strike !== "noStrike") fmt.strike = true;
    const fill = readFill(rPr, theme);
    if (fill) fmt.color = fill.color;
    const face = child(rPr, "latin")?.attrs.typeface;
    if (face && !face.startsWith("+")) fmt.font = face;
    return fmt;
  };
  const paragraphs: ShapeParagraph[] = children(txBody, "p").map((p) => {
    const algn = child(p, "pPr")?.attrs.algn;
    const align: ShapeTextAlign | undefined =
      algn === "l" || algn === "ctr" || algn === "r"
        ? algn
        : algn === "just" || algn === "dist"
          ? "just"
          : undefined;
    const runs: ShapeTextRun[] = [];
    p.children.forEach((node) => {
      if (node.name === "r" || node.name === "fld") {
        const value = child(node, "t")?.text ?? "";
        if (value !== "")
          runs.push({ ...runFormat(child(node, "rPr")), text: value });
      } else if (node.name === "br") {
        const last = runs[runs.length - 1];
        if (last) last.text += "\n";
        else runs.push({ ...runFormat(child(node, "rPr")), text: "\n" });
      }
    });
    return { runs, ...(align ? { align } : {}) };
  });
  const first = children(txBody, "p")[0];
  // endParaRPr formats text typed later: what a run leaves open is not
  // taken from it (the defaults format the whole text)
  const defaults = runFormat(child(first, "endParaRPr"));
  const allRuns = paragraphs.flatMap((p) => p.runs);
  (Object.keys(defaults) as (keyof typeof defaults)[]).forEach((key) => {
    if (allRuns.some((run) => run[key] === undefined)) delete defaults[key];
  });
  // without an explicit or style colour, Excel draws black text
  if (!defaults.color) defaults.color = fontColor ?? "#000000";
  return {
    paragraphs: paragraphs.length ? paragraphs : [{ runs: [] }],
    anchor: anchorAttr === "ctr" ? "ctr" : anchorAttr === "b" ? "b" : "t",
    ...(bodyPr?.attrs.wrap === "none" ? { wrap: false } : {}),
    defaults,
  };
}

/** Rotation (degrees, 0–360) and flips of an `a:xfrm`. */
type Turn = { rot: number; flipH: boolean; flipV: boolean };

function readTurn(xfrm: XmlNode | undefined): Turn {
  const rot = Number(xfrm?.attrs.rot ?? 0) / 60000;
  return {
    rot: Number.isFinite(rot) ? ((rot % 360) + 360) % 360 : 0,
    flipH: isOn(xfrm?.attrs.flipH),
    flipV: isOn(xfrm?.attrs.flipV),
  };
}

export function readShapeNode(
  node: XmlNode,
  box: ShapeBox,
  geo: AxisGeometry,
  theme: ThemeColors,
  group?: string
): Shape | null {
  const nv = child(node, "nvSpPr") ?? child(node, "nvCxnSpPr");
  const cNvPr = child(nv, "cNvPr");
  const spPr = child(node, "spPr");
  if (!spPr || child(spPr, "custGeom")) return null;
  const prst = child(spPr, "prstGeom")?.attrs.prst ?? "rect";
  const style = child(node, "style");
  const styleColor = (name: string) => {
    const ref = child(style, name);
    if (!ref || ref.attrs.idx === "0") return undefined;
    return colorIn(ref, theme);
  };

  const shape: Shape = {
    id: generateShapeId(),
    prst,
    ...boxToAnchors(geo, box),
  };
  if (cNvPr?.attrs.name) shape.name = cNvPr.attrs.name;
  if (cNvPr?.attrs.descr) shape.alt = cNvPr.attrs.descr;
  if (isOn(child(nv, "cNvSpPr")?.attrs.txBox)) shape.textBox = true;
  if (group) shape.group = group;

  const gds = children(child(child(spPr, "prstGeom"), "avLst"), "gd");
  gds.forEach((gd) => {
    const m = /^val\s+(-?\d+)/.exec(gd.attrs.fmla ?? "");
    if (m && gd.attrs.name) {
      shape.adj = { ...(shape.adj ?? {}), [gd.attrs.name]: Number(m[1]) };
    }
  });

  const turn = readTurn(child(spPr, "xfrm"));
  if (turn.rot) shape.rot = turn.rot;
  if (turn.flipH) shape.flipH = true;
  if (turn.flipV) shape.flipV = true;

  const isLine = LINE_PRESETS.has(prst) || node.name === "cxnSp";
  let fill = readFill(spPr, theme);
  if (fill === undefined) {
    const ref = styleColor("fillRef");
    fill = ref ?? null;
  }
  if (fill && !isLine) {
    shape.fill = {
      color: fill.color,
      ...(fill.alpha != null && fill.alpha < 1
        ? { transparency: Math.round((1 - fill.alpha) * 100) / 100 }
        : {}),
    };
  } else {
    shape.fill = null;
  }

  const ln = child(spPr, "ln");
  let lineColor = readFill(ln, theme);
  if (lineColor === undefined) lineColor = styleColor("lnRef") ?? null;
  if (lineColor && !(ln && child(ln, "noFill"))) {
    const w = Number(ln?.attrs.w);
    shape.line = {
      color: lineColor.color,
      width:
        Number.isFinite(w) && w > 0
          ? Math.round((w / EMU_PER_PX) * 100) / 100
          : ln
            ? 1
            : 1.33,
    };
    const d = readDash(ln);
    if (d && d !== "solid") shape.line.dash = d;
    const head = child(ln, "headEnd")?.attrs.type as ShapeArrowHead;
    const tail = child(ln, "tailEnd")?.attrs.type as ShapeArrowHead;
    if (HEADS.has(head)) shape.line.head = head;
    if (HEADS.has(tail)) shape.line.tail = tail;
  } else {
    shape.line = null;
  }

  if (child(child(spPr, "effectLst"), "outerShdw")) shape.shadow = true;

  if (!isLine) {
    const text = readText(
      child(node, "txBody"),
      theme,
      styleColor("fontRef")?.color
    );
    if (text) shape.text = text;
  }
  return shape;
}

/** Where an object lies on the sheet: its unrotated box, then its turn. */
type Placement = Turn & { box: ShapeBox };

function xfrmBox(xfrm: XmlNode | undefined, key: "off" | "chOff") {
  const off = child(xfrm, key);
  const ext = child(xfrm, key === "off" ? "ext" : "chExt");
  const n = (v: string | undefined) => Number(v) || 0;
  return {
    x: n(off?.attrs.x),
    y: n(off?.attrs.y),
    cx: n(ext?.attrs.cx),
    cy: n(ext?.attrs.cy),
  };
}

/** A member of a flipped and rotated group: the group's turn moves it too. */
function placeInGroup(group: Placement, member: Placement): Placement {
  const center = (b: ShapeBox) => [b.left + b.width / 2, b.top + b.height / 2];
  const [gx, gy] = center(group.box);
  const [mx, my] = center(member.box);
  const dx = group.flipH ? gx - mx : mx - gx;
  const dy = group.flipV ? gy - my : my - gy;
  const angle = (group.rot * Math.PI) / 180;
  const { width, height } = member.box;
  // one flip turns the other way round
  const own = group.flipH === group.flipV ? member.rot : -member.rot;
  return {
    box: {
      left: gx + dx * Math.cos(angle) - dy * Math.sin(angle) - width / 2,
      top: gy + dx * Math.sin(angle) + dy * Math.cos(angle) - height / 2,
      width,
      height,
    },
    rot: (((group.rot + own) % 360) + 360) % 360,
    flipH: group.flipH !== member.flipH,
    flipV: group.flipV !== member.flipV,
  };
}

/** Shapes of a group node, flattened into one group. */
function readGroup(
  node: XmlNode,
  place: Placement,
  geo: AxisGeometry,
  theme: ThemeColors,
  group: string,
  out: Shape[]
) {
  const ch = xfrmBox(child(node, "grpSpPr", "xfrm"), "chOff");
  const sx = ch.cx > 0 ? place.box.width / ch.cx : 1 / EMU_PER_PX;
  const sy = ch.cy > 0 ? place.box.height / ch.cy : 1 / EMU_PER_PX;
  const placeOf = (xfrm: XmlNode | undefined) => {
    const b = xfrmBox(xfrm, "off");
    return placeInGroup(place, {
      ...readTurn(xfrm),
      box: {
        left: place.box.left + (b.x - ch.x) * sx,
        top: place.box.top + (b.y - ch.y) * sy,
        width: b.cx * sx,
        height: b.cy * sy,
      },
    });
  };
  node.children.forEach((c) => {
    if (c.name === "sp" || c.name === "cxnSp") {
      const { box, rot, flipH, flipV } = placeOf(child(c, "spPr", "xfrm"));
      const shape = readShapeNode(c, box, geo, theme, group);
      if (!shape) return;
      delete shape.rot;
      delete shape.flipH;
      delete shape.flipV;
      if (rot) shape.rot = rot;
      if (flipH) shape.flipH = true;
      if (flipV) shape.flipV = true;
      out.push(shape);
    } else if (c.name === "grpSp") {
      readGroup(
        c,
        placeOf(child(c, "grpSpPr", "xfrm")),
        geo,
        theme,
        group,
        out
      );
    }
  });
}

/** Last row and column of a sheet: an anchor cannot lie past them. */
const LAST_ROW = 1048575;
const LAST_COLUMN = 16383;

function cellAnchor(node: XmlNode | undefined): ShapeAnchor {
  const n = (name: string) => Number(child(node, name)?.text) || 0;
  const cell = (name: string, last: number) =>
    Math.min(last, Math.max(0, Math.trunc(n(name))));
  return {
    c: cell("col", LAST_COLUMN),
    r: cell("row", LAST_ROW),
    dx: Math.round((n("colOff") / EMU_PER_PX) * 100) / 100,
    dy: Math.round((n("rowOff") / EMU_PER_PX) * 100) / 100,
  };
}

function anchorBox(anchor: XmlNode, geo: AxisGeometry): ShapeBox | null {
  const ext = child(anchor, "ext");
  const size = {
    width: Math.max(0, Number(ext?.attrs.cx) || 0) / EMU_PER_PX,
    height: Math.max(0, Number(ext?.attrs.cy) || 0) / EMU_PER_PX,
  };
  if (anchor.name === "twoCellAnchor") {
    const a = anchorToPoint(geo, cellAnchor(child(anchor, "from")));
    const b = anchorToPoint(geo, cellAnchor(child(anchor, "to")));
    return {
      left: a.x,
      top: a.y,
      width: Math.max(0, b.x - a.x),
      height: Math.max(0, b.y - a.y),
    };
  }
  if (anchor.name === "oneCellAnchor") {
    const a = anchorToPoint(geo, cellAnchor(child(anchor, "from")));
    return { left: a.x, top: a.y, ...size };
  }
  if (anchor.name === "absoluteAnchor") {
    const pos = child(anchor, "pos");
    return {
      left: (Number(pos?.attrs.x) || 0) / EMU_PER_PX,
      top: (Number(pos?.attrs.y) || 0) / EMU_PER_PX,
      ...size,
    };
  }
  return null;
}

/** How the objects of an anchor follow their cells (undefined: fully). */
function anchorPlacement(anchor: XmlNode): Shape["placement"] {
  if (anchor.name === "oneCellAnchor") return "oneCell";
  if (anchor.name === "absoluteAnchor") return "absolute";
  const { editAs } = anchor.attrs;
  return editAs === "oneCell" || editAs === "absolute" ? editAs : undefined;
}

/** Whether an anchor's XML holds custom geometry (kept as a picture). */
export function hasCustomGeometry(anchorXml: string) {
  return /<(?:\w+:)?custGeom[\s/>]/.test(anchorXml);
}

let groupSeed = 0;

/** Shapes of a drawing part (z-order = document order). */
export function readDrawingShapes(
  drawingXml: string,
  geo: AxisGeometry,
  theme: ThemeColors = DEFAULT_THEME_COLORS
): Shape[] {
  const root = find(parseXml(drawingXml), "wsDr");
  const out: Shape[] = [];
  root?.children.forEach((anchor) => {
    const box = anchorBox(anchor, geo);
    if (!box) return;
    const placement = anchorPlacement(anchor);
    const add = (shapes: Shape[]) => {
      if (placement)
        shapes.forEach((s) => {
          const own = anchorsToBox(geo, s.from, s.to);
          s.placement = placement;
          s.box = own;
        });
      out.push(...shapes);
    };
    if (find(anchor, "custGeom")) return;
    anchor.children.forEach((node) => {
      if (node.name === "sp" || node.name === "cxnSp") {
        const { rot } = readTurn(child(node, "spPr", "xfrm"));
        const turned = isQuarterTurn(rot);
        const shape = readShapeNode(
          node,
          turned ? turnedBox(box) : box,
          geo,
          theme
        );
        if (!shape) return;
        // a two-cell anchor keeps its exact cells
        if (anchor.name === "twoCellAnchor" && !turned) {
          shape.from = cellAnchor(child(anchor, "from"));
          shape.to = cellAnchor(child(anchor, "to"));
        }
        add([shape]);
      } else if (node.name === "grpSp") {
        groupSeed += 1;
        const members: Shape[] = [];
        const turn = readTurn(child(node, "grpSpPr", "xfrm"));
        readGroup(
          node,
          { ...turn, box: isQuarterTurn(turn.rot) ? turnedBox(box) : box },
          geo,
          theme,
          `group_x${Date.now().toString(36)}_${groupSeed}`,
          members
        );
        if (members.length === 1) delete members[0].group;
        add(members);
      }
    });
  });
  return out;
}

/** Zip path of the drawing part of a worksheet part, if any. */
function drawingPartOf(files: SheetImportContext["files"], sheetFile: string) {
  return internalRelationships(files, sheetFile).find((rel) =>
    rel.type.endsWith("/drawing")
  )?.target;
}

/** Sheet import feature: the sheet's drawing shapes -> `sheet.shapes`. */
export function readShapes(ctx: SheetImportContext) {
  const path = drawingPartOf(ctx.files, ctx.sheetFile);
  if (!path || typeof ctx.files[path] !== "string") return;
  const sheet = ctx.sheet as any;
  const geo = configGeometry(
    sheet.config,
    sheet.defaultRowHeight || 19,
    sheet.defaultColWidth || 73
  );
  const themePath = Object.keys(ctx.files).find((f) =>
    /^xl\/theme\/theme\d*\.xml$/.test(f)
  );
  const theme = readThemeColors(themePath ? ctx.files[themePath] : undefined);
  const shapes = readDrawingShapes(ctx.files[path], geo, theme);
  if (shapes.length) sheet.shapes = shapes;
}
