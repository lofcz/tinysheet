/**
 * The part of the canvas API that metafiles are drawn with (./emf.ts),
 * kept as SVG: for workers and servers, which have no canvas element.
 */
const MIME = "data:image/svg+xml;base64,";

const round = (n: number) => String(Math.round(n * 1000) / 1000);

function escapeText(text: string) {
  return (
    text
      // characters XML cannot hold
      .replace(/[^\t\n\r\u0020-\uD7FF\uE000-\uFFFD]/g, "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
  );
}

function base64(bytes: Uint8Array) {
  let binary = "";
  for (let i = 0; i < bytes.length; i += 0x8000)
    binary += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(binary);
}

/** RGBA pixels as a 32-bit bitmap file with an alpha mask. */
function bitmapFile(data: Uint8Array, width: number, height: number) {
  const start = 14 + 108;
  const bytes = new Uint8Array(start + data.length);
  const view = new DataView(bytes.buffer);
  view.setUint16(0, 0x4d42, true);
  view.setUint32(2, bytes.length, true);
  view.setUint32(10, start, true);
  view.setUint32(14, 108, true);
  view.setInt32(18, width, true);
  view.setInt32(22, -height, true);
  view.setUint16(26, 1, true);
  view.setUint16(28, 32, true);
  view.setUint32(30, 3, true);
  view.setUint32(34, data.length, true);
  [0xff, 0xff00, 0xff0000, 0xff000000].forEach((mask, i) =>
    view.setUint32(54 + i * 4, mask, true)
  );
  bytes.set(data, start);
  return bytes;
}

const image = (data: Uint8Array, width: number, height: number) =>
  `<image width="${width}" height="${height}" href="data:image/bmp;base64,${base64(
    bitmapFile(data, width, height)
  )}"/>`;

class SvgGradient {
  readonly stops: string[] = [];
  constructor(readonly box: string) {}
  addColorStop(offset: number, colour: string) {
    this.stops.push(`<stop offset="${round(offset)}" stop-color="${colour}"/>`);
  }
}

type Matrix = [number, number, number, number, number, number];

class SvgContext {
  fillStyle: string | SvgGradient = "#000";
  strokeStyle = "#000";
  lineWidth = 1;
  lineCap = "butt";
  lineJoin = "miter";
  miterLimit = 10;
  font = "10px sans-serif";
  textAlign = "left";
  textDecoration = "none";
  readonly parts: string[] = [];
  private matrix: Matrix = [1, 0, 0, 1, 0, 0];
  private clipId = "";
  private ids = 0;
  private readonly stack: [Matrix, string][] = [];
  private path: string[] = [];
  private dash: string[] = [];

  save() {
    this.stack.push([this.matrix, this.clipId]);
  }
  restore() {
    [this.matrix, this.clipId] = this.stack.pop() ?? [this.matrix, this.clipId];
  }
  scale(x: number, y: number) {
    this.transform(x, 0, 0, y, 0, 0);
  }
  transform(a: number, b: number, c: number, d: number, e: number, f: number) {
    const m = this.matrix;
    this.matrix = [
      m[0] * a + m[2] * b,
      m[1] * a + m[3] * b,
      m[0] * c + m[2] * d,
      m[1] * c + m[3] * d,
      m[0] * e + m[2] * f + m[4],
      m[1] * e + m[3] * f + m[5],
    ];
  }
  beginPath() {
    this.path = [];
  }
  private add(command: string, points: number[]) {
    this.path.push(command + points.map(round).join(" "));
  }
  moveTo(...p: number[]) {
    this.add("M", p);
  }
  lineTo(...p: number[]) {
    this.add("L", p);
  }
  bezierCurveTo(...p: number[]) {
    this.add("C", p);
  }
  quadraticCurveTo(...p: number[]) {
    this.add("Q", p);
  }
  closePath() {
    this.path.push("Z");
  }
  setLineDash(dash: string[]) {
    this.dash = dash;
  }
  private id() {
    this.ids += 1;
    return `d${this.ids}`;
  }
  private transformed(name: string, attrs: string, content = "") {
    const matrix = this.matrix.map((v) => Math.round(v * 1e6) / 1e6).join(" ");
    return `<${name} transform="matrix(${matrix})" ${attrs}>${content}</${name}>`;
  }
  private element(name: string, attrs: string, content = "") {
    const drawn = this.transformed(name, attrs, content);
    this.parts.push(
      this.clipId ? `<g clip-path="url(#${this.clipId})">${drawn}</g>` : drawn
    );
  }
  /** Limits what follows to the path, inside of the present clipping. */
  clip(rule: string) {
    const id = this.id();
    const inside = this.clipId ? ` clip-path="url(#${this.clipId})"` : "";
    this.parts.push(
      `<clipPath id="${id}"${inside}>${this.transformed(
        "path",
        `d="${this.path.join("") || "M0 0"}" clip-rule="${rule}"`
      )}</clipPath>`
    );
    this.clipId = id;
  }
  createLinearGradient(x1: number, y1: number, x2: number, y2: number) {
    return new SvgGradient(
      `x1="${round(x1)}" y1="${round(y1)}" x2="${round(x2)}" y2="${round(y2)}"`
    );
  }
  /** A fill that repeats RGBA pixels (in place of a canvas pattern). */
  pixelPattern(data: Uint8Array, width: number, height: number) {
    const id = this.id();
    this.parts.push(
      `<pattern id="${id}" patternUnits="userSpaceOnUse" width="${width}" height="${height}">${image(
        data,
        width,
        height
      )}</pattern>`
    );
    return `url(#${id})`;
  }
  private paint() {
    const { fillStyle } = this;
    if (typeof fillStyle === "string") return fillStyle;
    const id = this.id();
    this.parts.push(
      `<linearGradient id="${id}" gradientUnits="userSpaceOnUse" ${fillStyle.box}>${fillStyle.stops.join(
        ""
      )}</linearGradient>`
    );
    return `url(#${id})`;
  }
  fill(rule: string) {
    if (!this.path.length) return;
    this.element(
      "path",
      `d="${this.path.join("")}" fill="${this.paint()}" fill-rule="${rule}"`
    );
  }
  stroke() {
    if (!this.path.length) return;
    const dash = this.dash.length
      ? ` stroke-dasharray="${this.dash.join(" ")}"`
      : "";
    this.element(
      "path",
      `d="${this.path.join("")}" fill="none" stroke="${this.strokeStyle}" stroke-width="${round(
        this.lineWidth
      )}" stroke-linecap="${this.lineCap}" stroke-linejoin="${this.lineJoin}" stroke-miterlimit="${Math.max(
        1,
        this.miterLimit
      )}"${dash}`
    );
  }
  fillText(text: string, x: number, y: number) {
    const anchor = { right: "end", center: "middle" }[this.textAlign];
    this.element(
      "text",
      `x="${round(x)}" y="${round(y)}" xml:space="preserve" fill="${this.paint()}" text-anchor="${anchor ?? "start"}" style="${escapeText(
        `font:${this.font};text-decoration:${this.textDecoration}`
      )}"`,
      escapeText(text)
    );
  }
  /** Draws RGBA pixels, one unit each (in place of a second canvas). */
  drawPixels(data: Uint8Array, width: number, height: number) {
    this.element("g", "", image(data, width, height));
  }
}

export class SvgCanvas {
  width = 300;
  height = 150;
  private readonly context = new SvgContext();

  getContext() {
    return this.context;
  }
  setAttribute() {}
  toDataURL() {
    const { width, height } = this;
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}">${this.context.parts.join(
      ""
    )}</svg>`;
    return MIME + base64(new TextEncoder().encode(svg));
  }
}
