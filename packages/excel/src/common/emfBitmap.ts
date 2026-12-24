/**
 * Bitmaps of metafile records: device-independent bitmaps in every form
 * ([MS-WMF] 2.2.2.9) and the ways records put them on the page (raster
 * operations, alpha blending, masks, a transparent colour). The records are
 * untrusted: reads past them give zero, and the pixels a picture may ask for
 * are counted.
 */

export type Pixels = {
  width: number;
  height: number;
  /** RGBA from the top left; the fourth byte is what the file has there. */
  data: Uint8Array;
};

export type DibPlace = {
  /** Header and colour table, pixels: offsets in the record. */
  info: number;
  bits: number;
  bitsSize: number;
  /** 0: colours in the table, 1: numbers of the selected palette. */
  usage: number;
  /** The record has this many rows only, not all of the bitmap's. */
  rows?: number;
};

export type Budget = { pixels: number };

export type Colour = [number, number, number];

const u16 = (b: Uint8Array, p: number) =>
  (b[p] | (b[p + 1] << 8)) & 0xffff || 0;
const i32 = (b: Uint8Array, p: number) =>
  b[p] | (b[p + 1] << 8) | (b[p + 2] << 16) | (b[p + 3] << 24);
const u32 = (b: Uint8Array, p: number) => i32(b, p) >>> 0;

const MASKS_555 = [0x7c00, 0x3e0, 0x1f, 0];
const MASKS_888 = [0xff0000, 0xff00, 0xff, 0xff000000];

/** Reads the bits under a mask as 0–255. */
function channel(mask: number) {
  if (!mask) return () => 0;
  let shift = 0;
  while (((mask >>> shift) & 1) === 0) shift += 1;
  const most = mask >>> shift;
  return (v: number) => Math.round((((v & mask) >>> shift) * 255) / most);
}

/** Colour numbers of a run-length coded bitmap, from its first row on. */
function runs(
  b: Uint8Array,
  from: number,
  end: number,
  w: number,
  h: number,
  four: boolean
) {
  const out = new Uint8Array(w * h);
  let x = 0;
  let y = 0;
  let p = from;
  const put = (v: number) => {
    if (x < w && y < h) out[y * w + x] = v;
    x += 1;
  };
  while (p + 1 < end && y < h) {
    const count = b[p];
    const value = b[p + 1];
    p += 2;
    if (count) {
      for (let i = 0; i < count; i += 1) {
        if (!four) put(value);
        else put(i & 1 ? value & 15 : value >> 4);
      }
    } else if (value === 0) {
      x = 0;
      y += 1;
    } else if (value === 1) break;
    else if (value === 2) {
      x += b[p] || 0;
      y += b[p + 1] || 0;
      p += 2;
    } else {
      for (let i = 0; i < value; i += 1) {
        if (!four) put(b[p + i]);
        else put(i & 1 ? b[p + (i >> 1)] & 15 : b[p + (i >> 1)] >> 4);
      }
      const bytes = four ? Math.ceil(value / 2) : value;
      p += bytes + (bytes & 1);
    }
  }
  return out;
}

export function readDib(
  rec: Uint8Array,
  { info, bits, bitsSize, usage, rows }: DibPlace,
  budget: Budget,
  palette?: Colour[]
): Pixels | null {
  const headerSize = u32(rec, info);
  const core = headerSize === 12;
  if (!core && headerSize < 40) return null;
  if (info + headerSize > rec.length) return null;
  const width = core ? u16(rec, info + 4) : i32(rec, info + 4);
  const stored = core ? u16(rec, info + 6) : i32(rec, info + 8);
  // a negative height: rows from the top down
  const height = Math.min(Math.abs(stored), rows ?? Infinity);
  const depth = u16(rec, info + (core ? 10 : 14));
  const compression = core ? 0 : u32(rec, info + 16);
  if (width < 1 || height < 1) return null;
  if (![1, 4, 8, 16, 24, 32].includes(depth)) return null;
  // PNG and JPEG (4, 5) are for printers only
  const coded = compression === 1 || compression === 2;
  const masked = compression === 3 || compression === 6;
  if (compression && !coded && !masked) return null;
  if (coded && depth !== (compression === 1 ? 8 : 4)) return null;
  if (masked && depth !== 16 && depth !== 32) return null;
  const stride = Math.floor((width * depth + 31) / 32) * 4;
  if (!coded && bits + stride * height > rec.length) return null;
  if (width * height > budget.pixels) return null;
  budget.pixels -= width * height;

  // channels: from the header, or behind a short one
  let masks = depth === 16 ? MASKS_555 : MASKS_888;
  let table = info + headerSize;
  if (masked) {
    const at = info + 40;
    const alpha = headerSize >= 56 || compression === 6;
    masks = [0, 4, 8].map((o) => u32(rec, at + o));
    masks.push(alpha ? u32(rec, at + 12) : 0);
    if (headerSize === 40) table += compression === 6 ? 16 : 12;
  }
  const colour = (index: number): Colour => {
    if (usage === 1) return palette?.[u16(rec, table + index * 2)] ?? [0, 0, 0];
    const p = table + index * (core ? 3 : 4);
    return [rec[p + 2] || 0, rec[p + 1] || 0, rec[p] || 0];
  };
  const colours: Colour[] = [];
  if (depth <= 8)
    for (let i = 0; i < 1 << depth; i += 1) colours.push(colour(i));
  const [red, green, blue, opacity] = masks.map(channel);
  const indexes = coded
    ? runs(
        rec,
        bits,
        Math.min(rec.length, bits + (bitsSize || rec.length)),
        width,
        height,
        depth === 4
      )
    : null;

  const data = new Uint8Array(width * height * 4);
  for (let y = 0; y < height; y += 1) {
    const line = stored < 0 ? y : height - 1 - y;
    const row = bits + line * stride;
    for (let x = 0; x < width; x += 1) {
      const to = (y * width + x) * 4;
      if (depth <= 8) {
        let index: number;
        if (indexes) index = indexes[line * width + x];
        else if (depth === 8) index = rec[row + x];
        else if (depth === 4)
          index = (rec[row + (x >> 1)] >> (x & 1 ? 0 : 4)) & 15;
        else index = (rec[row + (x >> 3)] >> (7 - (x & 7))) & 1;
        const c = colours[index];
        data[to] = c[0];
        data[to + 1] = c[1];
        data[to + 2] = c[2];
        data[to + 3] = 255;
      } else if (depth === 24) {
        const at = row + x * 3;
        data[to] = rec[at + 2];
        data[to + 1] = rec[at + 1];
        data[to + 2] = rec[at];
        data[to + 3] = 255;
      } else {
        const v = depth === 16 ? u16(rec, row + x * 2) : u32(rec, row + x * 4);
        data[to] = red(v);
        data[to + 1] = green(v);
        data[to + 2] = blue(v);
        data[to + 3] = masks[3] ? opacity(v) : 255;
      }
    }
  }
  return { width, height, data };
}

/** A box: corner and size, which may be negative (mirrored). */
export type Box = [x: number, y: number, width: number, height: number];

/**
 * The part of a bitmap a record takes and where it goes; what lies outside
 * of the bitmap leaves its place on the page empty.
 */
export function crop(
  size: { width: number; height: number },
  from: Box,
  to: Box
) {
  const axis = (
    at: number,
    length: number,
    limit: number,
    d: number,
    dl: number
  ) => {
    const scale = length ? dl / length : 0;
    const start = Math.min(at, at + length);
    const end = Math.max(at, at + length);
    const a = Math.max(0, start);
    const b = Math.min(limit, end);
    const first = length < 0 ? b : a;
    const last = length < 0 ? a : b;
    return {
      a,
      n: b - a,
      d: d + (first - at) * scale,
      dl: (last - first) * scale,
    };
  };
  const h = axis(from[0], from[2], size.width, to[0], to[2]);
  const v = axis(from[1], from[3], size.height, to[1], to[3]);
  if (h.n < 1 || v.n < 1) return null;
  return {
    source: [h.a, v.a, h.n, v.n] as Box,
    dest: [h.d, v.d, h.dl, v.dl] as Box,
  };
}

export type Transfer = {
  /** Ternary raster operation: the second byte of a ROP3 code. */
  rop: number;
  brush: Colour;
  /** Chooses `rop` (set) or `background` for each pixel. */
  mask?: { pixels: Pixels; x: number; y: number };
  background?: number;
  blend?: { constant: number; perPixel: boolean };
  /** This colour is not drawn (TRANSPARENTBLT). */
  key?: Colour;
};

/** `rop` on bytes of brush, source and page. */
function operate(rop: number, p: number, s: number, d: number) {
  let out = 0;
  for (let i = 0; i < 8; i += 1) {
    if ((rop >> i) & 1)
      out |= (i & 4 ? p : ~p) & (i & 2 ? s : ~s) & (i & 1 ? d : ~d);
  }
  return out & 255;
}

/**
 * What an operation leaves of a colour (null: the page as it is). The page
 * below is not known, only that it is white where nothing was drawn. Where
 * the result depends on it, a mask is drawn as over white and what is added
 * to it as over the black the mask left: the two steps icons are drawn in.
 */
function result(rop: number, p: Colour, s: Colour): Colour | null {
  const black = s.map((v, i) => operate(rop, p[i], v, 0));
  const white = s.map((v, i) => operate(rop, p[i], v, 255));
  const keeps = black.every((v) => v === 0) && white.every((v) => v === 255);
  if (keeps) return null;
  return (black.every((v) => v === 0) ? white : black) as Colour;
}

/** Operations that do not look at the source. */
export const usesSource = (rop: number) => ((rop >> 2) & 0x33) !== (rop & 0x33);
const usesBrush = (rop: number) => rop >> 4 !== (rop & 15);

/** The colour a record without a bitmap fills its box with. */
export function plainResult(rop: number, brush: Colour | null): Colour | null {
  // DSTINVERT, and a brush that is none
  if (rop === 0x55 || (usesBrush(rop) && !brush)) return null;
  return result(rop, brush ?? [0, 0, 0], [0, 0, 0]);
}

/** The pixels a record draws, with their opacity. */
export function transfer(
  image: Pixels,
  [x0, y0, width, height]: Box,
  o: Transfer
): Pixels {
  const data = new Uint8Array(width * height * 4);
  const cache = new Map<number, Colour | null>();
  const copy = o.rop === 0xcc && !o.mask;
  for (let y = 0; y < height; y += 1) {
    for (let x = 0; x < width; x += 1) {
      const from = ((y0 + y) * image.width + x0 + x) * 4;
      const to = (y * width + x) * 4;
      let r = image.data[from];
      let g = image.data[from + 1];
      let b = image.data[from + 2];
      let a = 255;
      if (o.blend) {
        a = o.blend.perPixel ? image.data[from + 3] : 255;
        if (o.blend.perPixel && a) {
          // the colours are stored multiplied by their opacity
          r = Math.min(255, Math.round((r * 255) / a));
          g = Math.min(255, Math.round((g * 255) / a));
          b = Math.min(255, Math.round((b * 255) / a));
        }
        a = Math.round((a * o.blend.constant) / 255);
      } else if (o.key) {
        if (r === o.key[0] && g === o.key[1] && b === o.key[2]) a = 0;
      } else if (!copy) {
        let { rop } = o;
        if (o.mask) {
          const { pixels, x: mx, y: my } = o.mask;
          const px = mx + x0 + x;
          const py = my + y0 + y;
          const inside =
            px >= 0 && py >= 0 && px < pixels.width && py < pixels.height;
          if (!inside || !pixels.data[(py * pixels.width + px) * 4])
            rop = o.background ?? 0xaa;
        }
        const key = (rop * 0x1000000 + ((r << 16) | (g << 8) | b)) as number;
        let c = cache.get(key);
        if (c === undefined) {
          c = result(rop, o.brush, [r, g, b]);
          if (cache.size < 65536) cache.set(key, c);
        }
        if (!c) a = 0;
        else [r, g, b] = c;
      }
      if (!a) continue;
      data[to] = r;
      data[to + 1] = g;
      data[to + 2] = b;
      data[to + 3] = a;
    }
  }
  return { width, height, data };
}

/** Lays pixels over others of the same size. */
export function overlay({ data }: Pixels, { data: under }: Pixels) {
  for (let i = 0; i < data.length; i += 4)
    if (!data[i + 3]) data.set(under.subarray(i, i + 4), i);
}

/** Hatched brushes ([MS-WMF] 2.1.1.12) as a tile of 8 by 8 pixels. */
export function hatch(style: number, line: Colour, ground: Colour | null) {
  const data = new Uint8Array(8 * 8 * 4);
  for (let y = 0; y < 8; y += 1)
    for (let x = 0; x < 8; x += 1) {
      const down = x === y;
      const up = x === 7 - y;
      const on = [y === 4, x === 4, down, up, x === 4 || y === 4, down || up][
        style
      ];
      const c = on ? line : ground;
      if (c) data.set([...c, 255], (y * 8 + x) * 4);
    }
  return { width: 8, height: 8, data };
}

/** The mean colour of a tile. */
export function meanColour({ data }: Pixels): Colour {
  const sum = [0, 0, 0];
  for (let i = 0; i < data.length; i += 4)
    for (let c = 0; c < 3; c += 1) sum[c] += data[i + c];
  return sum.map((v) => Math.round((v * 4) / data.length)) as Colour;
}

/** A triangle whose colour runs between its corners, in its own box. */
export function shadedTriangle(
  corners: { x: number; y: number; colour: number[] }[],
  side: number
) {
  const xs = corners.map((c) => c.x);
  const ys = corners.map((c) => c.y);
  const x0 = Math.min(...xs);
  const y0 = Math.min(...ys);
  const w = Math.max(...xs) - x0;
  const h = Math.max(...ys) - y0;
  const [a, b, c] = corners;
  const area = (b.y - c.y) * (a.x - c.x) + (c.x - b.x) * (a.y - c.y);
  if (!area) return null;
  const data = new Uint8Array(side * side * 4);
  for (let j = 0; j < side; j += 1)
    for (let i = 0; i < side; i += 1) {
      const x = x0 + ((i + 0.5) / side) * w;
      const y = y0 + ((j + 0.5) / side) * h;
      const p = ((b.y - c.y) * (x - c.x) + (c.x - b.x) * (y - c.y)) / area;
      const q = ((c.y - a.y) * (x - c.x) + (a.x - c.x) * (y - c.y)) / area;
      const r = 1 - p - q;
      if (p < 0 || q < 0 || r < 0) continue;
      const at = (j * side + i) * 4;
      for (let k = 0; k < 3; k += 1)
        data[at + k] = p * a.colour[k] + q * b.colour[k] + r * c.colour[k];
      data[at + 3] = 255;
    }
  return {
    pixels: { width: side, height: side, data },
    box: [x0, y0, w, h] as Box,
  };
}
