/**
 * Windows metafiles ([MS-WMF]). Their records are the 16-bit relatives of
 * those of enhanced metafiles, so they are written as such and played by
 * the same code (emf.ts), which draws them and sets the limits.
 *
 * The file is untrusted: a record is read inside its own bytes only, one that
 * is too short for its fields is passed over, and what is written is limited
 * by the size of the file.
 */
import { FromEMF } from "./emf";
import { decodeCharset, SYMBOL_CHARSET } from "./metafileText";

const PLACEABLE_KEY = 0x9ac6cdd7;
/** Pixels per inch of the drawn page. */
const DPI = 96;
/** The longest side of a picture that does not tell its size. */
const UNKNOWN_SIDE = 1024;
const MAX_SIDE = 32767;
const MAX_OBJECTS = 0x10000;
const MAX_SAVED = 4096;

/** Text options kept: a filled box, a clipping one, numbers of glyphs. */
const TEXT_OPTIONS = 2 | 4 | 0x10;

/** Units per inch of the metric and English map modes; y runs up. */
const METRIC: Record<number, number> = {
  2: 254,
  3: 2540,
  4: 100,
  5: 1000,
  6: 1440,
};

const FIGURES: Record<number, string> = {
  0x17: "ARC",
  0x18: "ELLIPSE",
  0x1a: "PIE",
  0x1b: "RECTANGLE",
  0x1c: "ROUNDRECT",
  0x30: "CHORD",
};

type Font = { charset: number };
type Region = {
  /** Left, top, right and bottom, in one list. */
  boxes: number[];
  bounds: number[];
  /** As in a record of an enhanced metafile, once one needs it. */
  data?: Uint8Array;
};
type Item =
  | { kind: "font"; font: Font }
  | { kind: "palette"; entries: Uint8Array }
  | { kind: "region"; region: Region }
  | { kind: "other" };

type Window = { org: number[]; ext: number[] };

/** What SAVEDC keeps and records after it need. */
type Dc = {
  org: number[];
  ext: number[] | null;
  mode: number;
  font: Font;
  palette: number;
  ink: number;
  ground: number;
};

/** The lowest free places of the object table ([MS-WMF] 3.1.4.1). */
class ObjectTable {
  private items: (Item | undefined)[] = [];
  private taken = new Uint32Array(MAX_OBJECTS / 32);
  /** All words before this one are full. */
  private first = 0;

  add(item: Item) {
    let word = this.first;
    while (this.taken[word] === 0xffffffff) word += 1;
    this.first = word;
    if (word >= this.taken.length) return null;
    const bit = 31 - Math.clz32(~this.taken[word] & (this.taken[word] + 1));
    this.taken[word] |= 1 << bit;
    const index = word * 32 + bit;
    this.items[index] = item;
    return index;
  }

  get(index: number) {
    return this.items[index];
  }

  remove(index: number) {
    if (!this.items[index]) return false;
    this.items[index] = undefined;
    this.first = Math.min(this.first, index >> 5);
    this.taken[index >> 5] &= ~(1 << (index & 31));
    return true;
  }
}

const EMF_SIGNATURE = 0x464d4520;

/**
 * Whether a metafile is of the old kind. Applications mix up the suffixes;
 * where the file does not tell, `named` does.
 */
export function isWmf(buffer: ArrayBuffer | Uint8Array, named: boolean) {
  const file = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
  if (file.length < 44) return named;
  const view = new DataView(file.buffer, file.byteOffset, file.length);
  if (view.getUint32(0, true) === PLACEABLE_KEY) return true;
  return named && view.getUint32(40, true) !== EMF_SIGNATURE;
}

/** The enhanced metafile that applications store with an old one. */
function embeddedEmf(chunks: Uint8Array[], size: number) {
  const length = chunks.reduce((sum, c) => sum + c.length, 0);
  if (!length || length !== size) return null;
  const out = joined(chunks, length);
  const view = new DataView(out.buffer);
  // a header and its signature, " EMF"
  return size >= 88 &&
    view.getUint32(0, true) === 1 &&
    view.getUint32(40, true) === EMF_SIGNATURE
    ? out
    : null;
}

function joined(parts: Uint8Array[], length: number) {
  const out = new Uint8Array(length);
  let at = 0;
  parts.forEach((part) => {
    out.set(part, at);
    at += part.length;
  });
  return out;
}

/** A device-independent bitmap whose parts follow each other. */
function dibParts(dib: Uint8Array, usage: number) {
  if (dib.length < 12) return null;
  const view = new DataView(dib.buffer, dib.byteOffset, dib.length);
  const header = view.getUint32(0, true);
  const core = header === 12;
  if ((!core && header < 40) || header > dib.length) return null;
  const depth = view.getUint16(core ? 10 : 14, true);
  const compression = core ? 0 : view.getUint32(16, true);
  const used = core ? 0 : view.getUint32(32, true);
  const entry = usage === 1 ? 2 : core ? 3 : 4;
  let bits = header;
  if (header === 40 && compression === 3) bits += 12;
  if (depth <= 8)
    bits += (used ? Math.min(used, 1 << depth) : 1 << depth) * entry;
  else bits += used * entry;
  if (bits >= dib.length) return null;
  const height = core ? view.getUint16(6, true) : view.getInt32(8, true);
  return { bits, depth, core, height };
}

/** A bitmap in the layout of a device as a device-independent one. */
function bitmap16(
  rec: Uint8Array,
  at: number,
  bits: number,
  colours: number[]
) {
  if (rec.length < at + 10) return null;
  const view = new DataView(rec.buffer, rec.byteOffset, rec.length);
  const width = view.getInt16(at + 2, true);
  const height = view.getInt16(at + 4, true);
  const depth = rec[at + 9];
  // others have the colours of a device that nobody knows
  if (width < 1 || height < 1 || ![1, 16, 24, 32].includes(depth)) return null;
  const from = ((width * depth + 15) >> 4) << 1;
  const to = ((width * depth + 31) >> 5) << 2;
  if (bits + from * height > rec.length) return null;
  const table = depth === 1 ? 8 : 0;
  const out = new Uint8Array(40 + table + to * height);
  const dib = new DataView(out.buffer);
  dib.setUint32(0, 40, true);
  dib.setInt32(4, width, true);
  dib.setInt32(8, -height, true);
  dib.setUint16(12, 1, true);
  dib.setUint16(14, depth, true);
  if (table)
    colours.forEach((c, i) => {
      // blue comes first here
      dib.setUint8(40 + i * 4, (c >> 16) & 255);
      dib.setUint8(41 + i * 4, (c >> 8) & 255);
      dib.setUint8(42 + i * 4, c & 255);
    });
  for (let y = 0; y < height; y += 1) {
    const row = bits + y * from;
    out.set(rec.subarray(row, row + from), 40 + table + y * to);
  }
  return out;
}

function boundsOf([l, t, r, b]: number[], upwards: boolean): Window {
  if (l > r) return { org: [0, 0], ext: [1, 1] };
  const [w, h] = [Math.max(1, r - l), Math.max(1, b - t)];
  return upwards ? { org: [l, b], ext: [w, -h] } : { org: [l, t], ext: [w, h] };
}

/** The bytes of a Windows metafile as those of an enhanced one. */
export function wmfToEmf(buffer: ArrayBuffer | Uint8Array): Uint8Array {
  const file = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
  const all = new DataView(file.buffer, file.byteOffset, file.length);
  const type = FromEMF.C;

  const parts: Uint8Array[] = [];
  let length = 0;
  let room = file.length * 32 + 65536;
  /** A record of 32-bit values and bytes that follow them. */
  const emit = (name: string, values: number[], ...tail: Uint8Array[]) => {
    const head = 8 + values.length * 4;
    let size = head;
    for (const t of tail) size += t.length;
    size = (size + 3) & ~3;
    if (size > room) return;
    room -= size;
    const words = new Int32Array(size / 4);
    words[0] = type[`EMR_${name}`];
    words[1] = size;
    words.set(values, 2);
    const out = new Uint8Array(words.buffer);
    let at = head;
    for (const t of tail) {
      out.set(t, at);
      at += t.length;
    }
    parts.push(out);
    length += size;
  };
  const NO_BOUNDS = [0, 0, 0, 0];

  let start = 0;
  let box: number[] | null = null;
  let inch = 0;
  if (file.length >= 22 && all.getUint32(0, true) === PLACEABLE_KEY) {
    const b = [6, 8, 10, 12].map((p) => all.getInt16(p, true));
    if (b[0] !== b[2] && b[1] !== b[3]) box = b;
    inch = all.getUint16(14, true) || 1440;
    start = 22;
  }

  // what the page shows: the box of the header, else the first window that is
  // drawn in, else all that is drawn
  let page: Window | null = null;
  const drawn = [Infinity, Infinity, -Infinity, -Infinity];
  let dc: Dc = {
    org: box ? [box[0], box[1]] : [0, 0],
    ext: box ? [box[2] - box[0], box[3] - box[1]] : null,
    mode: 1,
    font: { charset: 0 },
    palette: -1,
    ink: 0,
    ground: 0xffffff,
  };
  const saved: Dc[] = [];
  let depth = 0;
  const touch = (...points: number[]) => {
    if (!page && dc.ext && !METRIC[dc.mode])
      page = { org: dc.org, ext: dc.ext };
    if (page) return;
    for (let i = 0; i + 1 < points.length; i += 2) {
      drawn[0] = Math.min(drawn[0], points[i]);
      drawn[1] = Math.min(drawn[1], points[i + 1]);
      drawn[2] = Math.max(drawn[2], points[i]);
      drawn[3] = Math.max(drawn[3], points[i + 1]);
    }
  };
  const window = () => {
    emit("SETWINDOWORGEX", dc.org);
    if (dc.ext && !METRIC[dc.mode]) emit("SETWINDOWEXTEX", dc.ext);
  };

  const table = new ObjectTable();
  /** Takes a place for an object, also for one that cannot be used. */
  const create = (item: Item) => table.add(item);

  const regionData = (region: Region) => {
    const { boxes } = region;
    if (!region.data) {
      const out = new Int32Array(8 + boxes.length);
      out.set([32, 1, boxes.length / 4, boxes.length * 4]);
      out.set(boxes, 8);
      region.data = new Uint8Array(out.buffer);
    }
    return region.data;
  };
  const regionAt = (index: number) => {
    const item = table.get(index);
    return item?.kind === "region" ? item.region : null;
  };

  const chunks: Uint8Array[] = [];
  let embedded = 0;

  let off = start + 18;
  if (file.length >= start + 4) {
    const words = all.getUint16(start + 2, true);
    if (words >= 9) off = start + words * 2;
  }
  while (off + 6 <= file.length) {
    const size = all.getUint32(off, true) * 2;
    if (size < 6 || size > file.length - off) break;
    const rec = file.subarray(off, off + size);
    const view = new DataView(rec.buffer, rec.byteOffset, rec.length);
    off += size;
    const call = view.getUint16(4, true);
    // the high byte only counts the parameters
    const name = call & 0xff;
    if (name === 0) break;
    const u16 = (p: number) => (p + 2 <= size ? view.getUint16(p, true) : 0);
    const i16 = (p: number) => (p + 2 <= size ? view.getInt16(p, true) : 0);
    const u32 = (p: number) => (p + 4 <= size ? view.getUint32(p, true) : 0);
    const has = (words: number) => size >= 6 + words * 2;
    /** Parameters are stored from the last to the first. */
    const args = (count: number, at = 6) =>
      Array.from({ length: count }, (_, i) => i16(at + (count - 1 - i) * 2));

    /** A bitmap, or none, in a box of the page. */
    const blit = (
      to: number[],
      from: number[],
      rop: number,
      dib: Uint8Array | null
    ) => {
      const cut = dib && dibParts(dib, 0);
      if (dib && !cut) return;
      const [x, y, w, h] = to;
      touch(x, y, x + w, y + h);
      const one = 0x3f800000;
      const head = 108;
      emit(
        "STRETCHBLT",
        [
          ...[...NO_BOUNDS, x, y, w, h, rop, from[0], from[1]],
          ...[one, 0, 0, one, 0, 0, 0, 0],
          ...(cut
            ? [head, cut.bits, head + cut.bits, dib!.length - cut.bits]
            : [0, 0, 0, 0]),
          ...[from[2], from[3]],
        ],
        ...(cut ? [dib!] : [])
      );
    };
    /** Rows of the source are counted from the bottom one. */
    const stretch = (
      to: number[],
      from: number[],
      rop: number,
      usage: number,
      dib: Uint8Array
    ) => {
      const cut = dibParts(dib, usage);
      if (!cut) return;
      const [x, y, w, h] = to;
      touch(x, y, x + w, y + h);
      emit(
        "STRETCHDIBITS",
        [
          ...[...NO_BOUNDS, x, y, ...from],
          ...[80, cut.bits, 80 + cut.bits, dib.length - cut.bits],
          ...[usage, rop, w, h],
        ],
        dib
      );
    };
    const text = (
      x: number,
      y: number,
      bytes: Uint8Array,
      options: number,
      rect: number[],
      width: number
    ) => {
      const { charset } = dc.font;
      const str = decodeCharset(bytes, charset);
      const letters = new Uint8Array(str.length * 2 + (str.length & 1) * 2);
      for (let i = 0; i < str.length; i += 1) {
        letters[i * 2] = str.charCodeAt(i);
        letters[i * 2 + 1] = str.charCodeAt(i) >> 8;
      }
      // the sum of the widths is what counts
      const dx = new Uint8Array(str.length * 4);
      if (dx.length && width > 0)
        new DataView(dx.buffer).setInt32(0, width, true);
      touch(x, y);
      const head = 76;
      emit(
        "EXTTEXTOUTW",
        [
          ...[...NO_BOUNDS, 1, 0, 0, x, y],
          ...[str.length, head, options & TEXT_OPTIONS, ...rect],
          head + letters.length,
        ],
        letters,
        dx
      );
    };

    switch (name) {
      case 0x1e: // SAVEDC
        depth += 1;
        if (saved.length < MAX_SAVED) saved.push(dc);
        emit("SAVEDC", []);
        break;
      case 0x27: {
        // RESTOREDC: a number from the first one on, or counted back
        const n = i16(6);
        const back = n < 0 ? -n : depth - n + 1;
        if (n === 0 || back < 1 || back > depth) break;
        depth -= back;
        if (depth < saved.length) {
          dc = saved[depth];
          saved.length = depth;
        }
        emit("RESTOREDC", [-back]);
        break;
      }
      case 0x02:
        emit("SETBKMODE", [u16(6)]);
        break;
      case 0x03:
        // the picture is laid out on its page, whatever the device was
        dc = { ...dc, mode: u16(6) };
        break;
      case 0x04:
        emit("SETROP2", [u16(6)]);
        break;
      case 0x06:
        emit("SETPOLYFILLMODE", [u16(6)]);
        break;
      case 0x2e:
        emit("SETTEXTALIGN", [u16(6)]);
        break;
      case 0x01:
        dc = { ...dc, ground: u32(6) };
        emit("SETBKCOLOR", [u32(6)]);
        break;
      case 0x09:
        dc = { ...dc, ink: u32(6) };
        emit("SETTEXTCOLOR", [u32(6)]);
        break;
      case 0x0b: // SETWINDOWORG
      case 0x0f: {
        // OFFSETWINDOWORG
        if (!has(2)) break;
        const by = args(2);
        dc = {
          ...dc,
          org: name === 0x0b ? by : by.map((v, i) => dc.org[i] + v),
        };
        window();
        break;
      }
      case 0x0c: {
        // SETWINDOWEXT
        const ext = args(2);
        if (!ext[0] || !ext[1]) break;
        dc = { ...dc, ext };
        window();
        break;
      }
      case 0x10: {
        // SCALEWINDOWEXT
        const [xNum, xDenom, yNum, yDenom] = args(4);
        const ext = dc.ext && [
          Math.trunc((dc.ext[0] * xNum) / xDenom),
          Math.trunc((dc.ext[1] * yNum) / yDenom),
        ];
        if (!ext?.every((v) => v && Math.abs(v) < 2 ** 31)) break;
        dc = { ...dc, ext };
        window();
        break;
      }
      case 0x13: // LINETO
      case 0x14: {
        if (!has(2)) break;
        const at = args(2);
        touch(...at);
        emit(name === 0x13 ? "LINETO" : "MOVETOEX", at);
        break;
      }
      case 0x15:
      case 0x16:
        if (has(4))
          emit(
            name === 0x15 ? "EXCLUDECLIPRECT" : "INTERSECTCLIPRECT",
            args(4)
          );
        break;
      case 0x20:
        emit("OFFSETCLIPRGN", args(2));
        break;
      case 0x18: // ELLIPSE
      case 0x1b: // RECTANGLE
      case 0x1c: // ROUNDRECT
      case 0x17: // ARC
      case 0x1a: // PIE
      case 0x30: {
        // CHORD
        const count =
          name === 0x1c ? 6 : name === 0x18 || name === 0x1b ? 4 : 8;
        if (!has(count)) break;
        const values = args(count);
        touch(...values.slice(0, 4));
        emit(FIGURES[name], values);
        break;
      }
      case 0x1f: {
        // SETPIXEL
        if (!has(4)) break;
        const at = args(2, 10);
        touch(...at);
        emit("SETPIXELV", [...at, u32(6)]);
        break;
      }
      case 0x24: // POLYGON
      case 0x25: {
        // POLYLINE
        const count = Math.min(u16(6), (size - 8) >> 2);
        if (count < 1) break;
        if (!page)
          for (let i = 0; i < count; i += 1)
            touch(i16(8 + i * 4), i16(10 + i * 4));
        emit(
          name === 0x24 ? "POLYGON16" : "POLYLINE16",
          [...NO_BOUNDS, count],
          rec.subarray(8, 8 + count * 4)
        );
        break;
      }
      case 0x38: {
        // POLYPOLYGON
        const count = u16(6);
        const points = 8 + count * 2;
        if (!count || points > size) break;
        const counts = Array.from({ length: count }, (_, i) => u16(8 + i * 2));
        if (!page)
          for (let p = points; p + 4 <= size; p += 4) touch(i16(p), i16(p + 2));
        emit(
          "POLYPOLYGON16",
          [...NO_BOUNDS, count, (size - points) >> 2, ...counts],
          rec.subarray(points)
        );
        break;
      }
      case 0x21: {
        // TEXTOUT
        const count = Math.max(0, i16(6));
        const at = 8 + count + (count & 1);
        if (at + 4 > size) break;
        const [x, y] = args(2, at);
        text(x, y, rec.subarray(8, 8 + count), 0, NO_BOUNDS, 0);
        break;
      }
      case 0x32: {
        // EXTTEXTOUT
        if (!has(4)) break;
        const count = Math.max(0, i16(10));
        const options = u16(12);
        const boxed = options & 6;
        const from = boxed ? 22 : 14;
        if (from + count > size) break;
        const widths = from + count + (count & 1);
        let width = 0;
        if (widths + count * 2 <= size)
          for (let i = 0; i < count; i += 1) width += i16(widths + i * 2);
        text(
          i16(8),
          i16(6),
          rec.subarray(from, from + count),
          options,
          boxed ? [14, 16, 18, 20].map(i16) : NO_BOUNDS,
          width
        );
        break;
      }
      case 0x1d: // PATBLT
        if (has(6)) {
          const [x, y, w, h] = args(4, 10);
          blit([x, y, w, h], [0, 0, 0, 0], u32(6), null);
        }
        break;
      case 0x22: // BITBLT
      case 0x40: // DIBBITBLT
      case 0x23: // STRETCHBLT
      case 0x41: {
        // DIBSTRETCHBLT
        const scaled = name === 0x23 || name === 0x41;
        const bare = size / 2 === (call >> 8) + 3;
        const rop = u32(6);
        const source = scaled ? args(4, 10) : args(2, 10);
        const next = (scaled ? 18 : 14) + (bare ? 2 : 0);
        if (next + 8 > size) break;
        const to = args(4, next);
        let dib: Uint8Array | null = null;
        if (!bare) {
          dib =
            name === 0x40 || name === 0x41
              ? rec.subarray(next + 8)
              : bitmap16(rec, next + 8, next + 18, [dc.ink, dc.ground]);
          if (!dib) break;
        }
        blit(to, scaled ? source : [...source, to[2], to[3]], rop, dib);
        break;
      }
      case 0x43: {
        // STRETCHDIB
        if (!has(11)) break;
        const values = args(8, 12);
        const [x, y, w, h, sx, sy, sw, sh] = values;
        stretch(
          [x, y, w, h],
          [sx, sy, sw, sh],
          u32(6),
          u16(10),
          rec.subarray(28)
        );
        break;
      }
      case 0x33: {
        // SETDIBTODEV: may have some of the rows only
        if (!has(9)) break;
        const [x, y, w, h, sx, sy, first, rows] = args(8, 8);
        let dib = rec.subarray(24);
        const cut = dibParts(dib, u16(6));
        if (!cut) break;
        if (rows > 0 && rows < Math.abs(cut.height)) {
          dib = dib.slice();
          const height = new DataView(dib.buffer);
          if (cut.core) height.setUint16(6, rows, true);
          else height.setInt32(8, Math.sign(cut.height) * rows, true);
        }
        stretch([x, y, w, h], [sx, sy - first, w, h], 0xcc0020, u16(6), dib);
        break;
      }

      case 0x2d: {
        // SELECTOBJECT
        const index = u16(6);
        const item = table.get(index);
        if (!item) break;
        if (item.kind === "font") dc = { ...dc, font: item.font };
        if (item.kind === "region") clipTo(item.region);
        else if (item.kind !== "palette") emit("SELECTOBJECT", [index + 1]);
        break;
      }
      case 0x2c: {
        // SELECTCLIPREGION: none takes the clipping away
        const region = regionAt(u16(6));
        if (region) clipTo(region);
        else if (!table.get(u16(6))) emit("EXTSELECTCLIPRGN", [0, 5]);
        break;
      }
      case 0x34: {
        // SELECTPALETTE
        const index = u16(6);
        if (table.get(index)?.kind !== "palette") break;
        dc = { ...dc, palette: index };
        emit("SELECTPALETTE", [index + 1]);
        break;
      }
      case 0xf0:
        if (table.remove(u16(6))) emit("DELETEOBJECT", [u16(6) + 1]);
        break;
      case 0xfa: {
        // CREATEPENINDIRECT
        const index = create({ kind: "other" });
        if (index != null && has(5))
          emit("CREATEPEN", [index + 1, u16(6), i16(8), 0, u32(12)]);
        break;
      }
      case 0xfc: {
        // CREATEBRUSHINDIRECT
        const index = create({ kind: "other" });
        if (index != null && has(3))
          emit("CREATEBRUSHINDIRECT", [index + 1, u16(6), u32(8), u16(12)]);
        break;
      }
      case 0xfb: {
        // CREATEFONTINDIRECT
        const charset = size > 19 ? rec[19] : 0;
        const index = create({ kind: "font", font: { charset } });
        if (index == null || size < 24) break;
        const end = rec.indexOf(0, 24);
        const face = decodeCharset(
          rec.subarray(24, Math.min(end < 0 ? size : end, 56)),
          charset === SYMBOL_CHARSET ? 0 : charset
        ).slice(0, 31);
        const letters = new Uint8Array(64);
        for (let i = 0; i < face.length; i += 1) {
          letters[i * 2] = face.charCodeAt(i);
          letters[i * 2 + 1] = face.charCodeAt(i) >> 8;
        }
        // letters stand on the line, whatever way that runs
        const turn = i16(10);
        emit(
          "EXTCREATEFONTINDIRECTW",
          [index + 1, i16(6), i16(8), turn, turn, i16(14)],
          rec.subarray(16, 24),
          letters
        );
        break;
      }
      case 0xf7: {
        // CREATEPALETTE
        const count = Math.min(u16(8), (size - 10) >> 2);
        const entries = rec.slice(10, 10 + Math.max(0, count) * 4);
        const index = create({ kind: "palette", entries });
        if (index != null) palette(index, entries);
        break;
      }
      case 0x37: // SETPALENTRIES
      case 0x36: // ANIMATEPALETTE
      case 0x39: {
        // RESIZEPALETTE
        const item = table.get(dc.palette);
        if (item?.kind !== "palette") break;
        let { entries } = item;
        if (name === 0x39) {
          entries = new Uint8Array(Math.min(u16(6), 1024) * 4);
          entries.set(item.entries.subarray(0, entries.length));
        } else {
          const at = u16(6) * 4;
          const more = rec.subarray(10, 10 + u16(8) * 4);
          if (at >= entries.length) break;
          entries = entries.slice();
          entries.set(more.subarray(0, entries.length - at), at);
        }
        item.entries = entries;
        palette(dc.palette, entries);
        emit("SELECTPALETTE", [dc.palette + 1]);
        break;
      }
      case 0xf9: {
        // CREATEPATTERNBRUSH: 32 bytes in front of the pixels
        const index = create({ kind: "other" });
        const dib = bitmap16(rec, 6, 38, [0, 0xffffff]);
        if (index != null && dib) pattern(index, dib, 0, rec[15] === 1);
        break;
      }
      case 0x42: {
        // DIBCREATEPATTERNBRUSH
        const index = create({ kind: "other" });
        if (index == null || size < 10) break;
        const plain = u16(6) === 3;
        pattern(index, rec.subarray(10), plain ? 0 : u16(8), plain);
        break;
      }
      case 0xff: {
        // CREATEREGION
        const boxes: number[] = [];
        const bounds = [Infinity, Infinity, -Infinity, -Infinity];
        const scans = i16(16);
        let at = 28;
        for (let i = 0; i < scans && at + 6 <= size; i += 1) {
          const count = u16(at);
          const [top, bottom] = [i16(at + 2), i16(at + 4)];
          if (at + 6 + count * 2 > size) break;
          for (let k = 0; k + 1 < count; k += 2) {
            const [left, right] = [i16(at + 6 + k * 2), i16(at + 8 + k * 2)];
            boxes.push(left, top, right, bottom);
            bounds[0] = Math.min(bounds[0], left);
            bounds[1] = Math.min(bounds[1], top);
            bounds[2] = Math.max(bounds[2], right);
            bounds[3] = Math.max(bounds[3], bottom);
          }
          at += 8 + count * 2;
        }
        create({ kind: "region", region: { boxes, bounds } });
        break;
      }
      case 0x28: // FILLREGION
      case 0x29: {
        // FRAMEREGION
        const region = regionAt(u16(6));
        if (!region) break;
        touch(...region.bounds);
        const data = regionData(region);
        const brush = u16(8) + 1;
        if (name === 0x28)
          emit("FILLRGN", [...NO_BOUNDS, data.length, brush], data);
        else
          emit(
            "FRAMERGN",
            [...NO_BOUNDS, data.length, brush, i16(12), i16(10)],
            data
          );
        break;
      }
      case 0x2b: {
        // PAINTREGION
        const region = regionAt(u16(6));
        if (!region) break;
        touch(...region.bounds);
        const data = regionData(region);
        emit("PAINTRGN", [...NO_BOUNDS, data.length], data);
        break;
      }
      case 0x26: {
        // ESCAPE: a part of an enhanced metafile
        if (
          u16(6) === 0x0f &&
          size > 44 &&
          u32(10) === 0x43464d57 &&
          u32(14) === 1
        ) {
          embedded = u32(40);
          chunks.push(rec.subarray(44, Math.min(size, 44 + u32(32))));
        }
        break;
      }
      // what needs the pixels of the page (flood fills, inverted regions) or
      // says how to scale and space on a device changes nothing
      default:
        break;
    }
  }

  function clipTo({ boxes }: Region) {
    // (the path takes 24 bytes for each box)
    if (boxes.length * 6 + 64 > room) return;
    // as a path: regions of enhanced metafiles are in pixels of the device
    emit("BEGINPATH", []);
    for (let i = 0; i < boxes.length; i += 4)
      emit("RECTANGLE", boxes.slice(i, i + 4));
    emit("ENDPATH", []);
    emit("SELECTCLIPPATH", [5]);
  }
  function palette(index: number, entries: Uint8Array) {
    const head = new Uint8Array(4);
    new DataView(head.buffer).setUint16(2, entries.length / 4, true);
    emit("CREATEPALETTE", [index + 1], head, entries);
  }
  function pattern(
    index: number,
    dib: Uint8Array,
    usage: number,
    plain: boolean
  ) {
    const cut = dibParts(dib, usage);
    if (!cut) return;
    emit(
      plain && cut.depth === 1 ? "CREATEMONOBRUSH" : "CREATEDIBPATTERNBRUSHPT",
      [
        ...[index + 1, usage, 32, cut.bits],
        ...[32 + cut.bits, dib.length - cut.bits],
      ],
      dib
    );
  }

  const whole = embeddedEmf(chunks, embedded);
  if (whole) return whole;

  // the page and its first window, in front of all else
  const view: Window =
    (box && {
      org: [box[0], box[1]],
      ext: [box[2] - box[0], box[3] - box[1]],
    }) ??
    page ??
    boundsOf(drawn, !!METRIC[dc.mode]);
  const side = view.ext.map(Math.abs);
  const perInch = box ? inch : METRIC[dc.mode];
  let scale = perInch ? DPI / perInch : UNKNOWN_SIDE / Math.max(...side);
  if (!perInch) scale = Math.min(1, scale);
  const [width, height] = side.map((v) =>
    Math.min(MAX_SIDE, Math.max(1, Math.round(v * scale)))
  );
  const body = parts.splice(0);
  const bodyLength = length;
  length = 0;
  room = 1024;
  emit("HEADER", [0, 0, width, height, ...new Array(18).fill(0)]);
  emit("SETMAPMODE", [8]);
  emit("SETVIEWPORTEXTEX", [width, height]);
  emit("SETWINDOWORGEX", view.org);
  emit("SETWINDOWEXTEX", view.ext);
  const front = joined(parts, length);
  parts.length = 0;
  room = 1024;
  emit("EOF", [0, 0, 20]);
  return joined(
    [front, ...body, parts[0]],
    front.length + bodyLength + parts[0].length
  );
}
