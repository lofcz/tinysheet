import JSZip from "jszip";
import { MAX_COL, MAX_ROW } from "../common/formulaText";
import { decodeCellRef } from "../ToFortuneSheet/FortuneCell";
import { elementSpans, parseAttributes } from "../ToFortuneSheet/xmlScan";
import { checkUnpacked, unpackedLimit } from "./sizeLimits";

/**
 * What Excel and LibreOffice open although it breaks a rule of the format, in
 * the form the package reader takes. It runs only on packages that reader
 * refused, so a sound file costs nothing.
 */

const XML_PART = /\.(?:xml|rels|vml)$/i;

/** As much as the package reader unpacks. */
const MAX_UNPACKED = 512 * 1024 * 1024;

const ENCODING_RE =
  /^(\s*<\?xml\b[^>]*?\bencoding\s*=\s*)(?:"([^"]*)"|'([^']*)')/;

/**
 * The encoding of a part that is not in UTF-8, or null. Parts may be in UTF-8
 * or UTF-16 (ECMA-376 Part 2, XML usage); some writers declare another one,
 * which Excel's XML parser follows.
 */
function foreignEncoding(bytes: Uint8Array): string | null {
  const [a, b] = bytes;
  if ((a === 0xff && b === 0xfe) || (a === 0x3c && b === 0)) return "utf-16le";
  if ((a === 0xfe && b === 0xff) || (a === 0 && b === 0x3c)) return "utf-16be";
  const head = String.fromCharCode(...bytes.subarray(0, 200));
  const m = ENCODING_RE.exec(head);
  const label = (m?.[2] ?? m?.[3] ?? "").trim();
  // a part readable byte by byte is not in what it calls UTF-16
  if (!label || /^(?:utf-?8|us-ascii|utf-?16.*)$/i.test(label)) return null;
  try {
    return new TextDecoder(label).encoding;
  } catch {
    return null;
  }
}

export const isForeignPart = (path: string, bytes: Uint8Array) =>
  XML_PART.test(path) && foreignEncoding(bytes) != null;

function decodePart(bytes: Uint8Array) {
  const encoding = foreignEncoding(bytes);
  const text = new TextDecoder(encoding ?? "utf-8").decode(bytes);
  return encoding ? text.replace(ENCODING_RE, '$1"UTF-8"') : text;
}

/** Zip entries carry no path outside the package and no Windows separators. */
const partName = (name: string) =>
  name
    .replace(/\\/g, "/")
    .split("/")
    .filter((segment) => segment && segment !== "." && segment !== "..")
    .join("/");

/**
 * A worksheet whose rows are in order, once each, and on the sheet. Cells of a
 * row that is there twice are taken together; the last of equal ones counts.
 */
export function repairSheetData(xml: string): string {
  const [data] = elementSpans(xml, "sheetData", { first: true });
  if (!data) return xml;
  const inner = xml.slice(data.openEnd, data.closeStart);
  const rows = new Map<number, { open: string; cells: Map<number, string> }>();
  let name = "row";
  let sound = true;
  let row = 0;
  for (const span of elementSpans(inner, "row")) {
    const open = inner.slice(span.nameEnd, span.openEnd).replace(/\/?>$/, "");
    name = inner.slice(span.start + 1, span.nameEnd);
    const given = parseAttributes(open).r;
    const number = given === undefined ? row + 1 : Number(given);
    if (!(Number.isInteger(number) && number >= 1 && number <= MAX_ROW)) {
      sound = false;
      continue;
    }
    if (number <= row) sound = false;
    row = Math.max(row, number);
    let entry = rows.get(number);
    if (!entry) {
      entry = { open, cells: new Map() };
      rows.set(number, entry);
    }
    let column = -1;
    const cells = inner.slice(span.openEnd, span.closeStart);
    for (const cell of elementSpans(cells, "c")) {
      const ref = parseAttributes(cells.slice(cell.nameEnd, cell.openEnd)).r;
      column = decodeCellRef(ref)?.c ?? column + 1;
      if (column < MAX_COL)
        entry.cells.set(column, cells.slice(cell.start, cell.end));
      else sound = false;
    }
  }
  if (sound) return xml;
  const body = [...rows]
    .sort((a, b) => a[0] - b[0])
    .map(([number, { open, cells }]) => {
      const attrs = open.replace(/\sr\s*=\s*(?:"[^"]*"|'[^']*')/, "");
      const inOrder = [...cells].sort((a, b) => a[0] - b[0]);
      return `<${name} r="${number}"${attrs}>${inOrder.map(([, cell]) => cell).join("")}</${name}>`;
    })
    .join("");
  return xml.slice(0, data.openEnd) + body + xml.slice(data.closeStart);
}

function unpack(entry: JSZip.JSZipObject, limit: number): Promise<Uint8Array> {
  return new Promise((resolve, reject) => {
    const chunks: Uint8Array[] = [];
    let size = 0;
    const stream = (entry as any).internalStream("uint8array");
    stream
      .on("data", (chunk: Uint8Array) => {
        size += chunk.length;
        if (size > limit) {
          stream.pause();
          reject(new Error("The package is too large"));
          return;
        }
        chunks.push(chunk);
      })
      .on("error", reject)
      .on("end", () => {
        const bytes = new Uint8Array(size);
        let at = 0;
        for (const chunk of chunks) {
          bytes.set(chunk, at);
          at += chunk.length;
        }
        resolve(bytes);
      })
      .resume();
  });
}

/** The package with what can be put right, or null when nothing could. */
export async function repairPackage(
  data: Uint8Array
): Promise<Uint8Array | null> {
  const zip = await JSZip.loadAsync(data);
  const out = new JSZip();
  let changed = false;
  let left = MAX_UNPACKED;
  for (const entry of Object.values(zip.files)) {
    const given = (entry as any).unsafeOriginalName ?? entry.name;
    if (entry.dir || /[\\/]$/.test(given)) continue;
    const name = partName(given);
    if (name !== given) changed = true;
    const isXml = XML_PART.test(name);
    const packed = (entry as any)._data?.compressedSize ?? 0;
    const bytes = await unpack(
      entry,
      isXml ? unpackedLimit(packed, left) : left
    );
    left -= bytes.length;
    let part: Uint8Array | string = bytes;
    if (isXml) {
      checkUnpacked(name, bytes, packed);
      if (foreignEncoding(bytes)) {
        part = decodePart(bytes);
        changed = true;
      }
      if (/worksheets\/[^/]*$/i.test(name)) {
        const text = decodePart(bytes);
        const repaired = repairSheetData(text);
        if (repaired !== text) {
          part = repaired;
          changed = true;
        }
      }
    }
    out.file(name, part);
  }
  return changed
    ? out.generateAsync({ type: "uint8array", compression: "DEFLATE" })
    : null;
}
