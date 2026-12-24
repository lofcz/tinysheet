import JSZip from "jszip";

const XML_PART = /\.(?:xml|rels|vml)$/i;

/** The byte order of a UTF-16 part, by its mark or its first "<"; else null. */
function utf16Of(bytes: Uint8Array): "utf-16le" | "utf-16be" | null {
  const [a, b] = bytes;
  if ((a === 0xff && b === 0xfe) || (a === 0x3c && b === 0)) return "utf-16le";
  if ((a === 0xfe && b === 0xff) || (a === 0 && b === 0x3c)) return "utf-16be";
  return null;
}

export const isUtf16Part = (path: string, bytes: Uint8Array) =>
  XML_PART.test(path) && utf16Of(bytes) != null;

/**
 * The package with its UTF-16 parts in UTF-8, or null when it has none. Parts
 * may be in either (ECMA-376 Part 2, XML usage); the readers take UTF-8.
 */
export async function utf8Package(
  data: Uint8Array
): Promise<Uint8Array | null> {
  const zip = await JSZip.loadAsync(data);
  let found = false;
  for (const entry of Object.values(zip.files)) {
    if (entry.dir || !XML_PART.test(entry.name)) continue;
    const bytes = await entry.async("uint8array");
    const encoding = utf16Of(bytes);
    if (!encoding) continue;
    found = true;
    const text = new TextDecoder(encoding).decode(bytes);
    zip.file(
      entry.name,
      text.replace(
        /^(\s*<\?xml\b[^>]*?\bencoding\s*=\s*)(?:"[^"]*"|'[^']*')/,
        '$1"UTF-8"'
      )
    );
  }
  return found
    ? zip.generateAsync({ type: "uint8array", compression: "DEFLATE" })
    : null;
}
