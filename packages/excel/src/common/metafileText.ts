/** Letters of metafiles: character sets of fonts, and the Symbol font. */

/** Code pages by character set ([MS-WMF] 2.3.3.5). */
const CHARSETS: Record<number, string> = {
  0x4d: "macintosh",
  0x80: "shift_jis",
  0x81: "euc-kr",
  0x86: "gbk",
  0x88: "big5",
  0xa1: "windows-1253",
  0xa2: "windows-1254",
  0xa3: "windows-1258",
  0xb1: "windows-1255",
  0xb2: "windows-1256",
  0xba: "windows-1257",
  0xcc: "windows-1251",
  0xde: "windows-874",
  0xee: "windows-1250",
};

export const SYMBOL_CHARSET = 2;
const OEM_CHARSET = 255;

/** Code page 437 from 0x80 on; browsers do not know it. */
const OEM =
  "ÇüéâäàåçêëèïîìÄÅÉæÆôöòûùÿÖÜ¢£¥₧ƒáíóúñÑªº¿⌐¬½¼¡«»░▒▓│┤╡╢╖╕╣║╗╝╜╛┐" +
  "└┴┬├─┼╞╟╚╔╩╦╠═╬╧╨╤╥╙╘╒╓╫╪┘┌█▄▌▐▀αßΓπΣσµτΦΘΩδ∞φε∩≡±≥≤⌠⌡÷≈°∙·√ⁿ²■\u00a0";

const decoders = new Map<string, TextDecoder>();

/** Text of a record that has bytes, by the character set of the font. */
export function decodeCharset(bytes: Uint8Array, charset: number) {
  // letters of a symbol font are the numbers of its pictures
  if (charset === SYMBOL_CHARSET)
    return Array.from(bytes, (b) => String.fromCharCode(b)).join("");
  if (charset === OEM_CHARSET)
    return Array.from(bytes, (b) =>
      b < 0x80 ? String.fromCharCode(b) : OEM[b - 0x80]
    ).join("");
  const label = CHARSETS[charset] ?? "windows-1252";
  let decoder = decoders.get(label);
  if (!decoder) {
    try {
      decoder = new TextDecoder(label);
    } catch {
      // not every system has all of them
      decoder = new TextDecoder("windows-1252");
    }
    decoders.set(label, decoder);
  }
  return decoder.decode(bytes);
}

const SYMBOLS_20 = Array.from(
  " !∀#∃%&∋()∗+,−./0123456789:;<=>?≅ΑΒΧΔΕΦΓΗΙϑΚΛΜΝΟΠΘΡΣΤΥςΩΞΨΖ[∴]⊥_‾αβχδεφγηιϕκλμνοπθρστυϖωξψζ{|}∼"
);
const SYMBOLS_A0 = Array.from(
  "€ϒ′≤⁄∞ƒ♣♦♥♠↔←↑→↓°±″≥×∝∂•÷≠≡≈…⏐⎯↵ℵℑℜ℘⊗⊕∅∩∪⊃⊇⊄⊂⊆∈∉∠∇®©™∏√⋅¬∧∨⇔⇐⇑⇒⇓◊〈®©™∑⎛⎜⎝⎡⎢⎣⎧⎨⎩⎪\u00a0〉∫⌠⎮⌡⎞⎟⎠⎤⎥⎦⎫⎬⎭"
);

/**
 * Text in the Symbol font as Unicode letters, which other fonts have too:
 * its codes, or the same in the private area from U+F000 on.
 */
export function symbolText(text: string) {
  return Array.from(text, (c) => {
    const code = c.charCodeAt(0);
    if (code > 0xff && code >> 8 !== 0xf0) return c;
    const low = code & 0xff;
    return SYMBOLS_20[low - 0x20] ?? SYMBOLS_A0[low - 0xa0] ?? c;
  }).join("");
}
