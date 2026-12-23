/**
 * DrawingML colours (ECMA-376 §20.1.2.3): the six colour elements, a
 * workbook's theme colours and the colour transforms.
 */
import { find, parseXml, XmlNode } from "../chart/xml";

export type ThemeColors = Record<string, string>;

/** Office 2013+ default theme, used when the file has no theme part. */
export const DEFAULT_THEME_COLORS: ThemeColors = {
  dk1: "000000",
  lt1: "FFFFFF",
  dk2: "44546A",
  lt2: "E7E6E6",
  accent1: "4472C4",
  accent2: "ED7D31",
  accent3: "A5A5A5",
  accent4: "FFC000",
  accent5: "5B9BD5",
  accent6: "70AD47",
  hlink: "0563C1",
  folHlink: "954F72",
};

const SCHEME_ALIASES: Record<string, string> = {
  tx1: "dk1",
  bg1: "lt1",
  tx2: "dk2",
  bg2: "lt2",
};

/** ST_PresetColorVal, under the names' long forms in lower case. */
const PRESET_COLORS = new Map(
  (
    "aliceblue f0f8ff antiquewhite faebd7 aqua 00ffff aquamarine 7fffd4 " +
    "azure f0ffff beige f5f5dc bisque ffe4c4 black 000000 " +
    "blanchedalmond ffebcd blue 0000ff blueviolet 8a2be2 brown a52a2a " +
    "burlywood deb887 cadetblue 5f9ea0 chartreuse 7fff00 chocolate d2691e " +
    "coral ff7f50 cornflowerblue 6495ed cornsilk fff8dc crimson dc143c " +
    "cyan 00ffff darkblue 00008b darkcyan 008b8b darkgoldenrod b8860b " +
    "darkgray a9a9a9 darkgreen 006400 darkkhaki bdb76b darkmagenta 8b008b " +
    "darkolivegreen 556b2f darkorange ff8c00 darkorchid 9932cc " +
    "darkred 8b0000 darksalmon e9967a darkseagreen 8fbc8f " +
    "darkslateblue 483d8b darkslategray 2f4f4f darkturquoise 00ced1 " +
    "darkviolet 9400d3 deeppink ff1493 deepskyblue 00bfff dimgray 696969 " +
    "dodgerblue 1e90ff firebrick b22222 floralwhite fffaf0 " +
    "forestgreen 228b22 fuchsia ff00ff gainsboro dcdcdc ghostwhite f8f8ff " +
    "gold ffd700 goldenrod daa520 gray 808080 green 008000 " +
    "greenyellow adff2f honeydew f0fff0 hotpink ff69b4 indianred cd5c5c " +
    "indigo 4b0082 ivory fffff0 khaki f0e68c lavender e6e6fa " +
    "lavenderblush fff0f5 lawngreen 7cfc00 lemonchiffon fffacd " +
    "lightblue add8e6 lightcoral f08080 lightcyan e0ffff " +
    "lightgoldenrodyellow fafad2 lightgray d3d3d3 lightgreen 90ee90 " +
    "lightpink ffb6c1 lightsalmon ffa07a lightseagreen 20b2aa " +
    "lightskyblue 87cefa lightslategray 778899 lightsteelblue b0c4de " +
    "lightyellow ffffe0 lime 00ff00 limegreen 32cd32 linen faf0e6 " +
    "magenta ff00ff maroon 800000 mediumaquamarine 66cdaa mediumblue 0000cd " +
    "mediumorchid ba55d3 mediumpurple 9370db mediumseagreen 3cb371 " +
    "mediumslateblue 7b68ee mediumspringgreen 00fa9a mediumturquoise 48d1cc " +
    "mediumvioletred c71585 midnightblue 191970 mintcream f5fffa " +
    "mistyrose ffe4e1 moccasin ffe4b5 navajowhite ffdead navy 000080 " +
    "oldlace fdf5e6 olive 808000 olivedrab 6b8e23 orange ffa500 " +
    "orangered ff4500 orchid da70d6 palegoldenrod eee8aa palegreen 98fb98 " +
    "paleturquoise afeeee palevioletred db7093 papayawhip ffefd5 " +
    "peachpuff ffdab9 peru cd853f pink ffc0cb plum dda0dd powderblue b0e0e6 " +
    "purple 800080 red ff0000 rosybrown bc8f8f royalblue 4169e1 " +
    "saddlebrown 8b4513 salmon fa8072 sandybrown f4a460 seagreen 2e8b57 " +
    "seashell fff5ee sienna a0522d silver c0c0c0 skyblue 87ceeb " +
    "slateblue 6a5acd slategray 708090 snow fffafa springgreen 00ff7f " +
    "steelblue 4682b4 tan d2b48c teal 008080 thistle d8bfd8 tomato ff6347 " +
    "turquoise 40e0d0 violet ee82ee wheat f5deb3 white ffffff " +
    "whitesmoke f5f5f5 yellow ffff00 yellowgreen 9acd32"
  )
    .split(" ")
    .reduce<[string, string][]>((list, word, i) => {
      if (i % 2 === 0) list.push([word, ""]);
      else list[list.length - 1][1] = word;
      return list;
    }, [])
);

/** `dkBlue`, `ltGrey`, `medPurple` and their long forms. */
function presetColor(name: string | undefined) {
  return PRESET_COLORS.get(
    (name ?? "")
      .toLowerCase()
      .replace(/^dk/, "dark")
      .replace(/^lt/, "light")
      .replace(/^med(?!ium)/, "medium")
      .replace("grey", "gray")
  );
}

const isHex = (value: string | undefined): value is string =>
  !!value && /^[0-9a-f]{6}$/i.test(value);

/** Colour scheme of a theme part (`a:clrScheme`). */
export function readThemeColors(themeXml: string | undefined): ThemeColors {
  const colors = { ...DEFAULT_THEME_COLORS };
  if (!themeXml) return colors;
  const scheme = find(parseXml(themeXml), "clrScheme");
  scheme?.children.forEach((slot) => {
    const c = slot.children[0];
    const value = c?.name === "sysClr" ? c.attrs.lastClr : c?.attrs.val;
    if (isHex(value)) colors[slot.name] = value.toUpperCase();
  });
  return colors;
}

/** `75000` or (strict files) `75%` as 0.75; NaN when it is neither. */
function percentage(value: string | undefined) {
  if (value == null || value.trim() === "") return NaN;
  return value.trim().endsWith("%")
    ? Number(value.trim().slice(0, -1)) / 100
    : Number(value) / 100000;
}

const limit = (v: number) => Math.min(1, Math.max(0, v));

type Rgb = [number, number, number];

function rgbOf(hex: string): Rgb {
  const n = parseInt(hex, 16);
  return [((n >> 16) & 255) / 255, ((n >> 8) & 255) / 255, (n & 255) / 255];
}

function hexOf(rgb: Rgb) {
  return rgb
    .map((v) =>
      Math.round(limit(v) * 255)
        .toString(16)
        .padStart(2, "0")
    )
    .join("")
    .toUpperCase();
}

const toLinear = (v: number) =>
  v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4;
const fromLinear = (v: number) =>
  v <= 0.0031308 ? v * 12.92 : 1.055 * v ** (1 / 2.4) - 0.055;

/** Hue 0–1, saturation, luminance. */
function toHsl([r, g, b]: Rgb): Rgb {
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, l];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  let h = 0;
  if (max === r) h = (g - b) / d + (g < b ? 6 : 0);
  else if (max === g) h = (b - r) / d + 2;
  else h = (r - g) / d + 4;
  return [h / 6, s, l];
}

function fromHsl([h, s, l]: Rgb): Rgb {
  if (s === 0) return [l, l, l];
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const part = (turn: number) => {
    const t = turn - Math.floor(turn);
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };
  return [part(h + 1 / 3), part(h), part(h - 1 / 3)];
}

const HSL = ["hue", "sat", "lum"];
const CHANNELS = ["red", "green", "blue"];

/** One colour transform; the alpha ones are the caller's. */
function transform(rgb: Rgb, mod: XmlNode): Rgb {
  const each = (fn: (v: number) => number) => rgb.map(fn) as Rgb;
  switch (mod.name) {
    case "comp": {
      const [h, s, l] = toHsl(rgb);
      return fromHsl([h + 0.5, s, l]);
    }
    case "inv":
      return each((v) => fromLinear(1 - toLinear(v)));
    case "gray": {
      const y = 0.2126 * rgb[0] + 0.7152 * rgb[1] + 0.0722 * rgb[2];
      return [y, y, y];
    }
    case "gamma":
      return each(fromLinear);
    case "invGamma":
      return each(toLinear);
    default:
  }
  const v = percentage(mod.attrs.val);
  if (!Number.isFinite(v)) return rgb;
  // mixed with black / white as light, not as sRGB numbers: Office's
  // outline of an accent 1 (4472C4) shape, shade 50%, is 2F528F
  if (mod.name === "shade") {
    return each((c) => fromLinear(limit(toLinear(c) * v)));
  }
  if (mod.name === "tint") {
    return each((c) => fromLinear(limit(1 - (1 - toLinear(c)) * v)));
  }
  const m = /^(hue|sat|lum|red|green|blue)(Mod|Off)?$/.exec(mod.name);
  if (!m) return rgb;
  const changed = (old: number, value: number) => {
    if (m[2] === "Mod") return old * value;
    return m[2] === "Off" ? old + value : value;
  };
  const channel = CHANNELS.indexOf(m[1]);
  if (channel >= 0) {
    const out: Rgb = [...rgb];
    out[channel] = fromLinear(limit(changed(toLinear(rgb[channel]), v)));
    return out;
  }
  const hsl = toHsl(rgb);
  const part = HSL.indexOf(m[1]);
  if (part === 0) {
    // angles in 60 000ths of a degree
    hsl[0] = changed(
      hsl[0],
      m[2] === "Mod" ? v : Number(mod.attrs.val) / 21600000
    );
  } else hsl[part] = limit(changed(hsl[part], v));
  return fromHsl(hsl);
}

export type DrawingColor = { color: string; alpha?: number };

const COLOR_NAMES = [
  "srgbClr",
  "schemeClr",
  "sysClr",
  "prstClr",
  "scrgbClr",
  "hslClr",
];

/** The colour element's own colour, before its transforms. */
function baseColor(
  node: XmlNode,
  theme: ThemeColors,
  placeholder?: DrawingColor
): Rgb | undefined {
  const { val } = node.attrs;
  let hex: string | undefined;
  switch (node.name) {
    case "srgbClr":
      hex = val;
      break;
    case "sysClr":
      hex = isHex(node.attrs.lastClr)
        ? node.attrs.lastClr
        : val === "window"
          ? "FFFFFF"
          : "000000";
      break;
    case "schemeClr":
      hex =
        val === "phClr"
          ? placeholder?.color.replace("#", "")
          : theme[SCHEME_ALIASES[val] ?? val];
      break;
    case "prstClr":
      hex = presetColor(val);
      break;
    case "scrgbClr":
      return ["r", "g", "b"].map((k) =>
        fromLinear(limit(percentage(node.attrs[k]) || 0))
      ) as Rgb;
    case "hslClr":
      return fromHsl([
        (Number(node.attrs.hue) || 0) / 21600000,
        limit(percentage(node.attrs.sat) || 0),
        limit(percentage(node.attrs.lum) || 0),
      ]);
    default:
  }
  return isHex(hex) ? rgbOf(hex) : undefined;
}

/** The colour inside `parent` (a:solidFill, a:gs, a:outerShdw…). */
export function colorIn(
  parent: XmlNode | undefined,
  theme: ThemeColors,
  placeholder?: DrawingColor
): DrawingColor | undefined {
  const node = parent?.children.find((c) => COLOR_NAMES.includes(c.name));
  const base = node && baseColor(node, theme, placeholder);
  if (!base) return undefined;
  let rgb = base;
  let alpha =
    node.attrs.val === "phClr" && node.name === "schemeClr"
      ? placeholder?.alpha
      : undefined;
  node.children.forEach((mod) => {
    const v = percentage(mod.attrs.val);
    if (mod.name === "alpha") alpha = Number.isFinite(v) ? limit(v) : alpha;
    else if (mod.name === "alphaMod" && Number.isFinite(v))
      alpha = limit((alpha ?? 1) * v);
    else if (mod.name === "alphaOff" && Number.isFinite(v))
      alpha = limit((alpha ?? 1) + v);
    else rgb = transform(rgb, mod);
  });
  return { color: `#${hexOf(rgb)}`, ...(alpha != null ? { alpha } : {}) };
}
