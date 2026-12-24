/**
 * Colour filters in xlsx: `<colorFilter>` names a differential format of the
 * styles part. As Excel saves them, the colour is that of a solid fill, for a
 * filter by font colour too; "no fill" is a fill without a pattern and the
 * automatic font colour an automatic one.
 */
import type { SheetExportContext } from "../ToExcel/buildWorkbook";
import type { XlsxPostProcessInfo } from "../ToExcel/postProcess";
import type { XlsxPostProcessContext } from "../ToExcel/postProcessors";
import { findElement, setTagAttr, tagAttr } from "../ToExcel/xlsxParts";
import { colorToArgb } from "./units";

const FEATURE = "filter-colors";
const STYLES = "xl/styles.xml";

/** Formats of colour filters; `first` is the index the first one got. */
type FilterFormats = { formats: string[]; first: number };

const fillDxf = (pattern: string, fgColor: string, bgColor: string) =>
  `<dxf><fill><patternFill patternType="${pattern}"><fgColor ${fgColor}/><bgColor ${bgColor}/></patternFill></fill></dxf>`;

const NO_FILL = fillDxf("none", 'indexed="64"', 'indexed="65"');
const AUTOMATIC = fillDxf("solid", 'auto="1"', 'indexed="65"');

/** What a cell without a colour of its own shows. */
const DEFAULTS = {
  cellColor: { argb: "FFFFFFFF", format: NO_FILL },
  fontColor: { argb: "FF000000", format: AUTOMATIC },
};

/** Whether a conditional format may show the colour. */
function formatsShow(ctx: SheetExportContext, argb: string) {
  const rules = JSON.stringify(ctx.sheet.luckysheet_conditionformat_save ?? []);
  return (rules.match(/#[0-9a-f]{3,8}\b|rgba?\([^)]*\)/gi) ?? []).some(
    (color) => colorToArgb(color) === argb
  );
}

/**
 * The format of a filter by the colour, null when Excel has none for it: it
 * filters by one colour only, and tells white from no fill and black from the
 * automatic colour, which are the same here. `shown` are the cells it leaves.
 */
function filterFormat(
  ctx: SheetExportContext,
  condition: any,
  shown: () => any[]
) {
  const type = condition?.type as keyof typeof DEFAULTS;
  if (!Object.hasOwn(DEFAULTS, type)) return null;
  const { colors } = condition;
  if (!Array.isArray(colors) || colors.length !== 1) return null;
  const argb =
    typeof colors[0] === "string" ? colorToArgb(colors[0]) : undefined;
  if (!argb) return null;
  const own = fillDxf("solid", `rgb="${argb}"`, 'rgb="FFFFFFFF"');
  const usual = DEFAULTS[type];
  if (argb !== usual.argb) return own;
  if (formatsShow(ctx, argb)) return null;
  const key = type === "cellColor" ? "bg" : "fc";
  const cells = shown();
  const colored = cells.filter((cell) => colorToArgb(cell?.[key])).length;
  if (colored === 0) return usual.format;
  return colored === cells.length ? own : null;
}

/** The `<filterColumn>` of a colour filter, or null (see filterFormat). */
export function colorFilterColumnXml(
  ctx: SheetExportContext,
  colId: number,
  condition: any,
  shown: () => any[]
) {
  const format = filterFormat(ctx, condition, shown);
  if (!format) return null;
  const features = (ctx.post.features ||= {});
  const { formats }: FilterFormats = (features[FEATURE] ||= {
    formats: [],
    first: 0,
  });
  let index = formats.indexOf(format);
  if (index < 0) index = formats.push(format) - 1;
  const ofFont = condition.type === "fontColor" ? ' cellColor="0"' : "";
  return `<filterColumn colId="${colId}"><colorFilter dxfId="new-${index}"${ofFont}/></filterColumn>`;
}

/** Filter columns with the indexes their formats have in the file. */
export function withFilterFormats(info: XlsxPostProcessInfo, xml: string) {
  const { first = 0 }: Partial<FilterFormats> = info.features?.[FEATURE] ?? {};
  return xml.replace(
    /(<colorFilter dxfId=")new-(\d+)/g,
    (_all, head: string, index) => `${head}${first + Number(index)}`
  );
}

/** The `<dxf>` elements of a styles part, in order. */
export function differentialFormats(styles: string | null) {
  const dxfs = findElement(styles ?? "", "dxfs")?.text ?? "";
  return dxfs.match(/<dxf\b[^>]*\/>|<dxf\b[^>]*>[\s\S]*?<\/dxf>/g) ?? [];
}

/** Adds formats after those a styles part has. */
export function addDifferentialFormats(styles: string, formats: string[]) {
  const count = differentialFormats(styles).length + formats.length;
  const added = formats.join("");
  const dxfs = findElement(styles, "dxfs");
  if (!dxfs) {
    const element = `<dxfs count="${count}">${added}</dxfs>`;
    // the elements that come after it (CT_Stylesheet)
    return styles.replace(
      /<(?:tableStyles|colors|extLst)\b|<\/styleSheet>/,
      (next) => element + next
    );
  }
  const open = /^<dxfs\b[^>]*>/.exec(dxfs.text)![0];
  const head = setTagAttr(open.replace(/\s*\/>$/, ">"), "count", String(count));
  const body = open.endsWith("/>")
    ? ""
    : dxfs.text.slice(open.length, -"</dxfs>".length);
  return `${styles.slice(0, dxfs.start)}${head}${body}${added}</dxfs>${styles.slice(dxfs.end)}`;
}

/** Zip post-processor: the formats, before the filters that name them. */
export async function writeFilterFormats(ctx: XlsxPostProcessContext) {
  const own: FilterFormats | undefined = ctx.post.features?.[FEATURE];
  if (!own) return;
  const styles = await ctx.readText(STYLES);
  if (!styles) return;
  own.first = differentialFormats(styles).length;
  ctx.writeText(STYLES, addDifferentialFormats(styles, own.formats));
}

const DXF_ID = /<colorFilter\b[^>]*>/g;

/** A filter with the formats themselves in place of their indexes. */
export function filterWithFormats(filter: string, formats: string[]) {
  return filter.replace(DXF_ID, (tag) => {
    const format = formats[Number(tagAttr(tag, "dxfId"))];
    return format ? setTagAttr(tag, "dxfId", format) : tag;
  });
}

/** A filter whose formats, those of another file, are added to `formats`. */
export function adoptFilterFormats(
  filter: string,
  from: string[],
  formats: string[]
) {
  return filter.replace(DXF_ID, (tag) => {
    const format = from[Number(tagAttr(tag, "dxfId"))];
    if (!format) return tag;
    let index = formats.indexOf(format);
    if (index < 0) index = formats.push(format) - 1;
    return setTagAttr(tag, "dxfId", String(index));
  });
}
