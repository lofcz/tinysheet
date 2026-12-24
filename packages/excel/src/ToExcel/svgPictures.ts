/**
 * SVG pictures. Excel keeps one as a raster picture, which older versions
 * show, with the SVG in an extension of its `<a:blip>` ([MS-ODRAWXML],
 * svgBlip).
 *
 * The sheet writer places a transparent PNG and notes the SVG; the package
 * gets it when it is written, and the picture drawn from it where there is a
 * canvas to draw on.
 */
import type JSZip from "jszip";
import { addRel, NS_R, nextRid } from "../common/drawingPackage";
import { relsPathFor } from "../common/relationships";
import type { XlsxPostProcessInfo } from "./postProcess";
import { addContentTypeDefault, tagAttr } from "./xlsxParts";

const FEATURE = "svg-pictures";
const REL_IMAGE = `${NS_R}/image`;
const SVG_EXTENSION = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}";
const NS_SVG = "http://schemas.microsoft.com/office/drawing/2016/SVG/main";

const TRANSPARENT_PNG =
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==";

type SvgPicture = {
  /** Stands in the picture's description until the SVG is added. */
  token: string;
  svg: Uint8Array;
  width: number;
  height: number;
};

export function placeholderPicture() {
  return {
    buffer: Uint8Array.from(atob(TRANSPARENT_PNG), (ch) => ch.charCodeAt(0)),
    extension: "png",
  };
}

/** Notes an SVG; returns the description its placeholder has to have. */
export function registerSvgPicture(
  post: XlsxPostProcessInfo,
  picture: Omit<SvgPicture, "token">
) {
  const features = (post.features ||= {});
  const list: SvgPicture[] = (features[FEATURE] ||= []);
  if (list.length === 0) (post.fixups ||= []).push((zip) => addSvgs(zip, list));
  const token = `tinysheet-svg-${list.length + 1}`;
  list.push({ token, ...picture });
  return token;
}

/** The SVG as a PNG twice the size, its own by default; null without a canvas. */
async function rasterize(
  svg: Uint8Array,
  size?: { width: number; height: number }
) {
  if (typeof document === "undefined" || typeof Image === "undefined")
    return null;
  const url = URL.createObjectURL(
    new Blob([svg as BlobPart], { type: "image/svg+xml" })
  );
  try {
    const image = new Image();
    await new Promise((resolve, reject) => {
      image.onload = resolve;
      image.onerror = reject;
      image.src = url;
    });
    const { width, height } = size ?? image;
    const canvas = document.createElement("canvas");
    canvas.width = Math.min(4096, Math.max(1, Math.round(width * 2)));
    canvas.height = Math.min(4096, Math.max(1, Math.round(height * 2)));
    const context = canvas.getContext("2d");
    if (!context) return null;
    context.drawImage(image, 0, 0, canvas.width, canvas.height);
    const [, data] = canvas.toDataURL("image/png").split("base64,");
    return data ?? null;
  } catch {
    // an SVG the browser cannot draw keeps the transparent picture
    return null;
  } finally {
    URL.revokeObjectURL(url);
  }
}

const readZipText = async (zip: JSZip, path: string) =>
  (await zip.file(path)?.async("string")) ?? null;

async function addSvgs(zip: JSZip, pictures: SvgPicture[]) {
  const byToken = new Map(pictures.map((item) => [item.token, item]));
  const parts = zip.file(/^xl\/drawings\/drawing[^/]*\.xml$/);
  /** Part names by content and size: a picture is stored and drawn once. */
  const names = new Map<unknown, Map<string, string | null>>();
  const stored = async (
    picture: SvgPicture,
    key: string,
    make: () => Promise<string | null>
  ) => {
    let known = names.get(picture.svg);
    if (!known) {
      known = new Map();
      names.set(picture.svg, known);
    }
    if (!known.has(key)) known.set(key, await make());
    return known.get(key);
  };
  /* eslint-disable no-await-in-loop */
  for (const part of parts) {
    let xml = await part.async("string");
    const tokens = xml.match(/descr="tinysheet-svg-\d+"/g) ?? [];
    if (tokens.length === 0) continue;
    const relsPath = relsPathFor(part.name);
    let rels = await readZipText(zip, relsPath);
    for (const attribute of tokens) {
      const token = attribute.slice(7, -1);
      const picture = byToken.get(token);
      if (!picture) continue;
      const at = xml.indexOf(attribute);
      const blip = /<a:blip\b[^>]*?(?:\/>|>[\s\S]*?<\/a:blip>)/.exec(
        xml.slice(at)
      );
      if (!blip) continue;
      let embed = tagAttr(blip[0], "r:embed") ?? "";
      const store = (name: string, data: Uint8Array | string) => {
        zip.file(`xl/media/${name}`, data, {
          base64: typeof data === "string",
          date: part.date,
        });
        return name;
      };
      const relate = (name: string) => {
        const id = nextRid(rels ?? "");
        rels = addRel(rels, id, REL_IMAGE, `../media/${name}`);
        return id;
      };
      const drawn = await stored(
        picture,
        `${picture.width}x${picture.height}`,
        async () => {
          const png = await rasterize(picture.svg, picture);
          return png && store(`${token}.png`, png);
        }
      );
      if (drawn) embed = relate(drawn);
      const svg = relate(
        await stored(picture, "svg", async () =>
          store(`${token}.svg`, picture.svg)
        )
      );
      const start = at + blip.index;
      xml =
        xml.slice(0, at).replace(/\s$/, "") +
        xml.slice(at + attribute.length, start) +
        `<a:blip r:embed="${embed}"><a:extLst><a:ext uri="${SVG_EXTENSION}">` +
        `<asvg:svgBlip xmlns:asvg="${NS_SVG}" r:embed="${svg}"/>` +
        `</a:ext></a:extLst></a:blip>` +
        xml.slice(start + blip[0].length);
    }
    zip.file(part.name, xml);
    if (rels) zip.file(relsPath, rels);
  }
  const types = await readZipText(zip, "[Content_Types].xml");
  if (types)
    zip.file(
      "[Content_Types].xml",
      addContentTypeDefault(types, "svg", "image/svg+xml")
    );
  /* eslint-enable no-await-in-loop */
}

const CELL_PICTURE_RELS = "xl/richData/_rels/richValueRel.xml.rels";

/**
 * A picture placed in a cell has no such extension: an SVG there becomes the
 * PNG drawn from it. Without a canvas the file keeps the SVG.
 */
export function drawCellSvgs(post: XlsxPostProcessInfo) {
  const features = (post.features ||= {});
  if (features["cell-svgs"]) return;
  features["cell-svgs"] = true;
  (post.fixups ||= []).push(async (zip) => {
    let rels = await readZipText(zip, CELL_PICTURE_RELS);
    if (!rels) return;
    const names = new Set(rels.match(/(?<=\/media\/)[^"/]+(?=\.svg")/g));
    /* eslint-disable no-await-in-loop */
    for (const name of names) {
      const part = zip.file(`xl/media/${name}.svg`);
      const png = part && (await rasterize(await part.async("uint8array")));
      if (!png) continue;
      zip.file(`xl/media/${name}-cell.png`, png, {
        base64: true,
        date: part.date,
      });
      rels = rels.replaceAll(`/media/${name}.svg"`, `/media/${name}-cell.png"`);
      zip.remove(part.name);
    }
    /* eslint-enable no-await-in-loop */
    zip.file(CELL_PICTURE_RELS, rels);
    const types = await readZipText(zip, "[Content_Types].xml");
    if (types)
      zip.file(
        "[Content_Types].xml",
        addContentTypeDefault(types, "png", "image/png")
      );
  });
}
