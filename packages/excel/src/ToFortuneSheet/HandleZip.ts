import JSZip from "jszip";
import { IuploadfileList } from "../common/ICommon";
import {
  internalRelationships,
  partFolder,
  readRelationships,
  relsPathFor,
  resolveTarget,
} from "../common/relationships";
import { escapeXmlText } from "../chart/xml";
import { normalizePart } from "./xmlScan";
import {
  workBookFile,
  stylesFile,
  sharedStringsFile,
  theme1File,
  calcChainFile,
  workbookRels,
} from "../common/constant";

const REL_TYPES: [RegExp, string][] = [
  [/\/styles$/, stylesFile],
  [/\/sharedStrings$/, sharedStringsFile],
  [/\/theme$/, theme1File],
  [/\/calcChain$/, calcChainFile],
];

/** Part names are compared without case and percent-encoding. */
function partKey(name: string) {
  let decoded = name;
  try {
    decoded = decodeURIComponent(name);
  } catch {
    // a "%" that is no escape
  }
  return decoded.toLowerCase();
}

/**
 * The importer reads the main parts from their usual paths
 * (xl/workbook.xml, xl/styles.xml, ...) and the others from the path a
 * relationship gives. Packages that store them elsewhere, or spell the names
 * with other letter case or percent-encoding (allowed: parts are found
 * through the relationships and names are case-insensitive) get aliases at
 * those paths.
 */
export function resolvePackageParts(files: IuploadfileList): IuploadfileList {
  const byKey = new Map<string, string>();
  Object.keys(files).forEach((name) => {
    if (!byKey.has(partKey(name))) byKey.set(partKey(name), name);
  });
  const find = (path: string) =>
    files[path] != null ? path : byKey.get(partKey(path));
  const alias = (expected: string, actual: string | undefined) => {
    if (!actual || actual === expected || files[expected] != null) return;
    files[expected] = files[actual];
  };

  byKey.forEach((path) => {
    const m = /^(.*\/)?_rels\/([^/]+)\.rels$/i.exec(path);
    const part = m && find(`${m[1] ?? ""}${m[2]}`);
    if (!part) return;
    alias(relsPathFor(part), path);
    internalRelationships(files, part).forEach((rel) =>
      alias(rel.target, find(rel.target))
    );
  });

  // the workbook part: _rels/.rels -> officeDocument
  const office = readRelationships(files[find("_rels/.rels")]).find(
    (rel) => !rel.external && /\/officeDocument$/.test(rel.type)
  );
  const workbookPath = office
    ? find(resolveTarget("", office.target))
    : find(workBookFile);
  alias(workBookFile, workbookPath);
  if (!workbookPath) return files;

  const relsPath = find(relsPathFor(workbookPath));
  if (files[workbookRels] == null && relsPath) {
    files[workbookRels] =
      partFolder(workbookPath) === partFolder(workBookFile)
        ? files[relsPath]
        : absoluteRelationships(files[relsPath], partFolder(workbookPath));
  }
  const rels = internalRelationships(files, workbookPath);
  REL_TYPES.forEach(([type, expected]) => {
    const rel = rels.find((r) => type.test(r.type));
    if (rel) alias(expected, find(rel.target));
  });
  return files;
}

/** A relationships part whose targets no longer depend on its folder. */
function absoluteRelationships(xml: string, folder: string) {
  const entries = readRelationships(xml).map((rel) => {
    const target = rel.external
      ? rel.target
      : `/${resolveTarget(folder, rel.target)}`;
    const mode = rel.external ? ' TargetMode="External"' : "";
    return `<Relationship Id="${escapeXmlText(rel.id)}" Type="${escapeXmlText(rel.type)}" Target="${escapeXmlText(target)}"${mode}/>`;
  });
  return `<Relationships>${entries.join("")}</Relationships>`;
}

const IMAGE_TYPES: Record<string, 1> = {
  png: 1,
  jpeg: 1,
  jpg: 1,
  gif: 1,
  bmp: 1,
  tif: 1,
  webp: 1,
  svg: 1,
};

export class HandleZip {
  uploadFile: File | Blob | ArrayBuffer | Uint8Array;
  workBook: JSZip;

  constructor(file: File | Blob | ArrayBuffer | Uint8Array) {
    this.uploadFile = file;
  }

  /**
   * Every part of the package: XML and other text as strings (SpreadsheetML
   * namespace prefixes removed), images as data URLs, metafiles as ArrayBuffer.
   * Unreadable entries are skipped instead of failing the whole import.
   */
  async unzipFile(): Promise<IuploadfileList> {
    const zip = await JSZip.loadAsync(this.uploadFile as any);
    const fileList: IuploadfileList = <IuploadfileList>{};
    const entries = Object.values(zip.files).filter((entry) => !entry.dir);
    const results: any[] = new Array(entries.length);
    await Promise.all(
      entries.map(async (zipEntry, index) => {
        const fileName = zipEntry.name;
        const dot = fileName.lastIndexOf(".");
        const suffix = dot >= 0 ? fileName.slice(dot + 1).toLowerCase() : "";
        let fileType: JSZip.OutputType = "string";
        if (Object.prototype.hasOwnProperty.call(IMAGE_TYPES, suffix)) {
          fileType = "base64";
        } else if (suffix == "emf" || suffix == "wmf") {
          fileType = "arraybuffer";
        }
        let data: any;
        try {
          data = await zipEntry.async(fileType);
        } catch (e) {
          return;
        }
        if (fileType == "base64") {
          data = `data:image/${suffix === "svg" ? "svg+xml" : suffix};base64,${data}`;
        } else if (
          fileType == "string" &&
          (suffix == "xml" || suffix == "rels")
        ) {
          data = normalizePart(data);
        }
        results[index] = data;
      })
    );
    // keep the zip's order (lookups by partial name take the first match)
    entries.forEach((entry, index) => {
      if (results[index] !== undefined) {
        fileList[entry.name] = results[index] as string; // EMF: ArrayBuffer
      }
    });
    return resolvePackageParts(fileList);
  }
}
