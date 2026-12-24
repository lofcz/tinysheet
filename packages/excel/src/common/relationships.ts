/**
 * Relationships of package parts (Open Packaging Conventions, ECMA-376
 * Part 2): the one reader of `.rels` parts for the importer.
 */
import type { IuploadfileList } from "./ICommon";
import { xmlTags } from "../ToFortuneSheet/xmlScan";

export type RelationshipEntry = {
  id: string;
  type: string;
  /** Target as written (decoded), relative to the source part. */
  target: string;
  external: boolean;
};

export function readRelationships(
  xml: string | null | undefined
): RelationshipEntry[] {
  if (typeof xml !== "string") return [];
  return xmlTags(xml, "Relationship").map(({ attrs }) => ({
    id: attrs.Id ?? "",
    type: attrs.Type ?? "",
    target: attrs.Target ?? "",
    external: attrs.TargetMode === "External",
  }));
}

/** Folder of a part: "xl/worksheets/sheet1.xml" -> "xl/worksheets". */
export function partFolder(part: string) {
  return part.slice(0, Math.max(0, part.lastIndexOf("/")));
}

/** Zip path of the target of a relationship of a part in `folder`. */
export function resolveTarget(folder: string, target: string) {
  const parts = target.startsWith("/") ? [] : folder.split("/").filter(Boolean);
  target.split("/").forEach((segment) => {
    if (segment === "..") parts.pop();
    else if (segment !== "." && segment !== "") parts.push(segment);
  });
  return parts.join("/");
}

/** "xl/worksheets/sheet1.xml" -> "xl/worksheets/_rels/sheet1.xml.rels" */
export function relsPathFor(part: string) {
  const folder = partFolder(part);
  const name = part.slice(part.lastIndexOf("/") + 1);
  return `${folder ? `${folder}/` : ""}_rels/${name}.rels`;
}

/** Internal relationships of a part, targets resolved to zip paths. */
export function internalRelationships(files: IuploadfileList, part: string) {
  const folder = partFolder(part);
  return readRelationships(files[relsPathFor(part)])
    .filter((rel) => !rel.external && rel.target)
    .map((rel) => ({ ...rel, target: resolveTarget(folder, rel.target) }));
}
