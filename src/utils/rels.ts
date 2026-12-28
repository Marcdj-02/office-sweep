import JSZip from "jszip";
import { getRelsPath } from "./paths";
import { getFileJson, toArray } from "./xml";

export type Relationship = {
  Id: string;
  Type: string;
  Target: string;
  TargetMode?: string;
};

/**
 * Reads the relationships that point to a part inside the document. An external
 * target is a URL, such as an image linked from the web, and has no file in the
 * zip. The target "NULL" stands for a part that is missing.
 */
export async function getInternalRelationships(
  zip: JSZip,
  relsPath: string
): Promise<Relationship[]> {
  const rels = await getFileJson(zip, relsPath);

  return toArray(rels.Relationships.Relationship)
    .map((relationship): Relationship => relationship._attributes)
    .filter(
      ({ Target, TargetMode }) =>
        Target !== "NULL" && TargetMode !== "External"
    );
}

/**
 * Reads the internal relationships of a part. A part without relationships
 * normally has no .rels file, but a part that is missing itself is an error:
 * otherwise a path we resolved wrongly would be left unswept in silence.
 */
export async function getPartRelationships(
  zip: JSZip,
  partPath: string
): Promise<Relationship[]> {
  if (!zip.file(partPath)) {
    throw new Error(`File not found: ${partPath}`);
  }

  const relsPath = getRelsPath(partPath);

  return zip.file(relsPath) ? getInternalRelationships(zip, relsPath) : [];
}
