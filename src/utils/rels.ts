import JSZip from "jszip";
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
