import JSZip from "jszip";
import { SweepOptions } from "../../office";
import { addRelativePath } from "../../utils/paths";
import { getPartRelationships } from "../../utils/rels";
import { modifyImage } from "./slide/image";

const IMAGE_TYPE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";

/** The parts of a master that can hold images of their own. */
const NESTED_TYPES = [
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout",
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme",
];

/**
 * Strips the images of a slide, notes or handout master, and of its layouts and
 * theme. Returns no images, so extraction lists only those used by the slides.
 */
export async function modifyMaster(
  zip: JSZip,
  referencingRelsPath: string,
  partPath: string,
  options: SweepOptions
): Promise<void> {
  if (!options.remove?.ppt?.image?.metadata) {
    return;
  }

  for (const { Type, Target } of await getPartRelationships(zip, partPath)) {
    const targetPath = addRelativePath(partPath, Target);

    if (Type === IMAGE_TYPE) {
      await modifyImage(zip, referencingRelsPath, targetPath, options);
    } else if (NESTED_TYPES.includes(Type)) {
      await modifyMaster(zip, referencingRelsPath, targetPath, options);
    }
  }
}
