import JSZip from "jszip";
import { SweepOptions } from "../../../office";
import path from "path";
import { ModifyReturn } from "../../../types";
import { stripImageMetadata } from "../../../utils/imageMetadata";

const STRIPPABLE_EXTENSIONS = [".jpg", ".jpeg", ".png"];

export async function modifyImage(
  zip: JSZip,
  referencingRelsPath: string,
  imagePath: string,
  options: SweepOptions
): Promise<ModifyReturn> {
  const imageData = await zip.file(imagePath)?.async("nodebuffer");
  if (!imageData) {
    throw new Error(`File not found: ${imagePath}`);
  }

  if (options.remove?.ppt?.image?.metadata) {
    const strippedImageData = stripImageMetadata(imageData);
    const extension = path.extname(imagePath).toLowerCase();

    if (strippedImageData) {
      // An image used on several slides comes by once per slide
      if (strippedImageData.length !== imageData.length) {
        zip.file(imagePath, strippedImageData);
      }
    } else if (STRIPPABLE_EXTENSIONS.includes(extension)) {
      throw new Error(`Not a JPEG or PNG image: ${imagePath}`);
    }
  }

  return {
    images: [
      {
        slideIndexes: [], // Will be overwritten by the slide index
        name: path.basename(imagePath),
        internalPath: imagePath,
      },
    ],
  };
}
