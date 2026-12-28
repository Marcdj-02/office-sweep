import JSZip from "jszip";
import fs from "fs";
import path from "path";
import { cwd } from "process";
import { getInternalRelationships } from "./utils/rels";
import { modifyCoreProperties } from "./rels/core";
import { modifyExtendedProperties } from "./rels/app";
import { modifyThumbnail } from "./rels/thumbnail";
import { modifyDocument } from "./rels/document";
import { ModifyReturn, Image } from "./types";
import { generateHash } from "./utils/random";

const MAIN_DOCUMENT =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";

const relationshipTypes: Record<
  string,
  (
    zip: JSZip,
    path: string,
    options: SweepOptions
  ) => Promise<ModifyReturn | void>
> = {
  "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties":
    modifyCoreProperties,
  "http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail":
    modifyThumbnail,
  [MAIN_DOCUMENT]:
    modifyDocument,
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties":
    modifyExtendedProperties,
};

export type SweepOptions = {
  remove?: {
    destinationFilePath: string;
    ppt?: {
      totalTime?: boolean;
      core?: {
        title?: boolean;
        creator?: boolean;
        lastModifiedBy?: boolean;
        revision?: boolean;
        created?: boolean;
        modified?: boolean;
      };
      thumbnail?: boolean;
      comments?: {
        legacy?: boolean;
        modern?: boolean;
      };
      notes?: boolean;
      authors?: boolean;
      view?: boolean;
      image?: {
        metadata?: boolean;
        hanging?: boolean;
      };
    }
    word?: {
      comments?: boolean;
    }
  };
  extract?: {
    destinationFolderPath: string;
    images?: boolean;
  };
};

export async function officeSweep(sourcePath: string, options: SweepOptions) {
  // 2. Read the source file
  const buffer = fs.readFileSync(sourcePath);

  // 3. Create a zip object
  const zip = await JSZip.loadAsync(buffer);

  const relationships = await getInternalRelationships(zip, "_rels/.rels");

  // Strict Open XML uses other relationship types. Without this check such a
  // file would be written out unswept.
  if (!relationships.some(({ Type }) => Type === MAIN_DOCUMENT)) {
    throw new Error(
      "No main document found: Strict Open XML files are not supported"
    );
  }

  let images: Image[] = [];

  for (const relationship of relationships) {
    const modifyFunction = relationshipTypes[relationship.Type];

    if (modifyFunction) {
      const result = await modifyFunction(zip, relationship.Target, options);

      if (result) {
        images = [...images, ...result.images];
      }
    }
  }

  // 4. Create a buffer of the updated zip
  const updatedBuffer = await zip.generateAsync({ type: "nodebuffer" });

  if (options.remove) {
    // 5. Write the updated buffer to the destination file
    fs.writeFileSync(options.remove.destinationFilePath, updatedBuffer);

    return {};
  } else if (options.extract) {
    // 6. Write all extract materials to the destination folder

    let finalImages: Array<{
      name: string;
      path: string;
      slideIndexes: number[];
    }> = [];

    if (options.extract.images) {
      const imagesPath = path.join(
        cwd(),
        options.extract.destinationFolderPath,
        "images"
      );

      // 6.1 Make an images directory
      fs.mkdirSync(imagesPath, { recursive: true });

      for (const image of images) {
        const imageData = await zip
          .file(image.internalPath)
          ?.async("nodebuffer");
        if (imageData) {
          fs.writeFileSync(path.join(imagesPath, image.name), imageData);
        }

        finalImages.push({
          name: image.name,
          path: path.join(imagesPath, image.name),
          slideIndexes: image.slideIndexes,
        });
      }
    }

    return {
      success: true,
      images: finalImages,
    };
  }

  return { success: false, error: "Invalid options" };
}
