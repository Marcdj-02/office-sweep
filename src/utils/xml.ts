import JSZip from "jszip";
import { xml2json } from "xml-js";

export async function getFileJson(zip: JSZip, filePath: string) {
  const xml = await zip.file(filePath)?.async("string");
  if (!xml) {
    throw new Error(`File not found: ${filePath}`);
  }

  return JSON.parse(xml2json(xml, { compact: true, spaces: 4 }));
}

/**
 * xml-js gives an array only for an element that occurs more than once: a single
 * element is an object, and an absent one is undefined.
 */
export function toArray(element: any): any[] {
  if (element === undefined) return [];

  return Array.isArray(element) ? element : [element];
}
