/**
 * Strips metadata from JPEG and PNG files by copying the parts a viewer needs
 * and leaving out the rest. The compressed pixel data is copied as is: decoding
 * and re-encoding it blocks the event loop for seconds on large images, needs
 * memory for every raw pixel, and degrades JPEGs.
 */

const PNG_SIGNATURE = Buffer.from([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a,
]);
const JPEG_SIGNATURE = Buffer.from([0xff, 0xd8, 0xff]);

/** Optional PNG chunks that change how the image renders. */
const PNG_RENDERING_CHUNKS = new Set([
  "tRNS",
  "gAMA",
  "cHRM",
  "sRGB",
  "iCCP",
  "cICP",
  "mDCV",
  "cLLI",
  "sBIT",
  "bKGD",
  "pHYs",
  "acTL",
  "fcTL",
  "fdAT",
]);

const JPEG_MARKER = {
  TEM: 0x01,
  RST0: 0xd0,
  RST7: 0xd7,
  SOI: 0xd8,
  EOI: 0xd9,
  SOS: 0xda,
  APP0: 0xe0,
  APP2: 0xe2,
  APP14: 0xee,
  APP15: 0xef,
  COM: 0xfe,
} as const;

/** Length of a JFIF APP0 segment, marker included, without its thumbnail. */
const JFIF_SEGMENT_LENGTH = 18;

/**
 * Returns the image without metadata, or `null` when it is not a JPEG or PNG.
 * Goes by the contents, since the extension inside an Office file can be wrong.
 */
export function stripImageMetadata(image: Buffer): Buffer | null {
  if (startsWith(image, PNG_SIGNATURE)) {
    return stripPngMetadata(image);
  }

  if (startsWith(image, JPEG_SIGNATURE)) {
    return stripJpegMetadata(image);
  }

  return null;
}

function startsWith(image: Buffer, signature: Buffer): boolean {
  return image.subarray(0, signature.length).equals(signature);
}

function stripPngMetadata(image: Buffer): Buffer {
  const parts: Buffer[] = [PNG_SIGNATURE];
  let position = PNG_SIGNATURE.length;

  while (position + 12 <= image.length) {
    const dataLength = image.readUInt32BE(position);
    const type = image.toString("latin1", position + 4, position + 8);
    const end = position + 12 + dataLength;

    if (end > image.length) {
      break;
    }

    // An uppercase first letter marks a chunk no decoder can do without
    const isCritical = (image.readUInt8(position + 4) & 0x20) === 0;
    if (isCritical || PNG_RENDERING_CHUNKS.has(type)) {
      parts.push(image.subarray(position, end));
    }

    if (type === "IEND") {
      return Buffer.concat(parts);
    }

    position = end;
  }

  throw new Error("Invalid PNG: the file ends before its IEND chunk");
}

function stripJpegMetadata(image: Buffer): Buffer {
  const parts: Buffer[] = [image.subarray(0, 2)];
  let position = 2;
  let hasPixels = false;

  while (position + 1 < image.length) {
    if (image.readUInt8(position) !== 0xff) {
      throw new Error(`Invalid JPEG: expected a marker at byte ${position}`);
    }

    const marker = image.readUInt8(position + 1);

    // A marker may be preceded by any number of 0xff fill bytes
    if (marker === 0xff) {
      position += 1;
      continue;
    }

    if (marker === JPEG_MARKER.EOI) {
      // Whatever follows is not part of this image, such as phone trailers
      parts.push(image.subarray(position, position + 2));
      return Buffer.concat(parts);
    }

    if (isStandaloneJpegMarker(marker)) {
      parts.push(image.subarray(position, position + 2));
      position += 2;
      continue;
    }

    if (position + 4 > image.length) {
      break;
    }

    const end = position + 2 + image.readUInt16BE(position + 2);
    if (end < position + 4 || end > image.length) {
      break;
    }

    const segment = sweepJpegSegment(marker, image.subarray(position, end));
    if (segment) {
      parts.push(segment);
    }
    position = end;

    if (marker === JPEG_MARKER.SOS) {
      const scanEnd = findJpegScanEnd(image, position);
      parts.push(image.subarray(position, scanEnd));
      position = scanEnd;
      hasPixels = true;
    }
  }

  // Viewers show a JPEG that was cut off in its pixels, so keep it usable
  if (hasPixels) {
    return Buffer.concat(parts);
  }

  throw new Error("Invalid JPEG: the file ends before its pixel data");
}

function isStandaloneJpegMarker(marker: number): boolean {
  return (
    marker === JPEG_MARKER.TEM ||
    (marker >= JPEG_MARKER.RST0 && marker <= JPEG_MARKER.SOI)
  );
}

/** Returns the segment to keep, or `null` when it only holds metadata. */
function sweepJpegSegment(marker: number, segment: Buffer): Buffer | null {
  const isApplicationSegment =
    marker >= JPEG_MARKER.APP0 && marker <= JPEG_MARKER.APP15;

  if (!isApplicationSegment) {
    return marker === JPEG_MARKER.COM ? null : segment;
  }

  const hasIdentifier = (identifier: string) =>
    segment.toString("latin1", 4, 4 + identifier.length) === identifier;

  if (marker === JPEG_MARKER.APP0 && hasIdentifier("JFIF\0")) {
    return removeJfifThumbnail(segment);
  }

  // The colour profile, and the Adobe segment that says how CMYK is stored:
  // without them the image shows in the wrong colours
  const affectsColour =
    (marker === JPEG_MARKER.APP2 && hasIdentifier("ICC_PROFILE\0")) ||
    (marker === JPEG_MARKER.APP14 && hasIdentifier("Adobe"));

  return affectsColour ? segment : null;
}

function removeJfifThumbnail(segment: Buffer): Buffer {
  if (segment.length <= JFIF_SEGMENT_LENGTH) {
    return segment;
  }

  const withoutThumbnail = Buffer.from(
    segment.subarray(0, JFIF_SEGMENT_LENGTH)
  );
  withoutThumbnail.writeUInt16BE(JFIF_SEGMENT_LENGTH - 2, 2);
  withoutThumbnail.writeUInt16BE(0, JFIF_SEGMENT_LENGTH - 2);

  return withoutThumbnail;
}

/** Finds the first marker after a scan's pixel data. */
function findJpegScanEnd(image: Buffer, start: number): number {
  let position = image.indexOf(0xff, start);

  while (position !== -1 && position + 1 < image.length) {
    const next = image.readUInt8(position + 1);

    // 0xff00 is an escaped 0xff, and restart markers belong to the pixel data
    const isPixelData =
      next === 0x00 || (next >= JPEG_MARKER.RST0 && next <= JPEG_MARKER.RST7);

    if (!isPixelData && next !== 0xff) {
      return position;
    }

    position = image.indexOf(0xff, position + (isPixelData ? 2 : 1));
  }

  return image.length;
}
