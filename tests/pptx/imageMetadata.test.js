const assert = require("node:assert/strict");
const fs = require("node:fs");
const os = require("node:os");
const path = require("node:path");
const { test } = require("node:test");
const zlib = require("node:zlib");
const jpeg = require("jpeg-js");
const JSZip = require("jszip");
const { PNG } = require("pngjs");
const { officeSweep } = require("../../dist/index.js");

const SECRET = "SECRET-AUTHOR";
const RELATIONSHIPS =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

function rels(...relationships) {
  const items = relationships.map(
    ([type, target], index) =>
      `<Relationship Id="rId${index + 1}" Type="${RELATIONSHIPS}/${type}" Target="${target}"/>`
  );
  return `<Relationships>${items.join("")}</Relationships>`;
}

/** Sweeps a presentation with two slides that both use the image. */
async function sweepImage(name, image) {
  const zip = new JSZip();
  zip.file("_rels/.rels", rels(["officeDocument", "ppt/presentation.xml"]));
  zip.file(
    "ppt/presentation.xml",
    '<p:presentation><p:sldIdLst><p:sldId r:id="rId1"/><p:sldId r:id="rId2"/></p:sldIdLst></p:presentation>'
  );
  zip.file(
    "ppt/_rels/presentation.xml.rels",
    rels(["slide", "slides/slide1.xml"], ["slide", "slides/slide2.xml"])
  );
  for (const slide of ["slide1", "slide2"]) {
    zip.file(`ppt/slides/${slide}.xml`, "<p:sld/>");
    zip.file(
      `ppt/slides/_rels/${slide}.xml.rels`,
      rels(["image", `../media/${name}`])
    );
  }
  zip.file(`ppt/media/${name}`, image);

  const directory = fs.mkdtempSync(path.join(os.tmpdir(), "office-sweep-"));
  try {
    const source = path.join(directory, "source.pptx");
    const destination = path.join(directory, "swept.pptx");
    fs.writeFileSync(source, await zip.generateAsync({ type: "nodebuffer" }));

    await officeSweep(source, {
      remove: {
        destinationFilePath: destination,
        ppt: { image: { metadata: true } },
      },
    });

    const swept = await JSZip.loadAsync(fs.readFileSync(destination));
    return await swept.file(`ppt/media/${name}`).async("nodebuffer");
  } finally {
    fs.rmSync(directory, { recursive: true });
  }
}

function pixels() {
  const width = 64;
  const height = 48;
  const data = Buffer.alloc(width * height * 4);
  for (let i = 0; i < data.length; i++) {
    data[i] = i % 4 === 3 ? 255 : (i * 7919) % 256;
  }
  return { width, height, data };
}

function jpegSegment(marker, contents) {
  const header = Buffer.from([0xff, marker, 0, 0]);
  header.writeUInt16BE(contents.length + 2, 2);
  return Buffer.concat([header, contents]);
}

function pngChunk(type, contents) {
  const body = Buffer.concat([Buffer.from(type, "latin1"), contents]);
  const length = Buffer.alloc(4);
  length.writeUInt32BE(contents.length);
  const crc = Buffer.alloc(4);
  crc.writeUInt32BE(zlib.crc32(body));
  return Buffer.concat([length, body, crc]);
}

function plainJpeg() {
  return jpeg.encode(pixels(), 80).data;
}

function plainPng() {
  return PNG.sync.write(pixels());
}

test("strips JPEG metadata and keeps the compressed pixels", async () => {
  const plain = plainJpeg();
  const icc = jpegSegment(
    0xe2,
    Buffer.from("ICC_PROFILE\0\x01\x01profile", "latin1")
  );
  const adobe = jpegSegment(
    0xee,
    Buffer.from("Adobe\0\x64\0\0\0\0\x01", "latin1")
  );
  const image = Buffer.concat([
    plain.subarray(0, 2),
    jpegSegment(0xe1, Buffer.from(`Exif\0\0${SECRET}`)),
    jpegSegment(0xe1, Buffer.from(`http://ns.adobe.com/xap/1.0/\0${SECRET}`)),
    icc,
    jpegSegment(0xe2, Buffer.from(`MPF\0${SECRET}`)),
    jpegSegment(0xed, Buffer.from(`Photoshop 3.0\0${SECRET}`)),
    adobe,
    Buffer.from([0xff, 0xff]),
    jpegSegment(0xfe, Buffer.from(SECRET)),
    plain.subarray(2),
    Buffer.from(SECRET),
  ]);

  assert.deepEqual(
    await sweepImage("image1.jpeg", image),
    Buffer.concat([plain.subarray(0, 2), icc, adobe, plain.subarray(2)])
  );
});

test("removes the thumbnail in a JFIF segment", async () => {
  const plain = plainJpeg();
  const jfif = plain.subarray(2, 20);
  assert.equal(jfif.toString("latin1", 4, 9), "JFIF\0");

  const image = Buffer.concat([
    plain.subarray(0, 2),
    jpegSegment(
      0xe0,
      Buffer.concat([jfif.subarray(4, 16), Buffer.from([1, 1, 10, 20, 30])])
    ),
    plain.subarray(20),
  ]);

  assert.deepEqual(await sweepImage("image1.jpg", image), plain);
});

test("keeps every scan and restart marker, and strips between scans", async () => {
  const start = Buffer.from([0xff, 0xd8]);
  const scan = Buffer.concat([
    jpegSegment(0xda, Buffer.from([1, 1, 0, 0, 63, 0])),
    Buffer.from([1, 0xff, 0x00, 2, 0xff, 0xd0, 3, 0xff, 0xd7, 4]),
  ]);
  const comment = jpegSegment(0xfe, Buffer.from(SECRET));
  const table = jpegSegment(0xc4, Buffer.from([0, 1, 2]));
  const end = Buffer.from([0xff, 0xd9]);

  assert.deepEqual(
    await sweepImage(
      "image1.jpg",
      Buffer.concat([start, scan, comment, table, scan, end])
    ),
    Buffer.concat([start, scan, table, scan, end])
  );
});

test("strips PNG metadata and keeps the pixels and rendering chunks", async () => {
  const plain = plainPng();
  const headerEnd = 8 + 25;
  const density = pngChunk("pHYs", Buffer.from([0, 0, 1, 0, 0, 0, 1, 0, 1]));
  const image = Buffer.concat([
    plain.subarray(0, headerEnd),
    density,
    pngChunk("tEXt", Buffer.from(`Author\0${SECRET}`)),
    pngChunk("zTXt", Buffer.from(SECRET)),
    pngChunk("iTXt", Buffer.from(SECRET)),
    pngChunk("eXIf", Buffer.from(SECRET)),
    pngChunk("tIME", Buffer.alloc(7)),
    pngChunk("caBX", Buffer.from(SECRET)),
    plain.subarray(headerEnd),
    Buffer.from(SECRET),
  ]);

  assert.deepEqual(
    await sweepImage("image1.png", image),
    Buffer.concat([
      plain.subarray(0, headerEnd),
      density,
      plain.subarray(headerEnd),
    ])
  );
});

test("goes by the contents when the extension is wrong", async () => {
  const plain = plainPng();
  const image = Buffer.concat([plain, Buffer.from(SECRET)]);

  assert.deepEqual(await sweepImage("image1.jpg", image), plain);
});

test("leaves other formats alone", async () => {
  const image = Buffer.from("GIF89a");

  assert.deepEqual(await sweepImage("image1.gif", image), image);
});

test("rejects images it cannot strip", async () => {
  await assert.rejects(
    sweepImage("image1.jpg", Buffer.from("GIF89a")),
    /Not a JPEG or PNG/
  );
  await assert.rejects(
    sweepImage("image1.png", plainPng().subarray(0, 60)),
    /Invalid PNG/
  );
  await assert.rejects(
    sweepImage("image1.jpg", plainJpeg().subarray(0, 60)),
    /Invalid JPEG/
  );
});
