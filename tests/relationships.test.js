const assert = require("node:assert/strict");
const fs = require("node:fs");
const os = require("node:os");
const path = require("node:path");
const { test } = require("node:test");
const JSZip = require("jszip");
const { officeSweep } = require("../dist/index.js");

const RELATIONSHIPS =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

const NOTES = ["notesSlide", "../notesSlides/notesSlide1.xml"];
const LINKED_IMAGE = [
  "image",
  "https://example.org/a.png",
  'TargetMode="External"',
];

function rels(...relationships) {
  const items = relationships.map(
    ([type, target, attributes = ""], index) =>
      `<Relationship Id="rId${index + 1}" Type="${RELATIONSHIPS}/${type}" Target="${target}" ${attributes}/>`
  );
  return `<Relationships>${items.join("")}</Relationships>`;
}

async function sweep(extension, files, remove) {
  const zip = new JSZip();
  for (const [name, contents] of Object.entries(files)) {
    zip.file(name, contents);
  }

  const directory = fs.mkdtempSync(path.join(os.tmpdir(), "office-sweep-"));
  try {
    const source = path.join(directory, `source.${extension}`);
    const destination = path.join(directory, `swept.${extension}`);
    fs.writeFileSync(source, await zip.generateAsync({ type: "nodebuffer" }));

    await officeSweep(source, {
      remove: { destinationFilePath: destination, ...remove },
    });

    return await JSZip.loadAsync(fs.readFileSync(destination));
  } finally {
    fs.rmSync(directory, { recursive: true });
  }
}

/** Sweeps a presentation in which every slide has the given relationships. */
function sweepPresentation({ slideCount, slideRelationships }) {
  const slides = Array.from({ length: slideCount }, (_, index) => index + 1);
  const slideIds = slides.map((slide) => `<p:sldId r:id="rId${slide}"/>`);
  const slideIdList =
    slideCount === 0 ? "" : `<p:sldIdLst>${slideIds.join("")}</p:sldIdLst>`;

  const files = {
    "_rels/.rels": rels(["officeDocument", "ppt/presentation.xml"]),
    "ppt/presentation.xml": `<p:presentation>${slideIdList}</p:presentation>`,
    "ppt/_rels/presentation.xml.rels": rels(
      ...slides.map((slide) => ["slide", `slides/slide${slide}.xml`])
    ),
    "ppt/notesSlides/notesSlide1.xml": "speaker notes",
  };
  for (const slide of slides) {
    files[`ppt/slides/slide${slide}.xml`] = "<p:sld/>";
    files[`ppt/slides/_rels/slide${slide}.xml.rels`] = rels(
      ...slideRelationships
    );
  }

  return sweep("pptx", files, {
    ppt: { notes: true, image: { metadata: true } },
  });
}

test("sweeps a presentation with one slide", async () => {
  const swept = await sweepPresentation({
    slideCount: 1,
    slideRelationships: [NOTES],
  });

  assert.equal(swept.file("ppt/notesSlides/notesSlide1.xml"), null);
});

test("accepts a presentation without slides", async () => {
  const swept = await sweepPresentation({
    slideCount: 0,
    slideRelationships: [],
  });

  assert.ok(swept.file("ppt/presentation.xml"));
});

test("accepts a slide without relationships", async () => {
  const swept = await sweepPresentation({
    slideCount: 2,
    slideRelationships: [],
  });

  assert.ok(swept.file("ppt/slides/slide2.xml"));
});

test("keeps an image linked from the web, and sweeps the rest of the slide", async () => {
  const swept = await sweepPresentation({
    slideCount: 2,
    slideRelationships: [LINKED_IMAGE, NOTES],
  });

  assert.equal(swept.file("ppt/notesSlides/notesSlide1.xml"), null);
  assert.match(
    await swept.file("ppt/slides/_rels/slide1.xml.rels").async("string"),
    /https:\/\/example\.org\/a\.png/
  );
});

test("accepts a Word document whose only relationship is a linked image", async () => {
  const swept = await sweep(
    "docx",
    {
      "_rels/.rels": rels(["officeDocument", "word/document.xml"]),
      "word/document.xml": "<w:document/>",
      "word/_rels/document.xml.rels": rels(LINKED_IMAGE),
    },
    {}
  );

  assert.match(
    await swept.file("word/_rels/document.xml.rels").async("string"),
    /https:\/\/example\.org\/a\.png/
  );
});
