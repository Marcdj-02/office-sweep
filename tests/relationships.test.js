const assert = require("node:assert/strict");
const fs = require("node:fs");
const os = require("node:os");
const path = require("node:path");
const { test } = require("node:test");
const JSZip = require("jszip");
const { PNG } = require("pngjs");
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
      `<Relationship Id="rId${index + 1}" Type="${
        type.startsWith("http") ? type : `${RELATIONSHIPS}/${type}`
      }" Target="${target}" ${attributes}/>`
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

test("accepts parts without a relationships file", async () => {
  const document = await sweep(
    "docx",
    {
      "_rels/.rels": rels(["officeDocument", "word/document.xml"]),
      "word/document.xml": "<w:document/>",
    },
    { word: { comments: true } }
  );
  assert.ok(document.file("word/document.xml"));

  const presentation = await sweep(
    "pptx",
    {
      "_rels/.rels": rels(["officeDocument", "ppt/presentation.xml"]),
      "ppt/presentation.xml":
        '<p:presentation><p:sldIdLst><p:sldId r:id="rId1"/></p:sldIdLst></p:presentation>',
      "ppt/_rels/presentation.xml.rels": rels(["slide", "slides/slide1.xml"]),
      "ppt/slides/slide1.xml": "<p:sld/>",
    },
    { ppt: { notes: true } }
  );
  assert.ok(presentation.file("ppt/slides/slide1.xml"));
});

test("rejects a relationship to a part that is not in the file", async () => {
  await assert.rejects(
    sweep(
      "pptx",
      {
        "_rels/.rels": rels(["officeDocument", "ppt/presentation.xml"]),
        "ppt/presentation.xml": "<p:presentation/>",
        "ppt/_rels/presentation.xml.rels": rels(["slide", "slides/gone.xml"]),
      },
      { ppt: { notes: true } }
    ),
    /File not found: ppt\/slides\/gone\.xml/
  );
});

test("removes every Word comment, the commenters, and prints nothing", async (t) => {
  const microsoft = "http://schemas.microsoft.com/office";
  const commentParts = {
    "comments.xml": "comments",
    "commentsExtended.xml": `${microsoft}/2011/relationships/commentsExtended`,
    "commentsIds.xml": `${microsoft}/2016/09/relationships/commentsIds`,
    "commentsExtensible.xml": `${microsoft}/2018/08/relationships/commentsExtensible`,
    "people.xml": `${microsoft}/2011/relationships/people`,
  };
  const comment = (id) =>
    `<w:commentRangeStart w:id="${id}"/><w:t>text ${id}</w:t><w:commentRangeEnd w:id="${id}"/><w:commentReference w:id="${id}"/>`;

  const files = {
    "_rels/.rels": rels(["officeDocument", "word/document.xml"]),
    "word/document.xml": `<w:document>${comment(0)}${comment(1)}</w:document>`,
    "word/styles.xml": "<w:styles/>",
    "word/_rels/document.xml.rels": rels(
      ["styles", "styles.xml"],
      ...Object.entries(commentParts).map(([name, type]) => [type, name])
    ),
  };
  for (const name of Object.keys(commentParts)) {
    files[`word/${name}`] = "Jane Doe";
  }

  const log = t.mock.method(console, "log", () => {});
  const swept = await sweep("docx", files, { word: { comments: true } });
  const logCount = log.mock.callCount();
  log.mock.restore();

  assert.equal(logCount, 0);
  assert.equal(
    await swept.file("word/document.xml").async("string"),
    "<w:document><w:t>text 0</w:t><w:t>text 1</w:t></w:document>"
  );
  const remaining = await swept
    .file("word/_rels/document.xml.rels")
    .async("string");
  assert.match(remaining, /styles\.xml/);
  for (const name of Object.keys(commentParts)) {
    assert.equal(swept.file(`word/${name}`), null);
    assert.ok(!remaining.includes(name), `${name} is still referenced`);
  }
});

test("strips images used only on masters, layouts and themes", async () => {
  const plain = PNG.sync.write(new PNG({ width: 2, height: 2 }));
  const image = Buffer.concat([plain, Buffer.from("SECRET-AUTHOR")]);
  const names = ["master", "layout", "theme", "notesMaster", "handoutMaster"];

  const files = {
    "_rels/.rels": rels(["officeDocument", "ppt/presentation.xml"]),
    "ppt/presentation.xml": "<p:presentation/>",
    "ppt/_rels/presentation.xml.rels": rels(
      ["slideMaster", "slideMasters/slideMaster1.xml"],
      ["notesMaster", "notesMasters/notesMaster1.xml"],
      ["handoutMaster", "handoutMasters/handoutMaster1.xml"]
    ),
    "ppt/slideMasters/slideMaster1.xml": "<p:sldMaster/>",
    "ppt/slideMasters/_rels/slideMaster1.xml.rels": rels(
      ["image", "../media/master.png"],
      ["slideLayout", "../slideLayouts/slideLayout1.xml"],
      ["theme", "../theme/theme1.xml"]
    ),
    "ppt/slideLayouts/slideLayout1.xml": "<p:sldLayout/>",
    "ppt/slideLayouts/_rels/slideLayout1.xml.rels": rels(
      ["slideMaster", "../slideMasters/slideMaster1.xml"],
      ["image", "../media/layout.png"]
    ),
    "ppt/theme/theme1.xml": "<a:theme/>",
    "ppt/theme/_rels/theme1.xml.rels": rels(["image", "../media/theme.png"]),
    "ppt/notesMasters/notesMaster1.xml": "<p:notesMaster/>",
    "ppt/notesMasters/_rels/notesMaster1.xml.rels": rels([
      "image",
      "../media/notesMaster.png",
    ]),
    "ppt/handoutMasters/handoutMaster1.xml": "<p:handoutMaster/>",
    "ppt/handoutMasters/_rels/handoutMaster1.xml.rels": rels([
      "image",
      "../media/handoutMaster.png",
    ]),
  };
  for (const name of names) {
    files[`ppt/media/${name}.png`] = image;
  }

  const swept = await sweep("pptx", files, {
    ppt: { image: { metadata: true } },
  });

  for (const name of names) {
    assert.deepEqual(
      await swept.file(`ppt/media/${name}.png`).async("nodebuffer"),
      plain,
      `${name}.png still has metadata`
    );
  }
});

test("rejects a Strict Open XML file instead of leaving it unswept", async () => {
  const strict = "http://purl.oclc.org/ooxml/officeDocument/relationships";

  await assert.rejects(
    sweep(
      "docx",
      {
        "_rels/.rels": rels([`${strict}/officeDocument`, "word/document.xml"]),
        "word/document.xml": "<w:document/>",
        "word/_rels/document.xml.rels": rels([
          `${strict}/comments`,
          "comments.xml",
        ]),
        "word/comments.xml": "Jane Doe",
      },
      { word: { comments: true } }
    ),
    /No main document found/
  );
});
