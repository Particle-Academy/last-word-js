import { afterAll, describe, it, expect, beforeAll } from "vitest";
import { execFileSync } from "node:child_process";
import { mkdtempSync, rmSync, writeFileSync, readFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { Agent, unzipSync } from "../src";
import chartCases from "../test/fixtures/charts.json";
import namedImagesFixture from "../test/fixtures/named-images.json";
import { perDrawing } from "./support/stored-once";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
const namedImages = namedImagesFixture as any;

/**
 * Cross-engine WRITER parity — the guarantee this pair was missing.
 *
 * `last-word` and `last-word-js` are a matched PHP + Node pair, and until now
 * only one direction was checked: `cross-read.test.ts` proves the Node reader
 * restores a frozen docx the PHP writer produced. Nothing compared the two
 * WRITERS. Both siblings in this family — `holy-sheet` and `dark-slide` — diff
 * PHP output against Node's for the same input; this one did not, so the two
 * engines could drift apart on everything the frozen fixture happens not to
 * contain, and nothing would say so.
 *
 * PHP is the reference: it shipped first, and the pair's contract is "same
 * document either backend."
 *
 * ## Parts, not the container
 *
 * The .docx files can NEVER match byte-for-byte and it would be wrong to try.
 * PHP writes through `ZipArchive` (DEFLATE, real mtimes); this port writes
 * STORE with a fixed 1980-01-01 DOS date. So the comparison unzips both and
 * diffs each part — which is the real contract anyway, since a reader sees
 * parts and never the compression.
 */

const PHP_SCRIPT = join(__dirname, "..", "scripts", "php-tobytes.php");

/** `php` may only resolve through the shell (Herd shims etc.). */
function php(args: string[], opts: Parameters<typeof execFileSync>[2] = {}): Buffer {
  return execFileSync("php", args, { shell: true, ...opts }) as Buffer;
}

function phpAvailable(): boolean {
  try {
    php(["--version"], { stdio: "ignore" });
    return true;
  } catch {
    return false;
  }
}

const META = { creator: "Parity", created: "2024-01-01T00:00:00Z", modified: "2024-01-01T00:00:00Z" };

const RED_PNG =
  "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAEElEQVR42mP4z8AARAwQCgAf7gP9Y167WwAAAABJRU5ErkJggg==";

const note = (text: string): unknown => ({ text: "", footnote: { blocks: [{ type: "paragraph", runs: [{ text }] }] } });

const FOOTNOTE_DOC = {
  title: "Footnotes",
  metadata: META,
  page: { margins: { bottom: 54, header: 18, footer: 27 }, footer: { right: "Page {page} of {pages}" } },
  blocks: [
    { type: "heading", level: 1, runs: [{ text: "Results" }, note("Unaudited.")] },
    { type: "paragraph", runs: [{ text: "Revenue grew " }, { text: "18%", bold: true }, note("Against FY2025."), { text: " on the prior year." }] },
    { type: "paragraph", runs: [{ text: "Twice" }, note("Ibid."), note("Ibid.")] },
    { type: "paragraph", runs: [note("Only a mark.")] },
    {
      type: "paragraph",
      runs: [
        { text: "Rich" },
        {
          text: "",
          footnote: {
            blocks: [
              { type: "paragraph", align: "justify", runs: [{ text: "Sources: ", bold: true }, { text: "the ledger", italic: true }] },
              { type: "image", src: RED_PNG, alt: "seal" },
              { type: "quote", blocks: [{ type: "paragraph", runs: [{ text: "Quoted in a note" }] }] },
              { type: "paragraph", runs: [{ text: " leading space kept" }] },
            ],
          },
        },
      ],
    },
    { type: "paragraph", runs: [{ text: "Code" }, { text: "", footnote: { blocks: [{ type: "code", language: "sql", text: "select 1;" }] } }] },
    { type: "image", src: RED_PNG, alt: "body image after a note image" },
  ],
};

/** A footnote holding what the WRITERS still build differently (link, list, table): each reader must still read the other's file. */
const FOOTNOTE_READ_DOC = {
  blocks: [
    {
      type: "paragraph",
      runs: [
        { text: "Rich" },
        {
          text: "",
          footnote: {
            blocks: [
              { type: "paragraph", runs: [{ text: "Sources: ", bold: true }, { text: "the ledger", link: "https://example.com/ledger" }] },
              { type: "list", ordered: true, items: [{ runs: [{ text: "Ledger" }] }, { runs: [{ text: "Board pack" }] }] },
              { type: "table", rows: [{ cells: [{ blocks: [{ type: "paragraph", runs: [{ text: "FY26" }] }] }] }] },
            ],
          },
        },
      ],
    },
  ],
};

/**
 * First / even bands, every field token and `meta.author` (PHP 0.16.0), on a
 * body of plain paragraphs only, so EVERY part must match PHP -- document.xml,
 * each header and footer part, settings, core and both rels; see the
 * dedicated test.
 */
const BAND_VARIANTS_DOC = {
  title: "Board memo",
  meta: { author: "Ada & Lovelace" },
  page: {
    margins: { left: 54, right: 54 },
    header: { left: "Board memo | continued", right: "Printed {date} at {time}" },
    footer: { left: "{author} | {title}", center: "Section {section} of {sectionpages}", right: "Page {page} of {pages}", size: 8 },
    firstHeader: { left: "BOARD MEMO", right: "{date:d MMMM yyyy}", color: "#1F3A5F", size: 11 },
    firstFooter: { blocks: [] },
    evenHeader: { left: "{filename}", right: "{time:HH:mm} {Date} {foo}" },
    evenFooter: { center: "Even {page}" },
  },
  blocks: [
    { type: "paragraph", runs: [{ text: "Literal in the body: {page} {date} {author}." }] },
    { type: "paragraph", runs: [{ text: "Second paragraph." }] },
  ],
};

/** A blank first page with no default of that kind: asks for nothing. Footer variants only; header untouched. */
const BAND_EDGES_DOC = {
  meta: { author: "Only an author" },
  page: {
    footer: { right: "{page}" },
    firstFooter: { left: "" },
    firstHeader: { blocks: [] },
    evenHeader: { left: "Even only" },
  },
  blocks: [{ type: "paragraph", runs: [{ text: "Body" }] }],
};

const DOCS: Record<string, unknown> = {
  /** The floor: if this diverges, nothing below is worth reading. */
  minimal: {
    title: "Minimal",
    metadata: META,
    blocks: [{ type: "paragraph", runs: [{ text: "Hello." }] }],
  },

  /** Every inline mark, together, since they compose into one run list. */
  inlineMarks: {
    title: "Marks",
    metadata: META,
    blocks: [
      { type: "heading", level: 1, runs: [{ text: "Heading" }] },
      {
        type: "paragraph",
        runs: [
          { text: "plain " },
          { text: "bold", bold: true },
          { text: " " },
          { text: "italic", italic: true },
          { text: " " },
          { text: "under", underline: true },
          { text: " " },
          { text: "struck", strike: true },
          { text: " " },
          { text: "code", code: true },
          { text: " " },
          { text: "link", link: "https://particle.academy" },
          { text: " " },
          { text: "colored", color: "#C0392B" },
          { text: " " },
          { text: "high", highlight: "#FFF3A0" },
        ],
      },
    ],
  },

  /** Structure: lists, a table with a header row, and a block quote. */
  structure: {
    title: "Structure",
    metadata: META,
    blocks: [
      { type: "list", ordered: false, items: [{ runs: [{ text: "one" }] }, { runs: [{ text: "two" }] }] },
      { type: "list", ordered: true, items: [{ runs: [{ text: "first" }] }, { runs: [{ text: "second" }] }] },
      { type: "quote", blocks: [{ type: "paragraph", runs: [{ text: "a quotation" }] }] },
      {
        type: "table",
        rows: [
          {
            header: true,
            cells: [
              { blocks: [{ type: "paragraph", runs: [{ text: "Name", bold: true }] }] },
              { blocks: [{ type: "paragraph", runs: [{ text: "Qty", bold: true }] }] },
            ],
          },
          {
            cells: [
              { blocks: [{ type: "paragraph", runs: [{ text: "Widget" }] }] },
              { blocks: [{ type: "paragraph", runs: [{ text: "3" }] }] },
            ],
          },
        ],
      },
    ],
  },

  /**
   * Non-ASCII, because this is where two engines that index strings
   * differently come apart. PHP slices by BYTE and this port by UTF-16 code
   * unit; they agree today by accident rather than by design, and nothing was
   * checking that for the WRITER.
   */
  unicode: {
    title: "Unicode",
    metadata: META,
    blocks: [
      { type: "heading", level: 2, runs: [{ text: "日本語の見出し" }] },
      {
        type: "paragraph",
        runs: [
          { text: "café naïve " },
          { text: "強調", bold: true },
          { text: " emoji 🎉 " },
          { text: "á combining" },
        ],
      },
      { type: "code", language: "php", text: '<?php $x = "café"; // 日本語\n$emoji = "🎉";' },
    ],
  },

  /**
   * The empty-vs-absent case the conformance policy calls for: a zero, an
   * empty string and an empty list in optional positions, which is exactly
   * what a serializer with `omitempty` semantics drops on the floor.
   */
  emptyValues: {
    title: "",
    metadata: META,
    blocks: [
      { type: "paragraph", runs: [{ text: "" }] },
      { type: "paragraph", runs: [{ text: "0" }] },
    ],
  },

  /** Running header + footer with live page fields, on narrowed margins (tab stops follow them). */
  bands: {
    title: "Bands",
    metadata: META,
    page: {
      margins: { left: 54, right: 54 },
      header: { right: "Board of Directors", color: "#1F3A5F" },
      footer: { left: "Q3 Board Memo | Confidential", center: "Draft", right: "Page {page} of {pages}", size: 8 },
    },
    blocks: [{ type: "paragraph", runs: [{ text: "Body" }, { text: "link", link: "https://example.com" }] }],
  },

  /**
   * Footnotes (PHP 0.15.0) and the header / footer distances. Body and notes
   * hold only constructs both engines already write identically (no list, table
   * or hyperlink, whose divergences are in the ledger below), so EVERY part of
   * this document must match -- document.xml included; see the dedicated test.
   */
  footnotes: FOOTNOTE_DOC,

  /** First / even bands, every field token and meta.author (PHP 0.16.0). */
  bandVariants: BAND_VARIANTS_DOC,
  bandEdges: BAND_EDGES_DOC,
};

/**
 * Parts where the two writers are KNOWN to differ, with why.
 *
 * Every one of these was found by running this suite for the first time. None
 * is a rendering difference — Word opens both files identically — but the
 * engines are demonstrably not emitting the same document, and that is worth
 * being able to see rather than assume away.
 *
 * **Deliberately not "fixed" here.** Reconciling them means changing what one
 * engine writes, which is consumer-visible output, and in two of the three
 * cases the PORT is arguably the more correct one — so "make TS match PHP",
 * the obvious move given PHP is the reference, would remove the better
 * behaviour. That is a decision for the owner of the pair, not a side effect of
 * writing the suite that found it.
 *
 * The list ratchets both ways: a NEW divergent part fails, and an entry that
 * stops being true fails too, so it cannot rot into a permanent excuse.
 */
const KNOWN_DIVERGENT_PARTS: Record<string, string> = {
  /**
   * THE SERIOUS ONE. This is the document body — not boilerplate — so the two
   * engines are emitting materially different documents for the same input.
   * Three distinct causes, and they drift in BOTH directions, which rules out
   * "one engine is simply ahead":
   *
   *   hyperlink  the port emits w:history="1"; PHP does not
   *   list       PHP emits <w:pStyle w:val="ListParagraph"/>; the port does not
   *   table      the port references <w:tblStyle w:val="LastWordTable"/>; PHP
   *              inlines <w:tblBorders> instead
   *
   * The table difference is the one a reader can SEE: borders coming from a
   * named style versus borders written into the table properties. Combined with
   * the styles.xml divergence below, a table written by one backend and a table
   * written by the other are not the same object.
   *
   * Recorded rather than fixed because choosing between a named style and inline
   * borders changes rendered output for every existing consumer, and that is the
   * pair owner's call. It is the headline finding of this suite's first run.
   */
  "word/document.xml":
    "Lists, tables and hyperlinks are built differently by the two engines — see " +
    "the block comment above. User-visible for tables.",

  "[Content_Types].xml":
    "PHP declares Default extensions for png/jpeg unconditionally; the port only " +
    "declares what the document actually contains. Both are valid OOXML — Word " +
    "tolerates an unused Default — so this is a question of which is tidier, not " +
    "which works.",

  /**
   * THREE causes, not one. This entry named only the first until 2026-10-07, when
   * adding template binding (last-word#3) required reading both engines' style
   * sets side by side. **A ledger entry that understates is the thing this file
   * exists to prevent**, so the other two are written down:
   *
   *   1. w:eastAsia      the port emits it alongside w:ascii/w:hAnsi/w:cs in the
   *                      default run properties; PHP omits it.
   *   2. Heading1 SIZE   the port writes 40 half-points (20pt), PHP 36 (18pt).
   *                      Levels 2-6 agree. **User-visible**: the same document
   *                      gets a different top heading size from each engine.
   *   3. MISSING STYLES  PHP defines `Title` and `ListParagraph`; the port defines
   *                      neither. `ListParagraph` pairs with the document.xml
   *                      difference above (PHP emits the pStyle, the port does
   *                      not), so the port is self-consistent -- but a HOUSE
   *                      TEMPLATE's "Title" and "List Paragraph" styles therefore
   *                      bind in PHP and have nothing to bind to here.
   *
   * (1) is arguably better in the port: without an eastAsia font Word picks its
   * own for CJK runs, which is exactly the text the `unicode` case exercises.
   * (2) and (3) are drift rather than a decision either way.
   *
   * Recorded rather than fixed, for the same reason as the table difference:
   * changing either engine's style set changes rendered output for every existing
   * consumer, and that is the pair owner's call.
   */
  "word/styles.xml":
    'Three causes: the port emits w:eastAsia="Calibri" where PHP omits it; ' +
    "Heading1 is 40 half-points here and 36 in PHP (user-visible); and PHP " +
    "defines Title + ListParagraph, which the port does not. See the comment above.",

  "word/numbering.xml":
    '<w:multiLevelType w:val="hybridMultilevel"/> is present in the port and absent ' +
    "in PHP. Word itself writes it, so again the port looks closer to what a real " +
    "document contains; PHP's lists still render, they are just less explicitly typed.",
};

/**
 * Every chart case (last-word#4), shared verbatim with PHP and Python. A chart is
 * new, so it carries NO ledger: its document body, chart part, relationships and
 * every part of its embedded workbook must match PHP exactly. Only the three
 * boilerplate parts already in KNOWN_DIVERGENT_PARTS may differ.
 */
const CHART_DOCS: Record<string, unknown> = Object.fromEntries(
  Object.entries(chartCases)
    .filter(([name]) => name !== "_comment")
    .map(([name, doc]) => [`chart_${name}`, doc]),
);

const BOILERPLATE_ONLY = ["[Content_Types].xml", "word/numbering.xml", "word/styles.xml"];

const HAS_PHP = phpAvailable();

/**
 * In CI a missing PHP is a FAILURE, not a skip.
 *
 * `skipIf(!HAS_PHP)` on its own is how the other two suites in this family
 * reported success with zero cross-engine coverage for months — the workflow
 * installed Node only, every parity test skipped, and the build went green. A
 * green build asserting nothing is worse than a red one, because nobody
 * investigates green.
 */
if (process.env.CI && !HAS_PHP) {
  throw new Error(
    "php is not on PATH. This suite is the cross-engine parity guarantee; " +
      "skipping it in CI would report success with no coverage. Install PHP, " +
      "or set LAST_WORD_PHP_SRC and ensure `php` resolves.",
  );
}

describe.skipIf(!HAS_PHP)("cross-engine writer parity (PHP vs TS)", () => {
  let dir: string;

  beforeAll(() => {
    dir = mkdtempSync(join(tmpdir(), "last-word-parity-"));
  });
  afterAll(() => rmSync(dir, { recursive: true, force: true }));

  const writeBoth = (name: string, doc: unknown) => {
    const docFile = join(dir, `${name}.json`);
    const phpOut = join(dir, `${name}.php.docx`);
    writeFileSync(docFile, JSON.stringify(doc));
    php([PHP_SCRIPT, docFile, phpOut]);

    return {
      phpParts: unzipSync(new Uint8Array(readFileSync(phpOut))),
      tsParts: perDrawing(unzipSync(Agent.toBytes(doc))),
    };
  };

  for (const [name, doc] of Object.entries(DOCS)) {
    it(`emits the same OOXML parts: ${name}`, () => {
      const { phpParts, tsParts } = writeBoth(name, doc);

      expect(Object.keys(tsParts).sort(), "the two engines wrote different part sets").toEqual(
        Object.keys(phpParts).sort(),
      );

      const dec = new TextDecoder();
      const differing: string[] = [];

      for (const part of Object.keys(phpParts)) {
        const a = dec.decode(phpParts[part]!);
        const b = dec.decode(tsParts[part]!);
        if (a === b) continue;

        differing.push(part);
        expect(
          KNOWN_DIVERGENT_PARTS,
          `NEW divergence in ${part} for "${name}" — the engines have drifted apart somewhere ` +
            `that was previously identical. Fix it, or add it to KNOWN_DIVERGENT_PARTS with a reason.`,
        ).toHaveProperty(part);
      }

      // The floor, and the reason `minimal` exists: whatever else diverges, a
      // plain paragraph must be identical. If this ever fails, the engines have
      // stopped agreeing about the simplest possible document and nothing else
      // in this file is worth reading.
      if (name === "minimal") {
        expect(
          differing,
          "the engines disagree on the BODY of a single plain paragraph — the boilerplate " +
            "parts diverge everywhere (see KNOWN_DIVERGENT_PARTS), but this one must not",
        ).not.toContain("word/document.xml");
      }
    });
  }

  for (const [name, doc] of Object.entries(CHART_DOCS)) {
    it(`emits the same chart parts as PHP, workbook included: ${name}`, () => {
      const { phpParts, tsParts } = writeBoth(name, doc);
      expect(Object.keys(tsParts).sort(), "the two engines wrote different part sets").toEqual(Object.keys(phpParts).sort());
      expect(Object.keys(phpParts)).toContain("word/charts/chart1.xml");

      const dec = new TextDecoder();
      const differing: string[] = [];
      for (const part of Object.keys(phpParts)) {
        if (part.endsWith(".xlsx")) {
          // A nested package: PHP deflates it and this port stores it, so the
          // container can never match -- its PARTS must, every one.
          const phpInner = unzipSync(phpParts[part]!);
          const tsInner = unzipSync(tsParts[part]!);
          expect(Object.keys(tsInner), `${part}: workbook part list`).toEqual(Object.keys(phpInner));
          for (const inner of Object.keys(phpInner)) {
            expect(dec.decode(tsInner[inner]!), `${part} > ${inner}`).toBe(dec.decode(phpInner[inner]!));
          }
          continue;
        }
        if (dec.decode(phpParts[part]!) !== dec.decode(tsParts[part]!)) differing.push(part);
      }
      expect(differing.filter((p) => !BOILERPLATE_ONLY.includes(p)), "a chart document diverged outside the known boilerplate").toEqual([]);
    });

    it(`reads PHP's chart back to the same document: ${name}`, () => {
      const docFile = join(dir, `${name}.read.json`);
      const phpOut = join(dir, `${name}.read.php.docx`);
      writeFileSync(docFile, JSON.stringify(doc));
      php([PHP_SCRIPT, docFile, phpOut]);
      expect(Agent.read(new Uint8Array(readFileSync(phpOut)))).toEqual(doc);
    });
  }

  it("the known-divergence list is accurate and only shrinks", () => {
    // A stale entry is worse than none: it would keep excusing a part that has
    // since been reconciled, and quietly re-open the hole if it regressed.
    const { phpParts, tsParts } = writeBoth("ledger", DOCS.structure);
    const dec = new TextDecoder();

    const actuallyDiffering = Object.keys(phpParts).filter(
      (part) => dec.decode(phpParts[part]!) !== dec.decode(tsParts[part]!),
    );

    expect(actuallyDiffering.sort(), "KNOWN_DIVERGENT_PARTS no longer matches reality").toEqual(
      Object.keys(KNOWN_DIVERGENT_PARTS).sort(),
    );
  });

  it("emits every part of a footnoted document exactly as PHP does, the body included", () => {
    const { phpParts, tsParts } = writeBoth("footnotes-strict", FOOTNOTE_DOC);
    const dec = new TextDecoder();

    expect(Object.keys(phpParts)).toContain("word/footnotes.xml");
    expect(Object.keys(phpParts)).toContain("word/_rels/footnotes.xml.rels");
    expect(Object.keys(phpParts)).toContain("word/settings.xml");
    for (const part of ["word/document.xml", "word/footnotes.xml", "word/_rels/footnotes.xml.rels", "word/settings.xml", "word/_rels/document.xml.rels"]) {
      expect(dec.decode(tsParts[part]!), part).toBe(dec.decode(phpParts[part]!));
    }
  });

  it.each([
    ["bandVariants", BAND_VARIANTS_DOC],
    ["bandEdges", BAND_EDGES_DOC],
  ])("emits every part of a first/even-band, field and meta document exactly as PHP does: %s", (name, doc) => {
    const { phpParts, tsParts } = writeBoth(`${name}-strict`, doc);
    const dec = new TextDecoder();
    const bandParts = Object.keys(phpParts).filter((p) => /^word\/(header|footer)\d+\.xml$/.test(p));

    // The document must have exercised what it is here for.
    if (name === "bandVariants") {
      expect(bandParts.sort()).toEqual([
        "word/footer1.xml",
        "word/footer2.xml",
        "word/footer3.xml",
        "word/header1.xml",
        "word/header2.xml",
        "word/header3.xml",
      ]);
      expect(dec.decode(phpParts["word/document.xml"]!)).toContain("<w:titlePg/>");
      expect(dec.decode(phpParts["word/settings.xml"]!)).toContain("<w:evenAndOddHeaders/>");
      expect(dec.decode(phpParts["docProps/core.xml"]!)).toContain("<dc:creator>");
    }
    expect(Object.keys(tsParts).sort(), "the two engines wrote different part sets").toEqual(Object.keys(phpParts).sort());
    for (const part of [...bandParts, "word/document.xml", "word/settings.xml", "docProps/core.xml", "_rels/.rels", "word/_rels/document.xml.rels"]) {
      if (phpParts[part] === undefined) continue;
      expect(dec.decode(tsParts[part]!), part).toBe(dec.decode(phpParts[part]!));
    }
  });

  it.each([
    ["bandVariants", BAND_VARIANTS_DOC],
    ["bandEdges", BAND_EDGES_DOC],
  ])("reads PHP's first/even bands, fields and meta back to the same document: %s", (name, doc) => {
    const docFile = join(dir, `${name}-read.json`);
    const phpOut = join(dir, `${name}-read.php.docx`);
    writeFileSync(docFile, JSON.stringify(doc));
    php([PHP_SCRIPT, docFile, phpOut]);

    const fromPhp = Agent.read(new Uint8Array(readFileSync(phpOut)));
    expect(fromPhp).toStrictEqual(Agent.read(Agent.toBytes(doc as never)));
    if (name === "bandVariants") expect(fromPhp).toEqual(doc);
  });

  it("reads PHP's footnotes back to the same document, links, lists and tables included", () => {
    const docFile = join(dir, "footnotes-read.json");
    const phpOut = join(dir, "footnotes-read.php.docx");
    writeFileSync(docFile, JSON.stringify(FOOTNOTE_READ_DOC));
    php([PHP_SCRIPT, docFile, phpOut]);

    expect(Agent.read(new Uint8Array(readFileSync(phpOut)))).toStrictEqual(FOOTNOTE_READ_DOC);
    expect(Agent.read(new Uint8Array(readFileSync(phpOut)))).toStrictEqual(Agent.read(Agent.toBytes(FOOTNOTE_READ_DOC)));
  });

  /**
   * Named images (CC-fancy-0039), against a LIVE PHP: the shared fixture's documents
   * and images, written by both engines. named-images.test.ts holds PHP's part
   * hashes and runs without PHP; this is the same contract checked against whatever
   * PHP is checked out beside it, so a PHP change the fixture has not caught up with
   * shows here. Every part but the three boilerplate ones must match.
   */
  for (const name of Object.keys(namedImages.cases)) {
    it(`emits the same parts as PHP for a named-image document: ${name}`, () => {
      const doc = namedImages.cases[name].doc;
      const docFile = join(dir, `named-${name}.json`);
      const optionsFile = join(dir, `named-${name}.options.json`);
      const phpOut = join(dir, `named-${name}.php.docx`);
      writeFileSync(docFile, JSON.stringify(doc));
      writeFileSync(optionsFile, JSON.stringify({ images: namedImages.images }));
      php([PHP_SCRIPT, docFile, phpOut, optionsFile]);
      const phpParts = unzipSync(new Uint8Array(readFileSync(phpOut)));
      const tsParts = perDrawing(unzipSync(Agent.toBytes(doc, { images: namedImages.images })));

      expect(Object.keys(tsParts).sort(), "the two engines wrote different part sets").toEqual(Object.keys(phpParts).sort());
      expect(Object.keys(phpParts).some((p) => p.startsWith("word/media/")), "no image was written").toBe(true);
      const dec = new TextDecoder();
      for (const part of Object.keys(phpParts)) {
        if (BOILERPLATE_ONLY.includes(part)) continue;
        if (part.startsWith("word/media/")) {
          expect(tsParts[part], part).toEqual(phpParts[part]);
        } else {
          expect(dec.decode(tsParts[part]!), `${name}: ${part}`).toBe(dec.decode(phpParts[part]!));
        }
      }
    });
  }

  it("compared something — the loop is not empty", () => {
    // The guard the other suites lacked. If DOCS emptied, or unzip returned
    // nothing, every assertion above would vanish and this file would still
    // report success.
    const { phpParts } = writeBoth("guard", DOCS.minimal);

    expect(Object.keys(DOCS).length).toBeGreaterThan(3);
    expect(Object.keys(phpParts).length).toBeGreaterThan(3);
    expect(Object.keys(phpParts)).toContain("word/document.xml");
  });

  it("each engine reads the other's file to the same document", () => {
    // Parts matching is the strict check; this is the one that matters to a
    // consumer, and it catches a shared writer bug that a part diff cannot —
    // if both engines emit the same WRONG bytes, they still agree here, but a
    // reader disagreeing with the writer shows up.
    const { tsParts } = writeBoth("roundtrip", DOCS.inlineMarks);
    void tsParts;

    const phpOut = join(dir, "roundtrip.php.docx");
    const fromPhp = Agent.read(new Uint8Array(readFileSync(phpOut)));
    const fromTs = Agent.read(Agent.toBytes(DOCS.inlineMarks));

    expect(fromTs).toEqual(fromPhp);
  });
});

if (!HAS_PHP) {
  // eslint-disable-next-line no-console
  console.warn("[parity] php not found on PATH — cross-engine writer parity skipped (fails in CI).");
}
