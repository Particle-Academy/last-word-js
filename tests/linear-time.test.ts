import { describe, it, expect } from "vitest";
import { Agent, fromMarkdown } from "../src";
import { NS, docx, words } from "./support/docx";
import { ascii, cfb, odt, word, zip } from "./support/legacy-files";

/*
 * A long run of one character costs its length. Each text here is one that a pattern once
 * tried again from every character, which took seconds to minutes; it now takes milliseconds,
 * so the limit leaves room for a busy machine.
 */

const N = 58_000;
const LIMIT_MS = 1500;
const BS = String.fromCharCode(92);
const spaces = "a" + " ".repeat(N) + "b";
const rtf = (body: string, head = ""): Uint8Array => ascii(`{${BS}rtf1${BS}ansi ${head}${body}${BS}par}`);
const type = "application/vnd.oasis.opendocument.text";
const meta = (title: string): string =>
  `<office:document-meta xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:dc="http://purl.org/dc/elements/1.1/"><office:meta><dc:title>${title}</dc:title></office:meta></office:document-meta>`;
const content =
  `<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">` +
  `<office:body><office:text><text:p>x</text:p></office:text></office:body></office:document-content>`;

function within<T>(work: () => T): T {
  const start = performance.now();
  const result = work();
  expect(performance.now() - start).toBeLessThan(LIMIT_MS);
  return result;
}

describe("a long run in a file is read in the time its length takes", () => {
  const files: [string, () => Uint8Array, string][] = [
    [
      "a .docx header",
      () =>
        docx(
          words("x") + `<w:sectPr><w:headerReference w:type="default" r:id="h"/></w:sectPr>`,
          { "word/header1.xml": `<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${words("x")}${words(spaces)}</w:hdr>` },
          [["h", "header", "header1.xml"]],
        ),
      "x",
    ],
    ["an .odt title", () => zip({ mimetype: type, "content.xml": content, "meta.xml": meta(spaces) }), spaces],
    ["an .rtf paragraph", () => rtf(spaces), spaces],
    ["an .rtf title", () => rtf("x", `{${BS}info{${BS}title ${spaces}}}`), spaces],
    ["an .rtf style name of semicolons", () => rtf(`${BS}s1 x`, `{${BS}stylesheet{${BS}s1 a${";".repeat(N)}b;}}`), "x"],
    ["an .rtf style name of spaces", () => rtf(`${BS}s1 x`, `{${BS}stylesheet{${BS}s1 ${spaces};}}`), "x"],
    ["a .doc paragraph", () => cfb(word(ascii(spaces + "\r"))), spaces],
  ];

  it.each(files)("%s", (_name, bytes, kept) => {
    const file = bytes();
    const doc = within(() => Agent.read(file));
    expect(JSON.stringify(doc).includes(kept)).toBe(true);
    expect(Agent.validate(doc)).toEqual([]);
  });

  it("an .odt paragraph whose spaces are kept", () => {
    const file = odt(`<text:p>a${`<text:s text:c="1000"/>`.repeat(N / 1000)}b</text:p>`);
    const doc = within(() => Agent.read(file));
    expect(doc.blocks[0]).toEqual({ type: "paragraph", runs: [{ text: spaces }] });
  });
});

describe("a long run is written in the time its length takes", () => {
  it("in the value a field shows", () => {
    const doc = { blocks: [{ type: "paragraph", runs: [{ text: spaces, field: "{page}" }] }] };
    expect(within(() => Agent.toBytes(doc as never)).length).toBeGreaterThan(0);
  });

  it("in a heading a table of contents lists", () => {
    const doc = { blocks: [{ type: "toc" }, { type: "heading", level: 1, runs: [{ text: spaces }] }] };
    expect(within(() => Agent.toBytes(doc as never)).length).toBeGreaterThan(0);
  });
});

describe("a long run in markdown is read in the time its length takes", () => {
  it.each([
    ["spaces in a table's second line", `|a|\n|---${" ".repeat(N)}x`],
    ["open brackets", "[".repeat(N)],
    ["open images", "![".repeat(N / 2)],
  ])("%s", (_name, markdown) => {
    within(() => fromMarkdown(markdown));
  });

  it("quotes in quotes, which end at half the depth a document may nest", () => {
    const doc = within(() => fromMarkdown(">".repeat(N) + " deep"));
    expect(Agent.validate(doc)).toEqual([]);
    expect(JSON.stringify(doc)).toContain(`"text":"deep"`);
    expect(Agent.read(Agent.toBytes(doc)).blocks.length).toBeGreaterThan(0);
  });
});

describe("a link around another field", () => {
  it("is the one the inner field's text has", () => {
    const text = "\x13HYPERLINK \"https://a.example/\" \x14one \x13PAGE\x142\x15 three\x15 four\r";
    expect(Agent.read(cfb(word(ascii(text)))).blocks[0]).toEqual({
      type: "paragraph",
      runs: [{ text: "one 2 three", link: "https://a.example/" }, { text: " four" }],
    });
  });
});

describe("a document is read in the time its length takes, whatever its styles are", () => {
  const each = (n: number, f: (i: number) => string): string => Array.from({ length: n }, (_, i) => f(i)).join("");
  const styled = (styles: string, body: string): Uint8Array =>
    docx(body, { "word/styles.xml": `<?xml version="1.0" encoding="UTF-8"?><w:styles ${NS}>${styles}</w:styles>` });
  /** Table styles, each based on the one before, and a table in each; `part` names what a style sets. */
  const tables = (n: number, part: (i: number) => string, first = ""): Uint8Array =>
    styled(
      each(n, (i) => `<w:style w:type="table" w:styleId="S${i}"><w:basedOn w:val="${i > 0 ? `S${i - 1}` : first}"/><w:tblStylePr w:type="${part(i)}"><w:rPr><w:b/></w:rPr></w:tblStylePr></w:style>`),
      each(n, (i) => `<w:tbl><w:tblPr><w:tblStyle w:val="S${i}"/></w:tblPr><w:tr><w:tc>${words("x")}</w:tc></w:tr></w:tbl>`),
    );
  const files: [string, () => Uint8Array][] = [
    ["table styles on table styles", () => tables(3000, () => "firstRow")],
    ["a part of the table each", () => tables(2500, (i) => `part${i}`)],
    ["table styles in a loop", () => tables(1500, () => "firstRow", "S1499")],
    [
      "one long colour",
      () =>
        styled(
          `<w:style w:type="paragraph" w:styleId="S"><w:pPr><w:pBdr><w:top w:val="single" w:color="${"k".repeat(800_000)}"/></w:pBdr></w:pPr></w:style>`,
          `<w:p><w:pPr><w:pStyle w:val="S"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>`.repeat(5000),
        ),
    ],
  ];

  it.each(files)("%s", (_name, bytes) => {
    const file = bytes();
    // Large parser controls opt into a larger trusted style budget.
    const doc = within(() => Agent.read(file, { maxStyles: 100000 }));
    expect(doc.blocks.length).toBeGreaterThan(0);
    expect(Agent.validate(doc)).toEqual([]);
  });
});
