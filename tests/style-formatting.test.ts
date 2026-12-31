import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { Agent } from "../src";
import { NS, docx, p, run, t } from "./support/docx";

/**
 * A document's look comes from its styles as much as from its paragraphs. `read()` resolves
 * them, says what differs from what this package writes unasked, and reports what the model
 * cannot hold. The fixture is shared with the PHP and Python packages, byte for byte; each
 * pins its sha256. One answer is this package's own: a title typed in the text stays a
 * paragraph here, where the others make it the document's `title`.
 */

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

const SF_SHA256 = "3de11b1f84428d6b8caf3b7b496e46985a3244631a72efe1b5329e079c6e61f4";

const source = readFileSync(new URL("../test/fixtures/style-formatting.json", import.meta.url), "utf8").replaceAll("\r\n", "\n");
const cases: Any[] = JSON.parse(source).cases;
const own: Record<string, Any> = {
  "a title that stands on the page only": {
    styles: { title: { spaceAfter: 8 } },
    blocks: [
      { type: "paragraph", align: "center", runs: [{ text: "Plan", size: 28 }] },
      { type: "paragraph", align: "center", runs: [{ text: "A second one", size: 28 }] },
      { type: "paragraph", runs: [{ text: "x" }] },
    ],
  },
};
const XML = `<?xml version="1.0" encoding="UTF-8"?>`;

function bytesOf(one: Any): Uint8Array {
  const parts: Record<string, string> = { "word/styles.xml": `${XML}<w:styles ${NS}>${one.styles}</w:styles>` };
  const rels: [string, string, string, boolean?][] = [["rIdL", "hyperlink", "https://example.com/", true]];
  if (one.numbering !== undefined) parts["word/numbering.xml"] = `${XML}<w:numbering ${NS}>${one.numbering}</w:numbering>`;
  if (one.theme !== undefined) {
    parts["word/theme/theme1.xml"] = XML + one.theme;
    rels.push(["rIdT", "theme", "theme/theme1.xml"]);
  }
  if (one.header !== undefined) {
    parts["word/header1.xml"] = `${XML}<w:hdr ${NS}>${one.header}</w:hdr>`;
    rels.push(["rIdH", "header", "header1.xml"]);
  }
  const band = one.header !== undefined ? `<w:headerReference w:type="default" r:id="rIdH"/>` : "";
  return docx(`${one.body}<w:sectPr>${band}</w:sectPr>`, parts, rels);
}

const paragraph = (styles: string): Uint8Array =>
  bytesOf({ styles, body: `<w:p><w:pPr><w:pStyle w:val="S1"/></w:pPr>${run(t("x"))}</w:p>`.repeat(2000) });

describe("formatting that comes from styles", () => {
  it("shares its cases with the other packages", () => {
    expect(createHash("sha256").update(source).digest("hex")).toBe(SF_SHA256);
  });

  it.each(cases.map((one) => [one.name, one]))("reads what a document is set in: %s", (_name, one) => {
    const read = Agent.read(bytesOf(one));
    expect(read).toEqual(own[one.name] ?? one.read);
    expect(Agent.validate(read)).toEqual([]);
  });

  it.each(cases.map((one) => [one.name, one]))("writes it so that it reads the same again: %s", (_name, one) => {
    const { unrepresented: _lost, ...read } = Agent.read(bytesOf(one)) as Any;
    const bytes = Agent.toBytes(read);
    const { unrepresented: _none, ...again } = Agent.read(bytes) as Any;
    expect(again).toEqual(read);
    expect(Agent.toBytes(again)).toEqual(bytes);
  });

  it("keeps styled text through a tracked change, and gives it back when the change is rejected", () => {
    const styles = `<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:spacing w:before="200"/></w:pPr><w:rPr><w:color w:val="AA0000"/><w:sz w:val="50"/></w:rPr></w:style>`;
    const body = p(
      run(t("x"), `<w:b/><w:sz w:val="20"/><w:rPrChange w:id="2" w:author="A"><w:rPr/></w:rPrChange>`),
      `<w:pStyle w:val="Heading1"/><w:jc w:val="center"/><w:pPrChange w:id="1" w:author="A"><w:pPr><w:pStyle w:val="Heading1"/></w:pPr></w:pPrChange>`,
    );
    const read = Agent.read(bytesOf({ styles, body }), { preserveTrackedChanges: true });
    const block = read.blocks[0] as Any;
    expect(block.runs[0].revision.format.from).toEqual({ bold: false, color: "#AA0000" });
    expect(block.revision.format.from).toEqual({ keepNext: false });
    expect(read.styles?.heading1).toEqual({ size: 25, spaceBefore: 10, spaceAfter: 0, lineHeight: 1 });
    expect(Agent.validate(read)).toEqual([]);
  });

  it("honours false where the style says true", () => {
    const light = [{ text: "light", bold: false }];
    const doc: Any = {
      blocks: [
        { type: "heading", level: 1, keepNext: false, runs: light },
        { type: "quote", blocks: [{ type: "paragraph", runs: [{ text: "upright", italic: false }] }] },
        { type: "paragraph", runs: [{ text: "plain", underline: false, link: "https://example.com/" }] },
        { type: "table", rows: [{ header: true, cells: [{ blocks: [{ type: "paragraph", runs: light }] }] }] },
        {
          type: "list",
          items: [
            { runs: [{ text: "a" }], align: "center", spaceBefore: 6, keepNext: true, shading: "#EEEEEE" },
            { runs: [{ text: "b" }], spaceAfter: 0, indentLeft: 20, children: [{ runs: [{ text: "c" }], lineHeight: 1.5 }] },
          ],
        },
      ],
    };
    expect(Agent.validate(doc)).toEqual([]);
    expect(Agent.read(Agent.toBytes(doc)).blocks).toEqual(doc.blocks);
  });

  it("keeps a document that states nothing terse", () => {
    const runs = [{ text: "x" }];
    const doc: Any = {
      defaultFont: "Georgia",
      defaultSize: 12,
      blocks: [
        { type: "heading", level: 3, runs },
        { type: "paragraph", runs: [{ text: "a " }, { text: "b", code: true }, { text: "c", link: "https://example.com/" }] },
        { type: "list", items: [{ runs, children: [{ runs }] }, { runs }] },
        { type: "quote", blocks: [{ type: "paragraph", runs }, { type: "list", items: [{ runs }] }] },
        { type: "table", rows: [{ cells: [{ blocks: [{ type: "paragraph", runs }] }] }] },
        { type: "paragraph", runs: [{ text: "", footnote: { blocks: [{ type: "paragraph", runs }] } }] },
        { type: "paragraph", runs: [] },
        { type: "paragraph", runs },
      ],
    };
    expect(Agent.read(Agent.toBytes(doc))).toEqual(doc);
  });

  it("drops the empty paragraphs that only end something, whatever their style gives them", () => {
    const styles = `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:sz w:val="20"/></w:rPr></w:style>`;
    const table = `<w:tbl><w:tr><w:tc>${p(run(t("x")))}</w:tc></w:tr></w:tbl>`;
    const types = (body: string): string[] => Agent.read(bytesOf({ styles, body })).blocks.map((block) => block.type);
    expect(types(`${table}<w:p/>${table}`)).toEqual(["table", "table"]);
    expect(types(`${p(run(t("a")))}<w:p/>${p(run(t("b")))}`)).toEqual(["paragraph", "paragraph", "paragraph"]);
  });

  it.each([
    ["a chain of 20,000", () => Array.from({ length: 20000 }, (_, i) => `<w:style w:type="paragraph" w:styleId="S${i + 1}"><w:basedOn w:val="S${i + 2}"/><w:rPr><w:b/></w:rPr></w:style>`).join("")],
    ["a circle of 20,000", () => Array.from({ length: 20000 }, (_, i) => `<w:style w:type="paragraph" w:styleId="S${i + 1}"><w:basedOn w:val="S${((i + 1) % 20000) + 1}"/></w:style>`).join("")],
    ["a font name of 100,000 characters", () => `<w:style w:type="paragraph" w:styleId="S1"><w:rPr><w:rFonts w:ascii="${"f".repeat(100000)}"/></w:rPr></w:style>`],
    [
      "numbers past every end",
      () =>
        `<w:style w:type="paragraph" w:styleId="S1"><w:pPr><w:spacing w:before="1e300" w:after="-1e300" w:line="1e999" w:lineRule="exact"/><w:ind w:left="nan" w:hanging="1e18"/></w:pPr><w:rPr><w:sz w:val="1e300"/><w:spacing w:val="-1e300"/></w:rPr></w:style>`,
    ],
  ])("reads hostile styles in the time their length takes: %s", (_name, styles) => {
    const start = performance.now();
    // These deliberate controls exceed the default style budget.
    const read = Agent.read(paragraph(styles()), { maxStyles: 100000 });
    expect(performance.now() - start).toBeLessThan(10_000);
    expect(Agent.validate(read)).toEqual([]);
    expect(JSON.stringify(read).length).toBeLessThan(2_000_000);
  });
});
