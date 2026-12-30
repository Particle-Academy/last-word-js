import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { Agent, Styles, unzipSync } from "../src";
import { NS, docx } from "./support/docx";

/**
 * `styles`: a document's own sizes and spacing. The fixture is shared with last-word (PHP) and
 * last-word-py, byte for byte; each pins its sha256, so a default that moves in one fails in
 * all three. One thing is this package's own: the Title style, which nothing it writes is set
 * in, is in the file only when `styles` changes it.
 */

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

const DS_SHA256 = "d6e95f9373f309ed5bed3d4c1199e04b65c101b3c348050aca2db082bd125908";
const source = readFileSync(new URL("../test/fixtures/doc-styles.json", import.meta.url), "utf8").replaceAll("\r\n", "\n");
const fixture: Any = JSON.parse(source);

const sha = (bytes: Uint8Array | string): string => createHash("sha256").update(bytes).digest("hex");
const text = (bytes: Uint8Array | undefined): string => new TextDecoder().decode(bytes);
const named = (cases: Any[]): [string, Any][] => cases.map((one) => [one.name, one]);

/** Each style's own paragraph and run properties, by id. */
function definitions(xml: string): Record<string, string> {
  return Object.fromEntries(
    [...xml.matchAll(/<w:style [^>]*w:styleId="([^"]+)">(.*?)<\/w:style>/gs)].map((m) => [
      m[1]!,
      ["pPr", "rPr"].map((tag) => new RegExp(`<w:${tag}>.*?</w:${tag}>`, "s").exec(m[2]!)?.[0] ?? "").join(""),
    ]),
  );
}

/** The definitions a case names, without the Title this package leaves out while it is the default. */
function expected(one: Any): Record<string, string> {
  const { Title, ...rest } = one.definitions;
  return one.doc.styles?.title === undefined ? rest : { Title, ...rest };
}

const template = (): Uint8Array =>
  docx(`${fixture.template.body}<w:sectPr/>`, {
    "word/styles.xml": `<?xml version="1.0" encoding="UTF-8"?><w:styles ${NS}>${fixture.template.styles}</w:styles>`,
  });

describe("styles", () => {
  it("shares its cases with the other packages", () => {
    expect(sha(source)).toBe(DS_SHA256);
  });

  it("says what it writes with, and takes it back unchanged", () => {
    const { doc } = fixture.unchanged;
    expect(Agent.styles()).toEqual(fixture.defaults);
    expect(Styles.LIMITS).toEqual(fixture.limits);
    const full = { ...doc, styles: Agent.styles(doc) };
    expect(Agent.validate(full)).toEqual([]);
    expect(Agent.toBytes(full)).toEqual(Agent.toBytes(doc));
    expect(Agent.toBytes({ ...doc, styles: {} })).toEqual(Agent.toBytes(doc));
  });

  it("writes a document without styles as it did before there were any", () => {
    const { doc, parts } = fixture.unchanged;
    const written = unzipSync(Agent.toBytes(doc));
    expect(Object.fromEntries(Object.keys(parts.js).map((name) => [name, sha(written[name] ?? "")]))).toEqual(parts.js);
  });

  it("holds a size to what the file can", () => {
    const doc: Any = { defaultSize: 1e300, blocks: [{ type: "paragraph", spaceAfter: 1e300, lineHeight: 1e300, runs: [{ text: "x", size: 1e300 }] }] };
    const parts = unzipSync(Agent.toBytes(doc));
    const styles = text(parts["word/styles.xml"]);
    expect(Agent.validate(doc)).toEqual([]);
    expect(styles).toContain(`<w:sz w:val="2147483647"/><w:szCs w:val="2147483647"/></w:rPr></w:rPrDefault>`);
    expect(definitions(styles).Quote).not.toContain("w:sz");
    expect(text(parts["word/document.xml"])).toContain(`<w:sz w:val="2147483647"/>`);
    expect(text(parts["word/document.xml"])).toContain(`<w:spacing w:after="2147483647" w:line="2147483647" w:lineRule="auto"/>`);
  });

  it.each(named(fixture.cases))("writes them into the definitions, and reads them back: %s", (_name, one) => {
    const bytes = Agent.toBytes(one.doc);
    const parts = unzipSync(bytes);
    const bullets = /<w:abstractNum w:abstractNumId="0">.*?<\/w:abstractNum>/s.exec(text(parts["word/numbering.xml"]))![0];
    expect(Agent.styles(one.doc)).toEqual(one.effective);
    expect(definitions(text(parts["word/styles.xml"]))).toEqual(expected(one));
    expect(bullets.match(/<w:ind [^>]*>/g)).toEqual(one.listIndents);
    expect(Agent.validate(one.doc)).toEqual([]);
    expect(Agent.read(bytes)).toEqual(one.doc);
    expect(Agent.describe(one.doc).split("\n")).toContain(one.describe);
  });

  it("refuses what it does not know or Word does not take, and repairs it", () => {
    for (const { styles, at } of fixture.refused) {
      const doc: Any = { styles, blocks: [] };
      const paths = at.map((keys: string[]) => `/${["styles", ...keys].join("/")}`);
      const repaired = Agent.validateAndRepair(doc);
      expect(Agent.validate(doc).map((e) => e.path)).toEqual(paths);
      expect(repaired.errors.map((e) => e.path)).toEqual(paths);
      expect(Agent.validate(repaired.schema)).toEqual([]);
    }
    const wrong: Any = { styles: { quote: { lineHeight: 133, size: 9 }, nope: 1, constructor: {} }, blocks: [] };
    expect(Agent.validateAndRepair(wrong).schema.styles).toEqual({ quote: { size: 9 } });
    expect(Agent.validate({ styles: [], blocks: [] })).toEqual([]); // PHP's empty object
  });

  it.each(named(fixture.template.cases))("says them on the text when the template has its own: %s", (_name, one) => {
    const bytes = Agent.toBytes(one.doc, { template: template() });
    const parts = unzipSync(bytes);
    const body = text(parts["word/document.xml"]).split("<w:body>")[1]!.split("<w:sectPr")[0];
    const styles = text(parts["word/styles.xml"]);
    expect(body).toBe(one.body);
    expect(definitions(styles)).toEqual(expected(one));
    expect(styles).toContain(fixture.template.styles); // every byte of its own
    expect(Agent.validate(Agent.read(bytes))).toEqual([]);
  });

  it("is a property of the schema and of doc.set", () => {
    const doc: Any = { blocks: [{ type: "paragraph", runs: [{ text: "x" }] }] };
    const done = Agent.reduce(doc, [{ op: "doc.set", key: "styles", value: { list: { spaceAfter: 3 } } }]) as Any;
    const schema = (Agent.jsonSchema() as Any).properties.styles;
    expect(done.styles).toEqual({ list: { spaceAfter: 3 } });
    expect(Agent.diff(doc, done)).toHaveLength(1);
    expect(Object.keys(schema.properties)).toEqual(Styles.keys());
    expect(schema.additionalProperties).toBe(false);
  });
});
