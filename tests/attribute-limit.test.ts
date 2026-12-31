import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { Agent, ArchiveRefused, TemplateException, unzipSync } from "../src";
import { checkAttributes } from "../src/zip/tag-limit";
import { zipSync } from "../src/zip/zip-writer";

/**
 * How many attributes one XML element of a file may have. The cases are in
 * tests/fixtures/attribute-limit-cases.json, one file for the PHP, Node and Python
 * engines of Last Word and Dark Slide.
 */

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

const fixture: Any = JSON.parse(readFileSync(new URL("./fixtures/attribute-limit-cases.json", import.meta.url), "utf8"));
const encoder = new TextEncoder();
const decoder = new TextDecoder();

function part(c: Any, count: number): Uint8Array {
  const attributes = Array.from({ length: count }, (_, i) => c.attribute.replaceAll("#", String(i + 1))).join("");
  const xml: string = c.before + (c.open + attributes + c.close).repeat(c.elements) + c.after;
  if (c.encoding === "utf-8") return encoder.encode(xml);
  if (c.encoding === "latin-1") return new Uint8Array(Buffer.from(xml, "latin1"));
  const bytes = Buffer.from("\uFEFF" + xml, "utf16le");
  return new Uint8Array(c.encoding === "utf-16be" ? bytes.swap16() : bytes);
}

/** The file with `count` attributes on the first element of one part, its own included. */
function widen(file: Uint8Array, name: string, count: number): Uint8Array {
  return zipSync(Object.entries(unzipSync(file)).map(([path, data]) => {
    if (path !== name) return { name: path, data };
    const xml = decoder.decode(data);
    const tag = /<[A-Za-z][^>]*?(?=\/?>)/.exec(xml)!;
    const at = tag.index + tag[0].length;
    const more = Array.from({ length: count - (tag[0].split("=").length - 1) }, (_, i) => ` more${i}="1"`).join("");
    return { name: path, data: encoder.encode(xml.slice(0, at) + more + xml.slice(at)) };
  }));
}

function answer(work: () => unknown): Any {
  try {
    work();
  } catch (e) {
    if (e instanceof ArchiveRefused) return [e.reason, e.limit, e.max, e.actual];
    throw e;
  }
  return "ok";
}

const over = ["archive_limit", "maxAttributes", 256, 257];
const answers: Any = { ok: "ok", limit: over, encoding: ["archive_unsupported", null, null, null] };

describe("the attributes of one element", () => {
  for (const c of fixture.cases) {
    it(`are counted as they are written: ${c.name}`, () => {
      expect(answer(() => checkAttributes(part(c, 256), 256))).toEqual(answers[c.at256]);
      expect(answer(() => checkAttributes(part(c, 257), 256))).toEqual(answers[c.at257]);
      if (c.at257 === "limit") expect(answer(() => checkAttributes(part(c, 257), 257))).toBe("ok");
    });
  }

  it("say which limit, its value and what the file needs", () => {
    expect(() => checkAttributes(encoder.encode(`<a${' a="1"'.repeat(1500)}/>`), 1000)).toThrow(
      "Source archive refused: archive_limit (maxAttributes is 1,000; this file needs at least 1,500)",
    );
  });

  const long: Record<string, () => string> = {
    attributes: () => `<a${' a="1"'.repeat(1000000)}/>`,
    "tags in a comment": () => `<r><!--${`<a${' a="1"'.repeat(300)}/>`.repeat(3000)}--></r>`,
    "tags in CDATA sections": () => `<r>${`<![CDATA[<a${' a="1"'.repeat(300)}/>]]>`.repeat(3000)}</r>`,
    blanks: () => `<a${" ".repeat(5000000)}/>`,
    "a name": () => `<a ${"a".repeat(5000000)}/>`,
    "an open quote": () => `<a${' a="1"'.repeat(200)} a="${" ".repeat(5000000)}`,
    signs: () => "<".repeat(5000000),
  };
  for (const [name, xml] of Object.entries(long)) {
    it(`are counted in the time the part's length takes: ${name}`, () => {
      const bytes = encoder.encode(xml());
      const start = performance.now();
      answer(() => checkAttributes(bytes, 256));
      expect(performance.now() - start).toBeLessThan(3000);
    });
  }
});

const files: Record<string, Uint8Array> = {
  docx: Agent.toBytes(fixture.document),
  odt: new Uint8Array(readFileSync(new URL("../test/fixtures/formats/report.odt", import.meta.url))),
};

describe("a file with an element past the limit", () => {
  for (const kind of ["docx", "odt"]) {
    for (const name of fixture.parts[kind]) {
      it(`is refused, and read when told: ${kind} ${name}`, () => {
        const file = files[kind]!;
        const past = widen(file, name, 257);
        expect(Agent.read(widen(file, name, 256))).toEqual(Agent.read(file));
        expect(answer(() => Agent.read(past))).toEqual(over);
        expect(answer(() => Agent.fromBytes(past))).toEqual(over);
        expect(Agent.read(past, { maxAttributes: 257 })).toEqual(Agent.read(file));
      });
    }
  }

  for (const name of fixture.parts.docxTemplate) {
    it(`is no template, and one when told: ${name}`, () => {
      const doc: Any = { blocks: [{ type: "paragraph", runs: [{ text: "x" }] }] };
      const write = (count: number, options: Any = {}): Uint8Array =>
        Agent.toBytes(doc, { template: widen(files.docx!, name, count), templateParts: ["styles", "headers", "footers", "page"], ...options });
      expect(() => write(257)).toThrow(TemplateException);
      expect(() => write(257)).toThrow("The template is over the limit maxAttributes: it is 256, and this file needs at least 257.");
      expect(write(256)).toBeInstanceOf(Uint8Array);
      expect(write(257, { maxAttributes: 257 })).toBeInstanceOf(Uint8Array);
    });
  }

  for (const [kind, name] of [["docx", "[Content_Types].xml"], ["odt", "content.xml"], ["odt", "META-INF/manifest.xml"]] as const) {
    it(`is not converted, and is when told: ${kind} ${name}`, () => {
      const past = widen(files[kind]!, name, 257);
      expect(answer(() => Agent.convertTemplate(past))).toEqual(over);
      expect(answer(() => Agent.convertTemplate(widen(files[kind]!, name, 256)))).toBe("ok");
      expect(answer(() => Agent.convertTemplate(past, null, { maxAttributes: 257 }))).toBe("ok");
    });
  }
});

describe("the option maxAttributes", () => {
  for (const value of [0, -1, 1.5, "300", true, null]) {
    it(`refuses ${JSON.stringify(value)}`, () => {
      const message = "The option maxAttributes must be a whole number, 1 or more.";
      const options = { maxAttributes: value } as Any;
      expect(() => Agent.read(files.docx!, options)).toThrow(new TypeError(message));
      expect(() => Agent.convertTemplate(files.docx!, null, options)).toThrow(new TypeError(message));
      expect(() => Agent.toBytes({ blocks: [] } as Any, { template: files.docx!, ...options })).toThrow(new TypeError(message));
    });
  }
});
