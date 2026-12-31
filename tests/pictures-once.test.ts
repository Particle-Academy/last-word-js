import { describe, expect, it, vi } from "vitest";
import { Agent, NamedImages, unzipSync } from "../src";
import { ByText } from "../src/helpers/by-text";
import { NS, docx, p, run, words } from "./support/docx";

/** What a document costs grows with the pictures it holds, not with how often it shows them, however alike they are. */

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

const PNG = Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==", "base64");
/** A PNG of a size, unlike another only in its last byte. */
const png = (size: number, last = 0): Uint8Array => {
  const bytes = new Uint8Array(size);
  bytes.set(PNG);
  bytes[size - 1] = last;
  return bytes;
};
const url = (bytes: Uint8Array, type = "png"): string => `data:image/${type};base64,${Buffer.from(bytes).toString("base64")}`;
const image = (src: string): Any => ({ type: "image", src, widthPx: 10, heightPx: 10 });
const MB = 1000000;

function seconds(work: () => void): number {
  const from = performance.now();
  work();
  return (performance.now() - from) / 1000;
}

/** Megabytes of heap that what `make` returns keeps. */
function held(make: () => unknown): number {
  const from = process.memoryUsage().heapUsed + process.memoryUsage().external;
  const kept = make();
  const now = process.memoryUsage().heapUsed + process.memoryUsage().external;
  expect(kept).toBeDefined();
  return (now - from) / MB;
}

describe("pictures alike but for a byte", () => {
  // Far above what each takes here, so a busy machine passes, and far below what comparing them at each use takes.
  const LIMIT = 8;
  const [PICTURES, HEADERS] = [20, 500];

  it("are told apart once: 500 headers that each show all 20", { timeout: 120000 }, () => {
    const parts: Record<string, string | Uint8Array> = {};
    const ids = Array.from({ length: PICTURES }, (_, i) => i);
    for (const i of ids) parts[`word/media/${i}.png`] = png(MB, i + 1);
    const rels = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${ids.map((i) => `<Relationship Id="m${i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/${i}.png"/>`).join("")}</Relationships>`;
    const shown = ids.map((i) => run(`<w:drawing><wp:inline><wp:extent cx="95250" cy="95250"/><a:graphic><a:graphicData uri="x"><a:blip r:embed="m${i}"/></a:graphicData></a:graphic></wp:inline></w:drawing>`)).join("");
    const heads: [string, string, string][] = [];
    let body = "";
    for (let h = 0; h < HEADERS; h++) {
      parts[`word/h${h}.xml`] = `<w:hdr ${NS}>${p(shown)}${words(`head ${h}`)}</w:hdr>`;
      parts[`word/_rels/h${h}.xml.rels`] = rels;
      heads.push([`h${h}`, "header", `h${h}.xml`]);
      body += p(run("<w:t>s</w:t>"), `<w:sectPr><w:headerReference w:type="default" r:id="h${h}"/></w:sectPr>`);
    }
    const file = docx(`${body}<w:sectPr/>`, parts, heads);

    // Repeated picture metadata exceeds the default aggregate attribute budget.
    let doc: Any;
    expect(seconds(() => (doc = Agent.read(file, { maxTotalAttributes: 500000 }))), "read").toBeLessThan(LIMIT);
    expect(seconds(() => expect(Agent.validate(doc)).toEqual([])), "validate").toBeLessThan(LIMIT);
    let written = new Uint8Array();
    expect(seconds(() => (written = Agent.toBytes(doc))), "write").toBeLessThan(LIMIT);
    expect(written.length).toBeLessThan(PICTURES * MB * 1.5);

    // Each is still itself, from the file and after writing.
    const last = doc.blocks.filter((b: Any) => b.page?.header).at(-1).page.header.blocks;
    ids.forEach((i) => expect(last[i].src === url(png(MB, i + 1)), `picture ${i}`).toBe(true));
    const again = Agent.read(written, { maxTotalAttributes: 500000 }) as Any;
    expect(new Set(again.page.header.blocks.slice(0, PICTURES).map((b: Any) => b.src)).size).toBe(PICTURES);
  });

  it("are measured once: a JPEG of 4 MB with no size in it, shown 2,000 times", { timeout: 120000 }, () => {
    const jpeg = new Uint8Array(4 * MB).fill(0xff);
    jpeg[1] = 0xd8;
    const src = url(jpeg, "jpeg");
    const doc = { blocks: Array.from({ length: 2000 }, () => image(src)) };
    expect(seconds(() => Agent.toBytes(doc))).toBeLessThan(LIMIT);
  });
});

describe("many drawings of one picture", () => {
  it("are numbered as they come, in the body, a header and a footnote", { timeout: 120000 }, () => {
    const small = image(url(PNG));
    const drawn = (n: number): Any[] => Array.from({ length: n }, () => small);
    const doc = { page: { header: { blocks: drawn(10000) } }, blocks: [...drawn(40000), { type: "paragraph", runs: [{ text: "x" }, { text: "", footnote: { blocks: drawn(10000) } }] }] };
    let files: Record<string, Uint8Array> = {};
    expect(seconds(() => (files = unzipSync(Agent.toBytes(doc))))).toBeLessThan(8);
    for (const [part, n, first] of [["document", 40000, 3], ["header1", 10000, 1], ["footnotes", 10000, 1]] as const) {
      const ids = [...new TextDecoder().decode(files[`word/_rels/${part}.xml.rels`]!).matchAll(/ Id="rId(\d+)" Type="[^"]*\/image"/g)].map((m) => Number(m[1]));
      expect(ids.length, part).toBe(n);
      expect(ids.every((id, i) => id === first + i), part).toBe(true);
    }
  });
});

describe("a picture shown 100 times is one string", () => {
  it("in a repaired document", () => {
    const src = url(png(4 * MB));
    const doc = { title: 5, blocks: Array.from({ length: 100 }, () => image(src)) };
    let out: Any;
    expect(held(() => (out = Agent.validateAndRepair(doc)))).toBeLessThan(150);
    expect([out.ok, out.schema.title, out.schema.blocks.length, out.schema.blocks[99].src === src]).toEqual([true, "5", 100, true]);
    expect(out.schema.blocks[0]).not.toBe(doc.blocks[0]);
    expect(doc.title).toBe(5);
  });

  it("when blocks name it", () => {
    const images = NamedImages.fromOptions({ images: { logo: png(4 * MB) } })!;
    const doc = { blocks: Array.from({ length: 100 }, () => ({ type: "image", src: "image:logo" })) };
    const encode = vi.spyOn(Buffer.prototype, "toString");
    let out: Any;
    let made = 0;
    try {
      out = images.resolve(doc);
      made = encode.mock.calls.length;
    } finally {
      encode.mockRestore();
    }
    expect(made).toBe(1);
    expect(out.blocks[99].src === url(png(4 * MB))).toBe(true);
  });
});

describe("ByText", () => {
  it("never takes one text for another, wherever they differ", () => {
    const base = "a".repeat(20000);
    const at = (i: number, c: string): string => base.slice(0, i) + c + base.slice(i + 1);
    const texts = [base, at(0, "b"), at(19999, "b"), at(19999, "c"), at(2500, "b"), at(2500, "c"), at(19999, "b").replace("a", "b"), base + "a", base.slice(1), "", "a", "b", at(19998, "\u4e2d"), at(16383, "b"), at(16384, "b"), base.slice(0, 16383), base.slice(0, 16384), at(9, "b").slice(0, 16383), at(9, "b").slice(0, 16384)];
    const map = new ByText<number>();
    texts.forEach((text, i) => {
      expect(map.get(text), `${i} before`).toBeUndefined();
      map.add(text, i);
      // An equal string built again is the same key.
      texts.forEach((other, k) => expect(map.get(Buffer.from(other).toString()), `${k} with ${i}`).toBe(k <= i ? k : undefined));
    });
    expect(map.size).toBe(texts.length);
    for (let i = 1; i < 19998; i += 97) expect(map.get(at(i, "z"))).toBeUndefined();
  });
});
