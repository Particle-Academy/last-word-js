import { describe, expect, it } from "vitest";
import { Agent, unzipSync, zipSync } from "../src";
import { PHP_READY, sameFiles } from "./support/php-engine";

/** Each part holds one relationship for each different external link target, however many runs link to it. */

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

const LONG = `https://example.com/${"a".repeat(50000)}`;
const OTHERS = ["https://example.com/", "https://example.com", "https://EXAMPLE.com/", "https://example.com/?a=1&b=2", "__proto__", "constructor", `${LONG.slice(0, -1)}b`];

/** `n` runs of one paragraph that link to the targets in turn, no two alike side by side. */
const linked = (n: number, targets: string[]): Any => ({
  type: "paragraph",
  runs: Array.from({ length: n }, (_, i) => ({ text: `r${i}`, ...(i % 2 === 0 ? { bold: true } : {}), link: targets[Math.floor(i / 2) % targets.length] })),
});
const plain = { type: "paragraph", runs: [{ text: "x" }] };
const everywhere = (n: number, targets: string[]): Any => ({
  page: { header: { blocks: [linked(n, targets), plain] }, footer: { blocks: [linked(n, targets), plain] } },
  blocks: [linked(n, targets), { type: "paragraph", runs: [{ text: "note" }, { text: "", footnote: { blocks: [linked(n, targets)] } }, { text: "" , footnote: { blocks: [linked(n, targets)] } }] }],
});
const PARTS = ["document", "header1", "footer1", "footnotes"];

describe("a link target many runs share", () => {
  it("is one relationship in the body, a header, a footer and the footnotes, with the id of its first use", () => {
    const targets = [LONG, ...OTHERS];
    const doc = everywhere(64, targets);
    expect(Agent.validate(doc)).toEqual([]);
    const files = unzipSync(Agent.toBytes(doc));
    const text = (name: string): string => new TextDecoder().decode(files[name]!);
    for (const part of PARTS) {
      const links = [...text(`word/_rels/${part}.xml.rels`).matchAll(/<Relationship Id="(rId\d+)" Type="[^"]*\/hyperlink" Target="([^"]*)"/g)];
      expect(links.map((m) => m[2]!.split("&amp;").join("&")), part).toEqual(targets);
      const ids = [...text(`word/${part}.xml`).matchAll(/<w:hyperlink r:id="(rId\d+)"/g)].map((m) => m[1]);
      expect(ids, part).toHaveLength(part === "footnotes" ? 128 : 64);
      expect([...new Set(ids)], part).toEqual(links.map((m) => m[1]));
      const numbers = links.map((m) => Number(m[1]!.slice(3)));
      expect(numbers, part).toEqual([...numbers].sort((a, b) => a - b));
    }
    // Read back, every run has the target it had.
    const read = Agent.read(Agent.toBytes(doc)) as Any;
    const of = (block: Any): string[] => block.runs.map((r: Any) => r.link);
    const want = of(linked(64, targets));
    for (const block of [read.blocks[0], read.page.header.blocks[0], read.page.footer.blocks[0], read.blocks[1].runs[1].footnote.blocks[0]]) expect(of(block).every((link, i) => link === want[i])).toBe(true);
  });

  it.skipIf(!PHP_READY)("is written as PHP writes it", () => sameFiles([{ name: "links", doc: everywhere(64, [LONG, ...OTHERS]) }]));

  it("is charged for each run that has it when a footnote is shown again, and no text is built of them all", { timeout: 60000 }, () => {
    /** A document that marks its one footnote twice. */
    const twice = (note: Any): Uint8Array => {
      const files = unzipSync(Agent.toBytes({ blocks: [{ type: "paragraph", runs: [{ text: "a" }, { text: "", footnote: { blocks: [note] } }] }] }));
      const body = new TextDecoder().decode(files["word/document.xml"]!);
      const id = /<w:footnoteReference w:id="\d+"\/>/.exec(body)![0];
      files["word/document.xml"] = new TextEncoder().encode(body.replace(id, id + id));
      return zipSync(Object.entries(files).map(([name, data]) => ({ name, data })));
    };
    const notes = (doc: Any): number => doc.blocks[0].runs.filter((r: Any) => r.footnote).length;

    // To the byte: quotes and letters of more than one byte count as they are in JSON.
    const target = `https://example.com/"\u00e9\u4e2d${"a".repeat(20000)}`;
    const note = linked(30, [target, target.slice(0, 300), LONG]);
    const cost = Buffer.byteLength(JSON.stringify([note]));
    expect(notes(Agent.read(twice(note), { maxRepeatedBytes: cost }))).toBe(2);
    expect(notes(Agent.read(twice(note), { maxRepeatedBytes: cost - 1 }))).toBe(1);

    // 1,200 MB as JSON, and 100 KB in the file.
    const doc = Agent.read(twice(linked(12000, [LONG + LONG]))) as Any;
    expect(notes(doc)).toBe(1);
    expect(doc.unrepresented).toEqual([{ where: "/blocks", kind: "layout-not-preserved", count: 1 }]);
  });

  it("does not make headers too long to compare, or to charge for", { timeout: 60000 }, () => {
    // As text, the links of one header here are over 1,000 MB, and of the file 100 KB.
    const target = LONG + LONG;
    const break_ = (header: Any): Any => ({ type: "pageBreak", page: { header: { blocks: [header, plain] } } });
    const first = linked(12000, [target]);
    const other = linked(12000, [target.slice(0, -1) + "b"]);
    const bytes = Agent.toBytes({ page: { header: { blocks: [first, plain] } }, blocks: [plain, break_(other), plain, break_(first), plain] });
    const doc = Agent.read(bytes) as Any;
    expect(doc.page.header.blocks[0].runs[0].link === target).toBe(true);
    const heads = doc.blocks.filter((b: Any) => b.type === "pageBreak").map((b: Any) => b.page?.header?.blocks[0].runs[0].link.at(-1));
    expect(heads[0]).toBe("b"); // unlike the first only in the last letter of its target
    expect(Agent.validate(doc)).toEqual([]);
  });
});
