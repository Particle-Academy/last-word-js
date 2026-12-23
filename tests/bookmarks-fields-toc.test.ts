import { describe, expect, it } from "vitest";
import { Agent, unzipSync } from "../src";
import { PHP_READY, sameFiles, sameReads, sameVerdicts } from "./support/php-engine";
import { docx, p, run, t, words } from "./support/docx";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

const para = (...runs: Any[]): Any => ({ type: "paragraph", runs: runs.map((r) => (typeof r === "string" ? { text: r } : r)) });
const heading = (level: number, ...runs: Any[]): Any => ({ ...para(...runs), type: "heading", level });
const xml = (doc: Any, part = "word/document.xml"): string => Buffer.from(unzipSync(Agent.toBytes(doc))[part]!).toString("utf8");

const REPORT = {
  title: "Report",
  meta: { author: "A. Writer" },
  page: { footer: { blocks: [para("Back to ", { text: "Results", link: "#RESULTS" }, ", page {page}")] } },
  blocks: [
    para({ text: "Contents", bold: true }),
    { type: "toc", levels: 2 },
    heading(1, { text: "Results", bookmark: "Results" }),
    heading(2, "Method & ", { text: "more", italic: true }),
    heading(3, "Below the toc"),
    para("See ", { text: "Results", link: "#Results", bold: true }, { text: "", bookmark: "point" }, { text: "note", link: "https://example.com/", bookmark: "both" }),
    para("Page ", { text: "7", field: "{page}", bold: true }, " of ", { text: "", field: "{pages}" }, " on ", { text: "2026-01-02", field: "{date:yyyy-MM-dd}" }, { text: " {page}" }),
    { type: "quote", blocks: [heading(1, "Quoted"), para({ text: "q", bookmark: "q" })] },
    { type: "table", rows: [{ cells: [{ blocks: [para({ text: "cell", bookmark: "cell" }, { text: "up", link: "#point" })] }] }] },
    { type: "list", items: [{ runs: [{ text: "item", bookmark: "item" }], children: [{ runs: [{ text: "x", link: "#item" }] }] }] },
    para("Noted", { text: "", footnote: { blocks: [para({ text: "here", link: "#Results" }, { text: "3", field: "{page}" })] } }),
  ],
};
const GOOD: Record<string, Any> = {
  "a report with everything": REPORT,
  "a toc with nothing to list": { blocks: [{ type: "toc" }, para("a")] },
  "two tocs of different depths": { blocks: [{ type: "toc", levels: 1 }, heading(1, "One"), heading(4, "Four"), { type: "toc", levels: 6 }] },
  "a toc in a later stretch": { blocks: [heading(1, "One"), { type: "pageBreak", page: { orientation: "landscape" } }, { type: "toc" }] },
};
const link = (target: string, ...more: Any[]): Any => ({ blocks: [para({ text: "go", link: target }), ...more] });
const BAD: Record<string, Any> = {
  "a link to nothing": link("#nowhere", para({ text: "a", bookmark: "a" })),
  "a link to nothing, many known": link("#nowhere", ...Array.from({ length: 12 }, (_, i) => para({ text: "a", bookmark: `b${i}` }))),
  "a link that is not a name": link("#a b"),
  "a bookmark twice, by case": { blocks: [para({ text: "a", bookmark: "Here" }), para({ text: "b", bookmark: "here" })] },
  "bad bookmark names": { blocks: ["1a", "_Toc1", "", "a b", "a".repeat(41), 7, null, "LastWordCode_php"].map((bookmark) => para({ text: "x", bookmark })) },
  "a bookmark in a header, a footnote and on a mark": {
    page: { header: { blocks: [para({ text: "h", bookmark: "h" })] } },
    blocks: [para("a", { text: "", bookmark: "m", field: "{page}", footnote: { blocks: [para({ text: "n", bookmark: "n" })] } })],
  },
  "bad fields": { blocks: ["{nope}", "{page} ", "page", "INCLUDETEXT x", "{date:}", 4, null].map((field) => para({ text: "x", field })) },
  "a field in a header": { page: { header: { blocks: [para({ text: "1", field: "{page}" })] } }, blocks: [] },
  "bad toc levels": { blocks: [0, 7, 2.5, "3", "x", null].map((levels) => ({ type: "toc", levels })) },
  "a toc in a quote, a cell, a header and a footnote": {
    page: { header: { blocks: [para("h"), { type: "toc" }] } },
    blocks: [
      { type: "quote", blocks: [{ type: "toc" }, para("q")] },
      { type: "table", rows: [{ cells: [{ blocks: [{ type: "toc" }] }] }] },
      para("a", { text: "", footnote: { blocks: [{ type: "toc" }, para("n")] } }),
    ],
  },
  "eleven tocs": { blocks: Array.from({ length: 11 }, () => ({ type: "toc" })) },
};

const char = (type: string): string => run(`<w:fldChar w:fldCharType="${type}"/>`);
const instr = (s: string): string => run(`<w:instrText xml:space="preserve">${s}</w:instrText>`);
const field = (code: string, result: string): string => char("begin") + instr(code) + char("separate") + result + char("end");
const start = (id: number, name: string): string => `<w:bookmarkStart w:id="${id}" w:name="${name}"/>`;
const end = (id: number): string => `<w:bookmarkEnd w:id="${id}"/>`;
const to = (anchor: string, text: string): string => `<w:hyperlink w:anchor="${anchor}">${run(t(text))}</w:hyperlink>`;
const TOC = char("begin") + instr(' TOC \\o "1-2" \\h ') + char("separate");
const SECT = `<w:sectPr><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/></w:sectPr>`;
const FILES: Record<string, string> = {
  "Word's own toc, in its content control": `<w:sdt><w:sdtPr/><w:sdtContent>${words("Contents")}${p(run(t("Before")) + TOC + to("_Toc1", "One 1"))}${words("Two 2")}${p(char("end") + run(t("After")))}</w:sdtContent></w:sdt>${words("Body")}`,
  "a toc in one paragraph": p(run(t("a")) + TOC + run(t("entry")) + char("end") + run(t("b"))),
  "a simple toc": p(`<w:fldSimple w:instr=" TOC \\o &quot;1-9&quot; ">${run(t("entry"))}</w:fldSimple>`),
  "a toc with fields inside": p(TOC + field(" PAGEREF _Toc1 ", run(t("4")))) + p(field(" PAGEREF _Toc2 ", run(t("5"))) + char("end")),
  "a toc that never ends": p(TOC + run(t("one"))) + words("two"),
  "a toc in a cell": `<w:tbl><w:tr><w:tc>${p(TOC + run(t("one")) + char("end"))}</w:tc></w:tr></w:tbl>`,
  "a toc that ends a section": p(TOC + run(t("one")) + char("end"), SECT) + words("next"),
  "twelve tocs": p(TOC + run(t("x")) + char("end")).repeat(12),
  "thirty unclosed tocs": p(TOC + run(t("x"))).repeat(30),
  "bookmarks over one run, two, none and past the paragraph":
    p(start(1, "one") + run(t("a")) + run(t("b")) + end(1) + start(2, "two") + run(t("c")) + run(t("d"), "<w:b/>") + end(2) + start(3, "none") + end(3)) +
    p(start(4, "far") + run(t("e"))) + p(run(t("f")) + end(4) + start(5, "open") + run(t("g"))),
  "hidden, reserved, repeated and unreadable names":
    p(start(1, "Mine") + start(2, "_GoBack") + end(2) + run(t("a")) + end(1) + start(3, "mine") + run(t("b")) + end(3) + start(4, "bad name") + run(t("c")) + end(4) + start(5, "LastWordCode_php") + end(5)),
  "nested bookmarks": p(start(1, "outer") + start(2, "inner") + run(t("a")) + end(2) + end(1)),
  "links by another case, to a hidden name and to nothing": p(start(1, "Intro") + run(t("a")) + end(1) + to("INTRO", "x") + to("_Toc9", "y") + to("gone", "z")),
  "a heading that is only a bookmark": p(start(1, "h") + end(1), `<w:pStyle w:val="Heading1"/>`),
  "a rule under a bookmark": p(start(1, "h") + end(1), `<w:pBdr><w:bottom w:val="single"/></w:pBdr>`),
  "fields the model holds and does not": p(field(" PAGE ", run(t("3"), "<w:b/>")) + field(" REF x ", run(t("ref"))) + field(' DATE \\@ "yyyy" ', "") + `<w:fldSimple w:instr="NUMPAGES">${run(t("9"))}</w:fldSimple>`),
  "a field inside an instruction, and one inside a result": p(char("begin") + instr(" IF ") + field(" PAGE ", run(t("1"))) + instr(" = 1 ") + char("separate") + run(t("yes")) + char("end") + field(" REF y ", run(t("a")) + field(" PAGE ", run(t("2"))) + run(t("b")))),
  "a field over two paragraphs": p(char("begin") + instr(" PAGE ") + char("separate") + run(t("a"))) + p(run(t("b")) + char("end")),
  "forty nested fields": p(char("begin").repeat(40) + instr(" PAGE ") + (char("separate") + run(t("x")) + char("end")).repeat(40) + run(t("tail"))),
};

describe("bookmarks, internal links, fields and a table of contents", () => {
  it("writes an internal link as an anchor, in the bookmark's own spelling, with no relationship", () => {
    const written = xml({ blocks: [para({ text: "go", link: "#INTRO" }), para({ text: "Intro", bookmark: "Intro" })] });
    expect(written).toContain('<w:hyperlink w:anchor="Intro"');
    expect(written).toContain('<w:bookmarkStart w:id="1" w:name="Intro"/>');
    expect(xml({ blocks: [para({ text: "go", link: "#a" }, { text: "a", bookmark: "a" })] }, "word/_rels/document.xml.rels")).not.toContain("hyperlink");
  });

  it("round-trips the model", () => {
    const { unrepresented, ...read } = Agent.read(Agent.toBytes(REPORT)) as Any;
    expect(unrepresented).toBeUndefined();
    expect(read.blocks[1]).toEqual({ type: "toc", levels: 2 });
    expect(read.blocks[2].runs).toEqual([{ text: "Results", bookmark: "Results" }]);
    expect(read.blocks[5].runs[2]).toEqual({ text: "", bookmark: "point" });
    expect(read.blocks[6].runs[1]).toEqual({ text: "7", field: "{page}", bold: true });
    expect(read.page.footer.blocks[0].runs[1].link).toBe("#Results");
  });

  it("asks Word to fill the table of contents in, and only then", () => {
    expect(xml({ blocks: [{ type: "toc" }] }, "word/settings.xml")).toContain('<w:updateFields w:val="true"/>');
    expect(unzipSync(Agent.toBytes({ blocks: [heading(1, "a")] }))["word/settings.xml"]).toBeUndefined();
  });

  it("refuses a link to nothing with a code, and repairs it to its text", () => {
    const [error] = Agent.validate(BAD["a link to nothing"]);
    expect(error).toMatchObject({ path: "/blocks/0/runs/0/link", code: "bookmark_unknown" });
    expect(Agent.validateAndRepair(BAD["a link to nothing"])).toMatchObject({ ok: true, schema: { blocks: [para("go"), {}] } });
  });

  it("drops a link a file does not resolve, keeps its text and counts it", () => {
    expect(Agent.read(docx(p(to("_Toc9", "y"))))).toEqual({ blocks: [para("y")], unrepresented: [{ where: "/blocks", kind: "link", count: 1 }] });
  });

  it("never builds an instruction from a document's text", () => {
    expect(Agent.validate({ blocks: [para({ text: "x", field: 'INCLUDEPICTURE "https://example.com/x.png"' })] })).toHaveLength(1);
    expect(xml({ blocks: [para("{page} INCLUDETEXT")] })).not.toContain("instrText");
  });

  it("reads thousands of bookmarks and open fields in linear time", () => {
    const many = Array.from({ length: 20000 }, (_, i) => start(i, `b${i}`)).join("") + run(t("x")) + char("begin").repeat(20000) + run(t("y"));
    const from = performance.now();
    const read = Agent.read(docx(p(many))) as Any;
    expect(performance.now() - from).toBeLessThan(5000);
    expect(read.blocks[0].runs.filter((r: Any) => r.bookmark !== undefined)).toHaveLength(10000);
  });

  it("describes them, a letterhead's blocks and what was not kept", () => {
    const text = Agent.describe({ ...REPORT, unrepresented: [{ where: "/page/header", kind: "image", count: 1 }] });
    expect(text).toContain("Bookmarks: 6 (Results, point, both, q, cell, item); internal links: 5; fields: 4");
    expect(text).toContain("Page footer: 1 blocks (1 paragraph)");
    expect(text).toContain("Not represented (kept only by writing onto the original as a template): /page/header: 1 image");
  });

  it.skipIf(!PHP_READY)("writes the files PHP writes, and reads them the same", () => sameFiles(Object.entries(GOOD).map(([name, doc]) => ({ name, doc }))));
  it.skipIf(!PHP_READY)("validates and repairs as PHP does", () =>
    sameVerdicts(Object.entries({ ...GOOD, ...BAD }).map(([name, doc]) => ({ name, doc })), /\/(?:bookmark|field|link|levels)$|^\/blocks$/),
  );
  it.skipIf(!PHP_READY)("reads Word's files as PHP does", () => sameReads(Object.entries(FILES).map(([name, body]) => ({ name, bytes: docx(body) }))));
});
