import { describe, expect, it, vi } from "vitest";
import { Agent, DocxReader } from "../src";
import { unzipSync, zipSync } from "../src/zip";
import { NS, docx, p, run, t, words } from "./support/docx";

/** What a document may repeat, how deep it may nest, and that the reader, validation, repair and the writer agree about both. */

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

const PNG = Uint8Array.from(Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==", "base64"));
const url = (bytes: Uint8Array): string => `data:image/png;base64,${Buffer.from(bytes).toString("base64")}`;
/** A PNG of a size, one unlike another. */
const bigPng = (size: number, tint = 0): Uint8Array => {
  const bytes = new Uint8Array(size).fill(tint);
  bytes.set(PNG);
  return bytes;
};
const para = (text: string): Any => ({ type: "paragraph", runs: [{ text }] });
const RELS = (target: string): string => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="img" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${target}"/></Relationships>`;
const picture = run('<w:drawing><wp:inline><wp:extent cx="95250" cy="95250"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><a:blip r:embed="img"/></a:graphicData></a:graphic></wp:inline></w:drawing>');
const section = (inner: string, text = "s"): string => p(run(t(text)), `<w:sectPr>${inner}</w:sectPr>`);
const FIRST = '<w:headerReference w:type="first" r:id="h"/><w:titlePg/>';
const hdr = (inner: string): string => `<w:hdr ${NS}>${inner}</w:hdr>`;
const pages = (doc: Any): Any[] => [doc.page ?? {}, ...doc.blocks.filter((b: Any) => b.type === "pageBreak").map((b: Any) => b.page)];
const bytesOf = (value: unknown): number => Buffer.byteLength(JSON.stringify(value));

describe("repeats", () => {
  it("keep a letterhead: a vector-drawn first-page header of 432 KB in each of 100 sections", { timeout: 60000 }, () => {
    const points = Array.from({ length: 9700 }, (_, i) => `<a:lnTo><a:pt x="${100000 + i * 7}" y="${200000 + i * 3}"/></a:lnTo>`).join("");
    const logo = run(`<w:drawing><wp:inline><wp:extent cx="952500" cy="476250"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:spPr><a:custGeom><a:pathLst><a:path>${points}</a:path></a:pathLst></a:custGeom></wps:spPr></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing>`);
    const header = hdr(p(logo + run(t("Acme Ltd"))) + words("1 Example Street"));
    expect(header.length).toBeGreaterThan(432 * 1024);
    // Each section's first page is its own: other text, another top margin.
    const own = (i: number): string => `${FIRST}<w:pgMar w:top="${1000 + i}" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/>`;
    const body = Array.from({ length: 99 }, (_, i) => section(own(i), `Dear customer ${i}`)).join("");
    const doc = Agent.read(docx(`${body}${words("Dear customer 99")}<w:sectPr>${own(99)}</w:sectPr>`, { "word/h.xml": header }, [["h", "header", "h.xml"]])) as Any;
    expect(pages(doc)).toHaveLength(100);
    for (const page of pages(doc)) expect(page.firstHeader).toEqual({ blocks: [para("Acme Ltd"), para("1 Example Street")] });
    expect(doc.unrepresented).toEqual([{ where: "/page/firstHeader", kind: "image", count: 1 }]);
    expect(Agent.validate(doc)).toEqual([]);
  });

  it("are charged what the copy is as compact JSON in UTF-8, with image data left out", () => {
    const band = { blocks: [para("Caf\u00e9 \u4e2d\u{1F600} \"q\""), { type: "image", src: url(PNG), widthPx: 10, heightPx: 10 }] };
    const file = docx(section(FIRST).repeat(5) + words("end"), { "word/h.xml": hdr(words('Caf\u00e9 \u4e2d\u{1F600} "q"') + p(picture)), "word/i.png": PNG, "word/_rels/h.xml.rels": RELS("i.png") }, [["h", "header", "h.xml"]]);
    const one = bytesOf({ blocks: [band.blocks[0], { ...band.blocks[1], src: "" }] });
    const shown = (maxRepeatedBytes: number): number => pages(Agent.read(file, { maxRepeatedBytes })).filter((page) => page.firstHeader !== undefined).length;
    expect((Agent.read(file) as Any).page.firstHeader).toEqual(band);
    expect([one - 1, one, 2 * one - 1, 2 * one, 4 * one].map(shown)).toEqual([1, 2, 2, 3, 5]);
  });

  it("have one budget, of 20,000,000 bytes unless it is set, for headers, footnotes and charts together", { timeout: 60000 }, () => {
    const long = "x".repeat(999000);
    const chart = `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:barChart><c:barDir w:val="col" val="col"/><c:ser><c:tx><c:strRef><c:strCache><c:pt idx="0"><c:v>${long}</c:v></c:pt></c:strCache></c:strRef></c:tx><c:val><c:numRef><c:numCache><c:ptCount val="1"/><c:pt idx="0"><c:v>5</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`;
    const drawn = p(run('<w:drawing><wp:inline><wp:extent cx="952500" cy="952500"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="c"/></a:graphicData></a:graphic></wp:inline></w:drawing>'));
    const mark = p(run(t("n")) + run('<w:footnoteReference w:id="2"/>'));
    const file = docx(section(FIRST).repeat(8) + mark.repeat(8) + drawn.repeat(8), { "word/h.xml": hdr(words(long)), "word/c.xml": chart, "word/footnotes.xml": `<w:footnotes ${NS}><w:footnote w:id="2">${words(long)}</w:footnote></w:footnotes>` }, [["h", "header", "h.xml"], ["c", "chart", "c.xml"], ["n", "footnotes", "footnotes.xml"]]);
    const counts = (doc: Any): number[] => [pages(doc).filter((page) => page.firstHeader).length, doc.blocks.filter((b: Any) => b.runs?.some((r: Any) => r.footnote)).length, doc.blocks.filter((b: Any) => b.type === "chart").length];
    const doc = Agent.read(file) as Any;
    expect(counts(doc)).toEqual([8, 8, 7]); // 7 + 7 + 6 repeats of about a megabyte: the 21st is one too many
    expect(doc.unrepresented).toEqual([{ where: "/blocks", kind: "chart", count: 1 }]);
    expect(Agent.validate(doc)).toEqual([]);
    expect(counts(Agent.read(file, { maxRepeatedBytes: 30000000 }))).toEqual([8, 8, 8]);
    expect(counts(Agent.read(file, { maxRepeatedBytes: 1 }))).toEqual([1, 1, 1]);
    expect(counts(new DocxReader({ maxRepeatedBytes: 1 }).read(file))).toEqual([1, 1, 1]);
    // Each is its own: changing one changes no other.
    const charts = doc.blocks.filter((b: Any) => b.type === "chart");
    charts[1].option.series[0].name = "Changed";
    expect(charts[0].option.series[0].name).toBe(long);
    expect(charts[2].option.series[0].name).toBe(long);
  });

  it("are not what a section inherits, or names again unchanged", () => {
    const header = '<w:headerReference w:type="default" r:id="h"/>';
    for (const later of ["", header]) {
      const doc = Agent.read(docx(section(header) + section(later).repeat(50) + words("end"), { "word/h.xml": hdr(words("Letter") + words("head")) }, [["h", "header", "h.xml"]]), { maxRepeatedBytes: 1 }) as Any;
      expect(doc.page.header).toEqual({ blocks: [para("Letter"), para("head")] });
      expect(doc.unrepresented).toBeUndefined();
    }
  });

  it("are charged when one part is a page's header and its footer", () => {
    const both = `<w:headerReference w:type="default" r:id="h"/><w:footerReference w:type="default" r:id="h"/>`;
    const file = docx(words("x") + `<w:sectPr>${both}</w:sectPr>`, { "word/h.xml": hdr(words("Letter") + words("head")) }, [["h", "header", "h.xml"]]);
    const doc = Agent.read(file) as Any;
    expect(doc.page.footer).toEqual(doc.page.header);
    expect(doc.page.footer).not.toBe(doc.page.header);
    expect(Agent.read(file, { maxRepeatedBytes: 1 }) as Any).toMatchObject({ page: { header: doc.page.header }, unrepresented: [{ where: "/page/footer", kind: "layout-not-preserved", count: 1 }] });
  });

  it("take a budget that is a whole number above 0, and nothing else", () => {
    const file = docx(words("x"));
    for (const maxRepeatedBytes of [0, -1, 1.5, NaN, Infinity, "1", null, true, [], {}] as Any[]) {
      expect(() => Agent.read(file, { maxRepeatedBytes }), String(maxRepeatedBytes)).toThrow(new TypeError("The read option maxRepeatedBytes must be a whole number above 0."));
      expect(() => Agent.fromBytes(file, { maxRepeatedBytes })).toThrow(TypeError);
    }
    expect(Agent.read(file, { maxRepeatedBytes: 1 })).toEqual(Agent.read(file, { maxRepeatedBytes: undefined }));
  });
});

describe("images", () => {
  const MB = 1000000;
  const heads = (srcs: string[]): Any => ({ blocks: srcs.map((src) => ({ type: "pageBreak", page: { firstHeader: { blocks: [{ type: "image", src }] } } })) });

  it("count once towards the headers' and footers' total, however often they are shown", { timeout: 60000 }, () => {
    const one = url(bigPng(9 * MB));
    expect(Agent.validate(heads(Array.from({ length: 12 }, () => one)))).toEqual([]);
    // The same bytes, spelt in four ways.
    const spelt = ["", "\n", "\n\n", " "].map((gap) => one.replace("base64,", `base64,${gap}`));
    expect(Agent.validate(heads(spelt))).toEqual([]);
    const four = [1, 2, 3, 4].map((tint) => url(bigPng(9 * MB, tint)));
    expect(Agent.validate(heads([...four.slice(0, 3), ...four.slice(0, 3)]))).toEqual([]);
    expect(Agent.validate(heads(four))).toEqual([{ path: "/blocks/3/page/firstHeader/blocks/0/src", message: "Header and footer images together are over 33554432 bytes." }]);
  });

  it("are read to the same total, so what is read validates", { timeout: 60000 }, () => {
    const parts: Record<string, string | Uint8Array> = {};
    for (const i of [1, 2, 3, 4, 5]) {
      parts[`word/h${i}.xml`] = hdr(p(picture) + words("head"));
      parts[`word/_rels/h${i}.xml.rels`] = RELS(`media/${i}.png`);
      parts[`word/media/${i}.png`] = bigPng(9 * MB, i === 5 ? 1 : i); // the fifth is the first again, in a file of its own
    }
    const body = [1, 2, 3, 4, 5, 1, 2, 3].map((i) => section(`<w:headerReference w:type="first" r:id="h${i}"/><w:titlePg/>`)).join("");
    const doc = Agent.read(docx(body + words("end"), parts, [1, 2, 3, 4, 5].map((i) => [`h${i}`, "header", `h${i}.xml`]))) as Any;
    const shown = pages(doc).map((page) => page.firstHeader?.blocks.filter((b: Any) => b.type === "image").length);
    expect(shown.slice(0, 8)).toEqual([1, 1, 1, 0, 1, 1, 1, 1]);
    expect(doc.unrepresented).toEqual([{ where: "/blocks/5/page/firstHeader", kind: "image", count: 1 }]);
    expect(Agent.validate(doc)).toEqual([]);
  });

  it("tell two headers apart without their bytes being copied for each", () => {
    // Every header is a part of its own; all but the last two hold the same words.
    const heads = (n: number, media: Uint8Array[], pictureOf: (i: number) => number, textOf: (i: number) => string): Uint8Array => {
      const parts: Record<string, string | Uint8Array> = {};
      media.forEach((bytes, i) => (parts[`word/media/${i}.png`] = bytes));
      const ids = Array.from({ length: n }, (_, i) => i);
      for (const i of ids) {
        parts[`word/h${i}.xml`] = hdr(p(picture) + words(textOf(i)));
        parts[`word/_rels/h${i}.xml.rels`] = RELS(`media/${pictureOf(i)}.png`);
      }
      const body = ids.map((i) => section(`<w:headerReference w:type="default" r:id="h${i}"/>`)).join("");
      return docx(`${body}${words("end")}<w:sectPr/>`, parts, ids.map((i): [string, string, string] => [`h${i}`, "header", `h${i}.xml`]));
    };
    const many = heads(20, [bigPng(1 * MB)], () => 0, (i) => `head ${i}`);
    const stringify = vi.spyOn(JSON, "stringify");
    let built = 0;
    let doc: Any;
    try {
      doc = Agent.read(many);
      built = stringify.mock.results.reduce((sum, r) => sum + (typeof r.value === "string" ? r.value.length : 0), 0);
    } finally {
      stringify.mockRestore();
    }
    expect(pages(doc).filter((page) => page.header !== undefined)).toHaveLength(20);
    expect(built).toBeLessThan(MB);

    // The same words: 0 and 1 are the same bytes in two files, 2 is another picture.
    const media = [bigPng(1000, 1), bigPng(1000, 1), bigPng(1000, 2)];
    const alike = Agent.read(heads(5, media, (i) => [0, 1, 2, 2, 0][i]!, () => "head")) as Any;
    expect(pages(alike).map((page) => page.header?.blocks[0].src)).toEqual([url(media[0]!), undefined, url(media[2]!), undefined, url(media[0]!), undefined]);
  });

  it("may be shown 101 times by one header, whatever the bytes of all of them would come to", { timeout: 60000 }, () => {
    const image = { type: "image", src: url(bigPng(4 * MB)), widthPx: 10, heightPx: 10 };
    const doc = { page: { header: { blocks: Array.from({ length: 101 }, () => image) } }, blocks: [para("x")] };
    expect(Agent.validate(doc)).toEqual([]);
    const files = unzipSync(Agent.toBytes(doc));
    expect(Object.keys(files).filter((name) => name.startsWith("word/media/"))).toEqual(["word/media/image1.png"]);
    expect(new TextDecoder().decode(files["word/header1.xml"]!).split("<w:drawing>")).toHaveLength(102);
  });

  it("are written once each, by the number of the first drawing that shows them", () => {
    const [a, b] = [{ type: "image", src: url(bigPng(200, 1)), widthPx: 9 }, { type: "image", src: url(bigPng(200, 2)), widthPx: 9 }];
    const spelt = { ...a, src: a.src.replace("base64,", "base64,\n") };
    const note = { type: "paragraph", runs: [{ text: "x", }, { text: "", footnote: { blocks: [b, para("n")] } }] };
    const doc: Any = { page: { header: { blocks: [a, para("head")] } }, blocks: [a, a, b, spelt, note] };
    const bytes = Agent.toBytes(doc);
    const files = unzipSync(bytes);
    expect(Object.keys(files).filter((name) => name.startsWith("word/media/"))).toEqual(["word/media/image1.png", "word/media/image3.png"]);
    const targets = (name: string): string[] => [...new TextDecoder().decode(files[name]).matchAll(/Target="media\/([^"]+)"/g)].map((m) => m[1]!);
    expect(targets("word/_rels/document.xml.rels")).toEqual(["image1.png", "image1.png", "image3.png", "image1.png"]);
    expect(targets("word/_rels/header1.xml.rels")).toEqual(["image1.png"]);
    expect(targets("word/_rels/footnotes.xml.rels")).toEqual(["image3.png"]);
    const back = Agent.read(bytes) as Any;
    expect(back.blocks.slice(0, 4).map((x: Any) => x.src)).toEqual([a.src, a.src, b.src, a.src]);
  });
});

/** `n` quotes, tables or both around some blocks. */
const quotes = (n: number, inner: Any[]): Any[] => Array.from({ length: n }).reduce<Any[]>((blocks) => [{ type: "quote", blocks }], inner);
const tables = (n: number, inner: Any[]): Any[] => Array.from({ length: n }).reduce<Any[]>((blocks) => [{ type: "table", rows: [{ cells: [{ blocks }] }] }], inner);
/** Less the empty paragraph a cell that ends in a table is closed with. */
const tight = (doc: unknown): Any => JSON.parse(JSON.stringify(doc).split(',{"type":"paragraph","runs":[]}').join(""));
const box = (blocks: Any[]): Any => ({ type: "shape", widthPx: 200, heightPx: 90, blocks });

/** The places a document holds blocks, and the path of the first one's list. */
const PLACES: Record<string, { at: string; doc: (blocks: Any[]) => Any; of: (doc: Any) => Any[] }> = {
  body: { at: "/blocks", doc: (blocks) => ({ blocks }), of: (doc) => doc.blocks },
  header: { at: "/page/header/blocks", doc: (blocks) => ({ page: { header: { blocks } }, blocks: [para("x")] }), of: (doc) => doc.page.header.blocks },
  "footer of a break": { at: "/blocks/0/page/evenFooter/blocks", doc: (blocks) => ({ blocks: [{ type: "pageBreak", page: { evenFooter: { blocks } } }, para("x")] }), of: (doc) => doc.blocks[0].page.evenFooter.blocks },
  footnote: { at: "/blocks/0/runs/1/footnote/blocks", doc: (blocks) => ({ blocks: [{ type: "paragraph", runs: [{ text: "x" }, { text: "", footnote: { blocks } }] }] }), of: (doc) => doc.blocks[0].runs[1].footnote.blocks },
  "footnote in 119 quotes": { at: `/blocks/0${"/blocks/0".repeat(119)}/runs/1/footnote/blocks`, doc: (blocks) => ({ blocks: quotes(119, [{ type: "paragraph", runs: [{ text: "x" }, { text: "", footnote: { blocks } }] }]) }), of: (doc) => {
    let at = doc.blocks;
    while (at[0].type === "quote") at = at[0].blocks;
    return at[0].runs[1].footnote.blocks;
  } },
};

describe("a header sections inherit", () => {
  const breaks = (n: number): Any[] => Array.from({ length: n }, () => ({ type: "pageBreak", page: { margins: { left: 72 } } }));
  const headers = (doc: Any): string[] => Object.keys(unzipSync(Agent.toBytes(doc))).filter((name) => name.startsWith("word/header"));

  it("is looked through once, not once for each section", () => {
    const looks = (n: number): number => {
      let count = 0;
      const run = { bold: true } as Any;
      Object.defineProperty(run, "text", { enumerable: true, get: () => (count++, "Acme Ltd") });
      expect(headers({ page: { header: { blocks: [{ type: "paragraph", runs: [run] }] } }, blocks: breaks(n) })).toHaveLength(1);
      return count;
    };
    expect(looks(200)).toBe(looks(2));
  });

  it("is a part of its own for each when it shows the section's number, wherever in it that is", () => {
    const table = (text: string): Any => ({ type: "table", rows: [{ cells: [{ blocks: [{ type: "quote", blocks: [para(text)] }] }] }] });
    expect(headers({ page: { header: { left: "Part {section}" } }, blocks: breaks(3) })).toHaveLength(4);
    expect(headers({ page: { header: { blocks: [para("x"), table("Part {section} of it")] } }, blocks: breaks(3) })).toHaveLength(4);
    expect(headers({ page: { header: { blocks: [para("x"), table("Part {sectionpages}")] } }, blocks: breaks(3) })).toHaveLength(1);
  });
});

describe("nesting", () => {
  const rich = { type: "paragraph", align: "center", borders: { top: { style: "double", width: 1 } }, runs: [{ text: "deep", bold: true, size: 9, link: "https://example.com/" }] };
  const image = { type: "image", src: url(PNG), widthPx: 10, heightPx: 10, alt: "a" };

  it("goes to 240 levels in every place that holds blocks, writes and reads back", { timeout: 60000 }, () => {
    for (const [name, { at, doc }] of Object.entries(PLACES)) {
      for (const inner of [[rich], [image], [{ type: "list", items: [{ runs: [{ text: "i" }], children: [{ runs: [{ text: "j" }] }] }] }]]) {
        for (const most of [quotes(120, inner), tables(80, inner), quotes(1, tables(78, quotes(2, inner)))]) {
          const good = doc(most);
          expect(Agent.validate(good), name).toEqual([]);
          expect(tight(Agent.read(Agent.toBytes(good))), name).toEqual(good);
        }
        const errors = Agent.validate(doc(quotes(121, inner)));
        expect(errors, name).toEqual([{ path: `${at}/0${"/blocks/0".repeat(120)}`, message: "blocks nest too deep here: the quotes (2 each), tables (3) and text boxes (9) around a block may add up to 240", code: "nesting_too_deep" }]);
        expect(Agent.validate(doc(tables(81, inner))).map((e) => e.code), name).toEqual(["nesting_too_deep"]);
      }
    }
  });

  it("counts a text box as 9, and what is in or beside one at the limit reads back", () => {
    const anchored = { ...box([]), outline: { color: "#112233", width: 2 }, fill: "#445566", anchor: { horizontal: { relativeTo: "page", offset: 10 }, vertical: { relativeTo: "page", offset: 10 }, wrap: "square", allowOverlap: true } };
    for (const most of [quotes(115, [box([rich])]), tables(76, [box([...tables(1, [image])])]), quotes(1, [box(quotes(114, [rich]))]), quotes(114, tables(1, [anchored]))]) {
      expect(Agent.validate({ blocks: most })).toEqual([]);
      expect(tight(Agent.read(Agent.toBytes({ blocks: most })))).toEqual({ blocks: most });
    }
    expect(Agent.validate({ blocks: quotes(116, [box([rich])]) })).toMatchObject([{ path: `/blocks/0${"/blocks/0".repeat(116)}`, code: "nesting_too_deep" }]);
  });

  it("past the limit is repaired: what a block holds stays, the block around it goes", { timeout: 60000 }, () => {
    for (const [name, { doc, of }] of Object.entries(PLACES)) {
      const { ok, schema, errors } = Agent.validateAndRepair(doc(quotes(130, [para("a"), ...tables(3, [rich]), para("b")])));
      expect(ok, name).toBe(true);
      expect(errors.map((e) => e.message), name).toEqual(["replaced blocks nested too deep to write with what they hold"]);
      expect(Agent.validate(schema), name).toEqual([]);
      expect(of(schema), name).toEqual(quotes(120, [para("a"), rich, para("b")]));
    }
    // With something else wrong as well.
    const both = Agent.validateAndRepair({ title: 5, blocks: quotes(100000, [{ type: "heading", level: 99, runs: "deep" }]) });
    expect(both.ok).toBe(true);
    expect(both.schema).toEqual({ title: "5", blocks: quotes(120, [{ type: "heading", level: 6, runs: [{ text: "deep" }] }]) });
  });

  it("of list items and footnotes is bounded too, at any depth", () => {
    const items = (n: number): Any[] => Array.from({ length: n }).reduce<Any[]>((children, _, i) => [{ runs: [{ text: `${i}` }], ...(children.length > 0 ? { children } : {}) }], []);
    const { ok, schema } = Agent.validateAndRepair({ blocks: [{ type: "list", items: items(50000) }] }) as Any;
    expect(ok).toBe(true);
    expect(JSON.stringify(schema).split('"text"')).toHaveLength(50001);
    const notes = Array.from({ length: 20000 }).reduce<Any>((inner) => ({ type: "paragraph", runs: [{ text: "x" }, { text: "", footnote: { blocks: [inner] } }] }), para("deep"));
    expect(Agent.validate({ blocks: [notes] }).map((e) => e.code)).toEqual(["nesting_too_deep"]);
    expect(Agent.validateAndRepair({ blocks: [notes] }).ok).toBe(true);
  });

  it("past the limit is read flat and counted, in every place and from .odt too", () => {
    const cells = (n: number, inner: string): string => "<w:tbl><w:tr><w:tc>".repeat(n) + inner + "</w:tc></w:tr></w:tbl>".repeat(n);
    const deep = cells(83, words("deep"));
    const parts = { "word/h.xml": hdr(deep), "word/footnotes.xml": `<w:footnotes ${NS}><w:footnote w:id="2">${deep}</w:footnote></w:footnotes>` };
    const file = docx(p(run(t("x")) + run('<w:footnoteReference w:id="2"/>')) + deep + '<w:sectPr><w:headerReference w:type="default" r:id="h"/></w:sectPr>', parts, [["h", "header", "h.xml"], ["n", "footnotes", "footnotes.xml"]]);
    const doc = Agent.read(file) as Any;
    const want = tables(80, [para("deep")]);
    expect([doc.page.header.blocks, doc.blocks[0].runs[1].footnote.blocks, [doc.blocks[1]]]).toEqual([want, want, want]);
    expect(doc.unrepresented).toEqual([{ where: "/blocks", kind: "nested-block", count: 3 }]);
    expect(Agent.validate(doc)).toEqual([]);
    expect(new DocxReader().read(file)).toEqual(doc);

    const table = (n: number, inner: string): string => "<table:table><table:table-row><table:table-cell>".repeat(n) + inner + "</table:table-cell></table:table-row></table:table>".repeat(n);
    const encode = (s: string): Uint8Array => new TextEncoder().encode(s);
    const content = `<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"><office:body><office:text>${table(83, "<text:p>deep</text:p>")}</office:text></office:body></office:document-content>`;
    const odt = Agent.read(zipSync([{ name: "mimetype", data: encode("application/vnd.oasis.opendocument.text") }, { name: "content.xml", data: encode(content) }])) as Any;
    expect(odt.unrepresented).toEqual([{ where: "/blocks", kind: "nested-block", count: 1 }]);
    expect(Agent.validate(odt)).toEqual([]);
    expect(JSON.stringify(odt)).toContain("deep");
  });

  it("does not hide anything from validation up to the limit", () => {
    const by = { id: "r", author: "Ann" };
    const WRONG: Record<string, Any> = {
      "a run": { type: "paragraph", runs: [{ text: "x", size: -1 }] },
      "an unknown block": { type: "nope" },
      "a revision": { type: "paragraph", runs: [{ text: "x", revision: { delete: { id: "r" } } }] },
      "a link to nothing": { type: "paragraph", runs: [{ text: "x", link: "#none" }] },
      "a comment that does not exist": { type: "paragraph", runs: [{ text: "x", comments: ["c9"] }] },
      "a page break with a page": { type: "pageBreak", page: { size: "a4" } },
      "a toc": { type: "toc" },
      "a text box that holds a tracked change": null, // placed below: a box is 9 levels itself
    };
    for (const [what, wrong] of Object.entries(WRONG)) {
      const blocks = wrong === null ? quotes(115, [box([{ type: "paragraph", runs: [{ text: "x", revision: { insert: by } }] }])]) : quotes(120, [wrong]);
      const errors = Agent.validate({ blocks });
      expect(errors.length, what).toBeGreaterThan(0);
      expect(errors.every((e) => e.path.startsWith("/blocks/0/blocks/0") && e.code !== "nesting_too_deep"), what).toBe(true);
      const { ok, schema } = Agent.validateAndRepair({ blocks });
      expect(ok, what).toBe(Agent.validateAndRepair({ blocks: [{ type: "quote", blocks: wrong === null ? [box([{ type: "paragraph", runs: [{ text: "x", revision: { insert: by } }] }])] : [wrong] }] }).ok); // as one level down
      expect(Agent.validate(schema).length === 0, what).toBe(ok);
    }
    const REFUSED: Record<string, [string, Any][]> = {
      header: [["a chart", { type: "chart", option: {} }], ["a footnote", { type: "paragraph", runs: [{ text: "", footnote: { blocks: [para("n")] } }] }], ["an image that is none", { type: "image", src: "data:image/png;base64,AAAA" }]],
      footnote: [["a chart", { type: "chart", option: {} }], ["a page break", { type: "pageBreak" }], ["a footnote", { type: "paragraph", runs: [{ text: "", footnote: { blocks: [para("n")] } }] }]],
    };
    for (const [place, rows] of Object.entries(REFUSED)) {
      for (const [what, block] of rows) {
        const errors = Agent.validate(PLACES[place]!.doc(quotes(120, [block])));
        expect(errors.length, `${what} in a ${place}`).toBeGreaterThan(0);
        expect(errors.every((e) => e.path.includes("/blocks/0".repeat(100))), `${what} in a ${place}`).toBe(true);
      }
    }
  });

  it("does not hide a tracked change or a comment from the reader up to the limit", () => {
    const by = 'w:id="9" w:author="Ann"';
    const cells = (inner: string): string => "<w:tbl><w:tr><w:tc>".repeat(80) + inner + "</w:tc></w:tr></w:tbl>".repeat(80);
    const file = docx(cells(p(`${run(t("kept"))}<w:del ${by}>${run("<w:delText>gone</w:delText>")}</w:del>`)));
    expect(JSON.stringify(Agent.read(file, { preserveTrackedChanges: true }))).toContain('"delete"');
    expect(JSON.stringify(Agent.read(file))).not.toContain("gone");
    expect(Agent.toMarkdown(Agent.read(file, { preserveTrackedChanges: true }))).not.toContain("gone");
    expect(Agent.describe(Agent.read(file, { preserveTrackedChanges: true }))).toContain("1 deletion");

    const about = p(`<w:commentRangeStart w:id="1"/>${run(t("this"))}<w:commentRangeEnd w:id="1"/>${run('<w:commentReference w:id="1"/>')}`);
    const comments = { "word/comments.xml": `<w:comments ${NS}><w:comment w:id="1" w:author="Ann">${words("hm")}</w:comment></w:comments>` };
    const doc = Agent.read(docx(cells(about), comments, [["c", "comments", "comments.xml"]])) as Any;
    expect(doc.blocks).toEqual(tables(80, [{ type: "paragraph", runs: [{ text: "this", comments: ["c1"] }] }]));
    expect(doc.comments).toMatchObject([{ id: "c1", text: "hm" }]);
    expect(Agent.validate(doc)).toEqual([]);
  });
});
