import { describe, expect, it } from "vitest";
import { Agent, OfficeTemplateRefused } from "../src";
import { unzipSync } from "../src/zip";
import { W, NS, docx, p, run, t, words } from "./support/docx";

/**
 * What a file can put in a model that the model cannot hold, and what an agent can put in one
 * that a file cannot. `read()` returns only what `validate()` accepts, and `validate()` accepts
 * only what `toBytes()` can write and `read()` can read back.
 */

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

const KEEP = { preserveTrackedChanges: true };
const by = 'w:id="9" w:author="Ann"';
const PNG = Uint8Array.from(Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==", "base64"));
const URL = `data:image/png;base64,${Buffer.from(PNG).toString("base64")}`;
const picture = (extent = '<wp:extent cx="95250" cy="95250"/>'): string =>
  run(`<w:drawing><wp:inline>${extent}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><a:blip r:embed="img"/></a:graphicData></a:graphic></wp:inline></w:drawing>`);
const IMAGE = { type: "image", src: URL, widthPx: 10, heightPx: 10 };
const PAGE = run('<w:br w:type="page"/>');
const para = (text: string): Any => ({ type: "paragraph", runs: [{ text }] });
const withPicture = (body: string, parts: Record<string, string | Uint8Array> = {}, rels: [string, string, string][] = []): Uint8Array =>
  docx(body, { "word/media/i.png": PNG, ...parts }, [["img", "image", "media/i.png"], ...rels]);
const noted = (body: string, notes: string): Uint8Array =>
  withPicture(body, { "word/footnotes.xml": `<w:footnotes ${NS}><w:footnote w:id="2">${notes}</w:footnote></w:footnotes>` }, [["n", "footnotes", "footnotes.xml"]]);
const MARK = run('<w:footnoteReference w:id="2"/>');

/** Both reads of a file, each valid and writable; the preserving one is returned. */
function sound(bytes: Uint8Array, name?: string): Any {
  for (const options of [undefined, KEEP]) {
    const doc = Agent.read(bytes, options) as Any;
    expect(Agent.validate(doc), name).toEqual([]);
    expect(() => Agent.toBytes(doc), name).not.toThrow();
  }
  return Agent.read(bytes, KEEP);
}

describe("paragraphs nested in a comment", () => {
  const comment = (body: string): Uint8Array =>
    docx(p(run(t("on this")) + run('<w:commentReference w:id="1"/>')), { "word/comments.xml": `<w:comments xmlns:w="${W}"><w:comment w:id="1" w:author="Ann">${body}</w:comment></w:comments>` }, [["c", "comments", "comments.xml"]]);

  it("reads each piece of text once, in the line of the paragraph around it", () => {
    const doc = sound(comment(`<w:p>${run(t("one"))}<w:p>${run(t("two") + "<w:tab/>" + t("tabbed"))}</w:p>${run("<w:br/>" + t("last"))}</w:p>${words("three")}`));
    expect(doc.comments[0].text).toBe("one\nlast\ntwo\ttabbed\nthree");
  });

  it("holds in memory what the comment holds, however deep its text is", { timeout: 60000 }, () => {
    const deep = (text: string): string => "<w:p>".repeat(250) + run(t(text)) + "</w:p>".repeat(250);
    const doc = Agent.read(comment(deep("x".repeat(500000)))) as Any;
    expect(doc.comments[0].text.length).toBeLessThanOrEqual(32768);
    expect(Agent.validate(doc)).toEqual([]);
  });
});

describe("a page break in a footnote", () => {
  it("is dropped and counted, wherever in the footnote it is", () => {
    const cell = (inner: string): string => `<w:tbl><w:tr><w:tc>${inner}</w:tc></w:tr></w:tbl>`;
    for (const note of [p(run(t("a")) + PAGE) + words("b"), p(PAGE) + words("a") + words("b"), words("a") + cell(p(PAGE + run(t("b"))))]) {
      const doc = sound(noted(p(run(t("x")) + MARK), note), note);
      const json = JSON.stringify(doc.blocks[0].runs[1].footnote);
      expect(json).not.toContain("pageBreak");
      expect(json).toContain('"b"');
      expect(doc.unrepresented).toEqual([{ where: "/blocks", kind: "layout-not-preserved", count: 1 }]);
    }
  });
});

describe("a footnote's mark beside something else", () => {
  it("is kept with a picture or a page break and no text", () => {
    const note = { text: "", footnote: { blocks: [para("n")] } };
    const read = (inner: string, pPr = ""): Any => sound(noted(p(inner, pPr), words("n")));
    expect(read(MARK + picture()).blocks).toEqual([{ type: "paragraph", runs: [note] }, IMAGE]);
    expect(read(picture() + MARK, '<w:jc w:val="center"/>').blocks).toEqual([{ type: "paragraph", runs: [note], align: "center" }, IMAGE]);
    expect(read(MARK + PAGE).blocks).toEqual([{ type: "paragraph", runs: [note] }, { type: "pageBreak" }]);
    expect(read(picture() + PAGE).blocks).toEqual([IMAGE, { type: "pageBreak" }]);
  });
});

describe("headers that repeat", () => {
  const section = (inner = ""): string => p(run(t("s")), `<w:sectPr><w:headerReference w:type="first" r:id="h"/><w:titlePg/>${inner}</w:sectPr>`);
  const file = (sections: number, header: string, more: Record<string, string | Uint8Array> = {}): Uint8Array =>
    docx(section().repeat(sections) + words("end"), { "word/h.xml": `<w:hdr ${NS}>${header}</w:hdr>`, ...more }, [["h", "header", "h.xml"]]);
  const heads = (doc: Any): Any[] => [doc.page, ...doc.blocks.filter((b: Any) => b.type === "pageBreak").map((b: Any) => b.page)].map((page) => page?.firstHeader);

  it("are each section's own", () => {
    const doc = sound(file(4, words("Letter") + words("head")));
    const all = heads(doc);
    expect(all).toHaveLength(5);
    all[1].blocks[0].runs[0].text = "Changed";
    all[1].blocks.pop();
    for (const i of [0, 2, 3]) expect(all[i]).toEqual({ blocks: [para("Letter"), para("head")] });
  });

  it("carry a logo in every section, its bytes counted once", { timeout: 60000 }, () => {
    const big = new Uint8Array(9000000);
    big.set(PNG);
    const doc = Agent.read(
      file(6, p(picture()) + words("head"), { "word/i.png": big, "word/_rels/h.xml.rels": '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="img" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="i.png"/></Relationships>' }),
    ) as Any;
    expect(heads(doc).filter((head) => head !== undefined)).toHaveLength(6);
    expect(doc.unrepresented).toBeUndefined();
    expect(Agent.validate(doc)).toEqual([]);
  });

  it("add up to a limited model, whatever a file repeats", { timeout: 60000 }, () => {
    const doc = Agent.read(file(1000, p(run(t("x")) + run(t("y"), "<w:b/>")).repeat(1000))) as Any;
    const kept = heads(doc).filter((head) => head !== undefined).length;
    expect(kept).toBeGreaterThan(20);
    expect(kept).toBeLessThan(400);
    expect(doc.unrepresented).toHaveLength(1000 - kept);

    const notes = Agent.read(noted(p(run(t("x")) + MARK.repeat(2000)), p(run(t("x")) + run(t("y"), "<w:b/>")).repeat(1000))) as Any;
    const marks = notes.blocks[0].runs.filter((r: Any) => r.footnote).length;
    expect(marks).toBeGreaterThan(20);
    expect(notes.unrepresented).toEqual([{ where: "/blocks", kind: "layout-not-preserved", count: 2000 - marks }]);
  });

  it("keep the default header a section already had where a new one is past the limit", { timeout: 60000 }, () => {
    const own = (id: string): string => p(run(t("s")), `<w:sectPr><w:headerReference w:type="default" r:id="${id}"/></w:sectPr>`);
    const header = (word: string): string => `<w:hdr ${NS}>${p(run(t(word)) + run(t("y"), "<w:b/>")).repeat(12000)}</w:hdr>`;
    const doc = Agent.read(docx((own("a") + own("b")).repeat(20) + words("end") + "<w:sectPr/>", { "word/a.xml": header("a"), "word/b.xml": header("b") }, [["a", "header", "a.xml"], ["b", "header", "b.xml"]])) as Any;
    expect(Agent.validate(doc)).toEqual([]);
    const breaks = doc.blocks.filter((b: Any) => b.type === "pageBreak");
    expect(breaks).toHaveLength(40);
    let shown = doc.page.header.blocks[0].runs[0].text;
    for (const { page } of breaks) {
      if (page.header === undefined) continue;
      expect(page.header.blocks[0].runs[0].text).not.toBe(shown); // a break says only what changes
      shown = page.header.blocks[0].runs[0].text;
    }
    expect(doc.unrepresented.length).toBeGreaterThan(5);
  });
});

describe("what stands beside a table of contents", () => {
  const begin = '<w:fldChar w:fldCharType="begin"/>';
  const middle = `${run('<w:instrText> TOC \\o "1-3" </w:instrText>')}${run('<w:fldChar w:fldCharType="separate"/>')}${run(t("cached"))}`;
  const close = '<w:fldChar w:fldCharType="end"/>';
  const TOC = run(begin) + middle + run(close);
  const shape = (doc: Any): string[] => doc.blocks.map((b: Any) => (b.runs ? b.runs.map((r: Any) => r.text).join("") : b.type));

  it("is kept when it shares a wrapper or a run with the field", () => {
    const CASES: Record<string, string> = {
      "an insertion": p(`<w:ins ${by}>${run(t("BEFORE"))}${TOC}${run(t("AFTER"))}</w:ins>`),
      "a link": p(`<w:hyperlink w:anchor="x">${run(t("BEFORE"))}${TOC}${run(t("AFTER"))}</w:hyperlink>`),
      "wrappers in wrappers": p(`<w:sdt><w:sdtPr/><w:sdtContent><w:smartTag>${run(t("BEFORE"))}${TOC}</w:smartTag>${run(t("AFTER"))}</w:sdtContent></w:sdt>`),
      "the runs that open and close it": p(run(t("BEFORE") + begin) + middle + run(close + t("AFTER"))),
      "one run": p(run(`${t("BEFORE")}${begin}<w:instrText>TOC</w:instrText><w:fldChar w:fldCharType="separate"/>${t("cached")}${close}${t("AFTER")}`)),
      "a simple field in an insertion": p(`<w:ins ${by}>${run(t("BEFORE"))}<w:fldSimple w:instr="TOC">${run(t("cached"))}</w:fldSimple>${run(t("AFTER"))}</w:ins>`),
      "a field over three paragraphs": p(`<w:ins ${by}>${run(t("BEFORE") + begin)}${middle}</w:ins>`) + words("cached") + p(`<w:ins ${by}>${run(t("cached"))}${run(close + t("AFTER"))}</w:ins>`),
    };
    for (const [name, body] of Object.entries(CASES)) {
      const doc = sound(docx(body), name);
      expect(shape(doc), name).toEqual(["BEFORE", "toc", "AFTER"]);
      if (body.includes("<w:ins ")) for (const i of [0, 2]) expect(doc.blocks[i].runs[0].revision, name).toHaveProperty("insert");
      expect(doc.unrepresented?.filter((n: Any) => n.kind !== "link"), name).toEqual(body.includes("w:anchor") ? [] : undefined);
    }
  });

  it("keeps its formatting, and the comment on a run that opens the field", () => {
    const bold = (inner: string): string => run(inner, "<w:b/>");
    const body = p(`<w:commentRangeStart w:id="1"/>${bold(t("BEFORE") + begin)}${middle}${bold(close + t("AFTER"))}<w:commentRangeEnd w:id="1"/>${run('<w:commentReference w:id="1"/>')}`, '<w:jc w:val="center"/>');
    const doc = sound(docx(body, { "word/comments.xml": `<w:comments xmlns:w="${W}"><w:comment w:id="1" w:author="Ann">${words("hm")}</w:comment></w:comments>` }, [["c", "comments", "comments.xml"]]));
    expect(doc.blocks[0]).toEqual({ type: "paragraph", align: "center", runs: [{ text: "BEFORE", bold: true, comments: ["c1"] }] });
    expect(doc.blocks[2]).toEqual({ type: "paragraph", align: "center", runs: [{ text: "AFTER", bold: true, comments: ["c1"] }] });
  });

  it("is kept when it is a picture, a footnote or a page break", () => {
    const doc = sound(noted(p(picture() + TOC + PAGE) + p(TOC + MARK), words("n")));
    expect(shape(doc)).toEqual(["image", "toc", "pageBreak", "toc", ""]);
    expect(doc.blocks[4].runs).toEqual([{ text: "", footnote: { blocks: [para("n")] } }]);
    expect(doc.unrepresented).toBeUndefined();
  });

  it("gives the paragraph's own change to the part after, once", () => {
    const mark = `<w:rPr><w:ins ${by}/></w:rPr>`;
    const doc = sound(docx(p(run(t("BEFORE")) + TOC + run(t("AFTER")), mark) + p(TOC, mark)));
    expect(doc.blocks.map((b: Any) => b.revision !== undefined)).toEqual([false, false, true, false]);
    expect(doc.unrepresented).toEqual([{ where: "/blocks", kind: "tracked-change", count: 1 }]);
  });

  it("does not take a field in a text box, or in a branch that is not read, for the paragraph's", () => {
    const box = run(`<w:pict><v:rect style="width:90pt;height:40pt"><v:textbox><w:txbxContent>${p(TOC)}</w:txbxContent></v:textbox></v:rect></w:pict>`);
    expect(shape(sound(docx(p(run(t("BODY")) + box))))).toEqual(["BODY", "shape"]);
    const other = `<mc:AlternateContent><mc:Choice Requires="wpg">${TOC}</mc:Choice><mc:Fallback>${run(t("BODY"))}</mc:Fallback></mc:AlternateContent>`;
    expect(shape(sound(docx(p(other))))).toEqual(["BODY"]);
  });
});

describe("sizes a page or a drawing cannot have", () => {
  it("gives a VML shape of a negative size the default one", () => {
    const vml = (style: string): string => p(run(`<w:pict><v:rect style="${style}"/></w:pict>`));
    const doc = sound(docx(vml("width:-100pt;height:75pt") + vml("width:75pt;height:-1pt")));
    const [a, b] = doc.blocks;
    expect([a.widthPx > 0, a.heightPx, b.widthPx, b.heightPx > 0]).toEqual([true, 100, 100, true]);
    const usual = (sound(docx(vml("position:static"))) as Any).blocks[0];
    expect([a.widthPx, b.heightPx]).toEqual([usual.widthPx, usual.heightPx]);
  });

  it("makes a flat line that holds a text box a box, even an empty one", () => {
    const line = (box: string): string => p(run(`<w:pict><v:line from="0,0" to="72pt,0"><v:textbox><w:txbxContent>${box}</w:txbxContent></v:textbox></v:line></w:pict>`));
    const wps = `<w:drawing><wp:inline><wp:extent cx="952500" cy="0"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:spPr><a:prstGeom prst="line"/></wps:spPr><wps:txbx><w:txbxContent><w:p/></w:txbxContent></wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing>`;
    const doc = sound(docx(line("<w:p/>") + line(words("x")) + p(run(wps))));
    expect(doc.blocks.map((b: Any) => [b.geometry, b.widthPx, b.heightPx, b.blocks.length])).toEqual([[undefined, 96, 1, 0], [undefined, 96, 1, 1], [undefined, 100, 1, 0]]);
  });

  const frame = (space: number): string => `<w:pgBorders w:offsetFrom="page">${["top", "left", "bottom", "right"].map((e) => `<w:${e} w:val="single" w:sz="4" w:space="${space}" w:color="auto"/>`).join("")}</w:pgBorders>`;

  it("fits columns to the page the model has, for any page a file gives", () => {
    const margins = ['w:left="1440" w:right="1440"', 'w:left="9000" w:right="9000"', 'w:left="5500" w:right="5500"', 'w:left="-3000" w:right="1e9"'];
    const papers = ['w:w="12240" w:h="15840"', 'w:w="60000" w:h="15840"', 'w:w="15840" w:h="12240" w:orient="landscape"', 'w:w="11906" w:h="16838"'];
    const columns = ["", '<w:cols w:num="3"/>', '<w:cols w:num="2" w:equalWidth="0"><w:col w:w="20000" w:space="9000"/><w:col w:w="9000"/></w:cols>', '<w:cols w:num="2" w:space="9000"/>'];
    const sections: string[] = [];
    for (const type of ["nextPage", "continuous"]) {
      for (const m of margins) for (const w of papers) for (const c of columns) {
        sections.push(`<w:sectPr><w:type w:val="${type}"/><w:pgSz ${w}/><w:pgMar w:top="1440" w:bottom="1440" ${m}/>${c}</w:sectPr>`);
      }
    }
    // Each on its own, and each after another: a stretch takes what it does not say from the page before.
    for (const one of sections) sound(docx(words("a") + one), one);
    const doc = sound(docx([...sections, ...[...sections].reverse(), ...sections.filter((_, i) => i % 7 === 0)].map((one) => p(run(t("s")), one)).join("") + words("z")));
    expect(doc.unrepresented.some((n: Any) => n.kind === "layout-not-preserved")).toBe(true);
  });

  it("drops a frame that leaves no room on the page the model has", () => {
    const only = sound(docx(words("a") + `<w:sectPr>${frame(400)}</w:sectPr>`));
    expect(only.page).toBeUndefined();
    expect(only.unrepresented).toEqual([{ where: "/page", kind: "layout-not-preserved", count: 1 }]);
    // It fits the paper of its own section, which the model does not have.
    const later = sound(docx(p(run(t("s")), "<w:sectPr/>") + words("a") + `<w:sectPr><w:pgSz w:w="60000" w:h="60000"/>${frame(400)}</w:sectPr>`));
    expect(later.blocks[1]).toEqual({ type: "pageBreak", page: {} });
  });

  it("drops an extent no drawing has", () => {
    const nines = "9".repeat(400);
    const doc = sound(withPicture(p(picture(`<wp:extent cx="${nines}" cy="95250"/>`)) + p(picture(`<wp:extent cx="95250" cy="1${"0".repeat(18)}"/>`))));
    expect(doc.blocks).toEqual([{ type: "image", src: URL, heightPx: 10 }, { type: "image", src: URL, widthPx: 10 }]);
    expect(doc.unrepresented).toEqual([{ where: "/blocks", kind: "layout-not-preserved", count: 2 }]);
  });
});

/** Every number a document can hold, once. */
const NUMBERS: Any = {
  defaultSize: 12,
  page: {
    margins: { top: 50, right: 50, bottom: 50, left: 50, header: 20, footer: 20 },
    border: { width: 1, inset: 20 },
    columns: { count: 2, widths: [200, 200], spaces: [10] },
    header: { left: "L", size: 8 },
    footer: { blocks: [{ type: "image", src: URL, widthPx: 9, heightPx: 9 }] },
  },
  blocks: [
    { type: "toc", levels: 2 },
    { type: "heading", level: 1, spaceBefore: 1, runs: [{ text: "H", size: 10, letterSpacing: 1 }] },
    { type: "paragraph", spaceBefore: 6, spaceAfter: 6, lineHeight: 1.5, indentLeft: 10, indentRight: 10, borders: { top: { width: 1 } }, runs: [{ text: "a", size: 14, revision: { format: { id: "f", author: "Ann", from: { size: 8 } } } }] },
    { type: "list", items: [{ runs: [{ text: "i", size: 9 }], spaceBefore: 2 }] },
    { type: "table", width: 80, widths: [1, 2], borders: { top: { width: 2 } }, cellPadding: { top: 4 }, rows: [{ cells: [{ blocks: [], rowSpan: 1, colSpan: 1, borders: { left: { width: 1 } }, padding: { left: 2 } }, { blocks: [] }] }] },
    { type: "image", src: URL, widthPx: 20, heightPx: 20 },
    { type: "chart", width: 50, widthPx: 300, heightPx: 200, option: { xAxis: { type: "category", data: ["Q1", "Q2"] }, yAxis: { type: "value" }, series: [{ type: "bar", data: [1, { value: 2 }] }] } },
    { type: "shape", widthPx: 200, heightPx: 90, outline: { width: 2 }, anchor: { horizontal: { relativeTo: "page", offset: 10 }, vertical: { relativeTo: "page", offset: 10 }, wrap: "square" }, blocks: [] },
    { type: "pageBreak", page: { margins: { top: 40 }, firstHeader: { left: "x", size: 9 } } },
  ],
};

/** Every path to a value of the document, and the document with that value replaced. */
function* replaced(doc: Any, wanted: (value: unknown) => boolean, by: () => unknown): Generator<[string, Any]> {
  const paths: string[][] = [];
  const walk = (value: Any, path: string[]): void => {
    if (path.length > 0 && wanted(value)) paths.push(path);
    if (typeof value === "object" && value !== null) for (const key of Object.keys(value)) walk(value[key], [...path, key]);
  };
  walk(doc, []);
  for (const path of paths) {
    const copy = structuredClone(doc);
    let at = copy;
    for (const key of path.slice(0, -1)) at = at[key];
    at[path[path.length - 1]!] = by();
    yield [path.join("/"), copy];
  }
}

describe("numbers no file can hold", () => {
  const isNumber = (value: unknown): boolean => typeof value === "number";

  it("are refused wherever a number goes", () => {
    expect(Agent.validate(NUMBERS)).toEqual([]);
    let tried = 0;
    for (const bad of [Infinity, -Infinity, NaN]) {
      for (const [path, doc] of replaced(NUMBERS, isNumber, () => bad)) {
        expect(Agent.validate(doc), `${path} = ${bad}`).not.toEqual([]);
        expect(() => Agent.toBytes(doc), path).toThrow();
        tried++;
      }
    }
    expect(tried).toBeGreaterThan(120);
  });

  it("never write one, however large the number is that validates", () => {
    let written = 0;
    for (const [path, doc] of replaced(NUMBERS, isNumber, () => 1e308)) {
      if (Agent.validate(doc).length > 0) continue;
      written++;
      for (const [name, bytes] of Object.entries(unzipSync(Agent.toBytes(doc)))) {
        if (!name.endsWith(".xml") || name.startsWith("word/charts/")) continue;
        expect(new TextDecoder().decode(bytes), `${path} in ${name}`).not.toMatch(/="[^" ]*(?:Infinity|NaN|\de[+-]\d)[^" ]*"/);
      }
    }
    expect(written).toBeGreaterThan(10);
  });
});

describe("content types nested past the limit", () => {
  const MACRO = "application/vnd.ms-word.template.macroEnabledTemplate.main+xml";
  const file = (depth: number): Uint8Array =>
    docx(words("x"), { "[Content_Types].xml": `<Types>${"<x>".repeat(depth - 2)}<Override PartName="/word/document.xml" ContentType="${MACRO}"/>${"</x>".repeat(depth - 2)}</Types>` });

  it("are refused, as what they declare within it is", () => {
    const reason = (depth: number): unknown => {
      try {
        Agent.read(file(depth));
      } catch (error) {
        return error instanceof OfficeTemplateRefused ? error.reason : error;
      }
      return "read";
    };
    expect([2, 257, 258, 300, 20000].map(reason)).toEqual(["macro_enabled", "macro_enabled", "refused_declaration", "refused_declaration", "refused_declaration"]);
  });
});

describe("a document nested past what a part may be", () => {
  const nested = (levels: number): Uint8Array => docx("<w:customXml>".repeat(levels) + words("deep") + "</w:customXml>".repeat(levels));
  const quotes = (depth: number, inner: Any[] = [para("deep")]): Any => ({ blocks: Array.from({ length: depth }).reduce<Any[]>((blocks) => [{ type: "quote", blocks }], inner) });
  const codes = (doc: Any): unknown[] => Agent.validate(doc).map((e) => e.code);

  it("is refused by name, not read as an empty one", () => {
    expect((Agent.read(nested(252)) as Any).blocks).toEqual([para("deep")]); // w:document, w:body, and w:p, w:r, w:t
    for (const levels of [253, 260, 20000]) expect(() => Agent.read(nested(levels)), `${levels}`).toThrow("Could not parse word/document.xml.");
  });

  it("is refused as a model past 240 levels of quotes, tables and text boxes, all of which read back", () => {
    const linked = [{ type: "paragraph", runs: [{ text: "deep", bold: true, link: "https://example.com/" }] }];
    const table = [{ type: "table", rows: [{ cells: [{ blocks: [para("deep")] }] }] }];
    for (const inner of [[para("deep")], linked, table, [{ ...IMAGE }]]) {
      const most = inner === table ? 118 : 120;
      expect(Agent.read(Agent.toBytes(quotes(most, inner)))).toEqual(quotes(most, inner));
      for (const depth of [most + 1, 134]) {
        expect(codes(quotes(depth, inner))).toEqual(["nesting_too_deep"]);
        expect(() => Agent.toBytes(quotes(depth, inner))).toThrow();
      }
    }
  });

  it("is refused at any depth, in any part, without running out of stack", () => {
    const items = (depth: number): Any => Array.from({ length: depth }).reduce<Any>((children) => [{ runs: [{ text: "i" }], children }], []);
    for (const deep of [
      quotes(100000),
      { blocks: [para("x")], page: { header: { blocks: quotes(200).blocks } } },
      { blocks: [{ type: "pageBreak", page: { footer: { blocks: quotes(200).blocks } } }] },
      { blocks: [{ type: "paragraph", runs: [{ text: "", footnote: { blocks: quotes(200).blocks } }] }] },
      { blocks: [{ type: "list", items: items(100000) }] },
    ]) {
      const [error, ...more] = Agent.validate(deep);
      expect([error!.code, more.length]).toEqual(["nesting_too_deep", 0]);
      const { ok, schema, errors } = Agent.validateAndRepair(deep);
      expect([ok, errors.length]).toEqual([true, 1]);
      expect(Agent.validate(schema)).toEqual([]);
      const text = (value: Any): string => JSON.stringify(value).replace(/[^ix]|deep/g, "");
      expect(text(schema).length).toBeGreaterThan(0);
    }
    expect(codes({ blocks: [{ type: "list", items: items(200) }] })).toEqual([]);
  });

  it("is read flat past the limit, and counted", () => {
    // A VML text box is five levels in a file, and more as this package writes one.
    const box = `<w:pict><v:rect style="width:90pt;height:40pt"><v:textbox><w:txbxContent>${words("deep")}</w:txbxContent></v:textbox></v:rect></w:pict>`;
    const cells = (n: number): string => `${"<w:tbl><w:tr><w:tc>".repeat(n)}${p(run(box))}${"</w:tc></w:tr></w:tbl>".repeat(n)}`;
    const depth = (doc: Any): number => JSON.stringify(doc).split('"table"').length - 1;
    const nested = (doc: Any): number => doc.unrepresented.find((n: Any) => n.kind === "nested-block")?.count ?? 0;
    const [fits, over] = [sound(docx(cells(77))), sound(docx(cells(82)))];
    expect([depth(fits), JSON.stringify(fits).includes('"shape"'), nested(fits)]).toEqual([77, true, 0]);
    expect([depth(over), JSON.stringify(over).includes('"shape"'), nested(over)]).toEqual([80, false, 1]);
    expect(JSON.stringify(over)).toContain("deep");
  });
});

describe("text that is no text", () => {
  it("does not stop repair, whatever stands where", () => {
    const odd = (): Any => ({ toString: 1, valueOf: 1 });
    const rich = { ...NUMBERS, title: "T", meta: { author: "A" }, comments: [{ id: "c1", author: "Ann", text: "hm" }], blocks: [...NUMBERS.blocks, { type: "paragraph", runs: [{ text: "a", link: "https://example.com/", bookmark: "b", comments: ["c1"] }, { text: "1", field: "{page}" }, { text: "o", revision: { moveFrom: { id: "x", author: "Ann", name: "m" } } }] }, { type: "code", language: "js", text: "x" }, { type: "quote", blocks: [para("q")] }] };
    let tried = 0;
    for (const [path, doc] of replaced(rich, () => true, odd)) {
      expect(() => Agent.validateAndRepair(doc), path).not.toThrow();
      expect(() => Agent.describe(doc), path).not.toThrow();
      tried++;
    }
    expect(tried).toBeGreaterThan(100);
    expect(Agent.validateAndRepair({ blocks: [{ type: "paragraph", runs: [{ text: odd() }] }] }).schema).toEqual({ blocks: [para("")] });
  });
});

describe("a move range whose id is used again", () => {
  it("ends when the id opens another, so what follows both belongs to neither", () => {
    const range = (kind: string, id: number, name: string): string => `<w:${kind}RangeStart w:id="${id}" w:name="${name}"/>`;
    const gone = (text: string): string => `<w:moveFrom ${by}>${run(t(text))}</w:moveFrom>`;
    const to = (name: string, text: string): string => p(`${range("moveTo", 7, name)}<w:moveTo ${by}>${run(t(text))}</w:moveTo><w:moveToRangeEnd w:id="7"/>`);
    const doc = sound(docx(p(range("moveFrom", 1, "one") + range("moveFrom", 1, "again") + gone("a") + '<w:moveFromRangeEnd w:id="1"/>' + gone("b")) + to("again", "a") + to("one", "b")));
    expect(doc.blocks[0].runs.map((r: Any) => [r.text, Object.keys(r.revision), r.revision.moveFrom?.name])).toEqual([["a", ["moveFrom"], "again"], ["b", ["delete"], undefined]]);
  });
});
