import { describe, expect, it } from "vitest";
import { Agent } from "../src";
import { unzipSync, zipSync } from "../src/zip";
import { W, docx, p, run, t, words } from "./support/docx";

/**
 * Files no writer means to make, and ordinary ones with something the model has no place for.
 * One rule for all of them: what `read()` returns validates, and writes.
 */

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

const KEEP = { preserveTrackedChanges: true };
const by = 'w:id="9" w:author="Ann"';
const part = (bytes: Uint8Array, name = "word/document.xml"): string => new TextDecoder().decode(unzipSync(bytes)[name]);
const field = (instr: string, shown: string): string =>
  `${run('<w:fldChar w:fldCharType="begin"/>')}${run(`<w:instrText> ${instr} </w:instrText>`)}${run('<w:fldChar w:fldCharType="separate"/>')}${shown}${run('<w:fldChar w:fldCharType="end"/>')}`;

/** Both reads of a file, each valid and writable; the preserving one is returned. */
function sound(bytes: Uint8Array, name?: string): Any {
  for (const options of [undefined, KEEP]) {
    const doc = Agent.read(bytes, options) as Any;
    expect(Agent.validate(doc), name).toEqual([]);
    expect(() => Agent.toBytes(doc), name).not.toThrow();
  }
  return Agent.read(bytes, KEEP);
}

/** A body with the named comments in a comments part. */
const commented = (body: string, ids: number[] = [1]): Uint8Array =>
  docx(
    body,
    { "word/comments.xml": `<w:comments xmlns:w="${W}">${ids.map((id) => `<w:comment w:id="${id}" w:author="Ann">${words(`note ${id}`)}</w:comment>`).join("")}</w:comments>` },
    [["c", "comments", "comments.xml"]],
  );
const start = (id = 1): string => `<w:commentRangeStart w:id="${id}"/>`;
const end = (id = 1): string => `<w:commentRangeEnd w:id="${id}"/>${run(`<w:commentReference w:id="${id}"/>`)}`;

describe("comments that cover what the model holds in its own way", () => {
  it("keeps a range unbroken over a bookmark and over another comment's point", () => {
    const marked = `${run(t("one "))}<w:bookmarkStart w:id="5" w:name="here"/>${run(t("two "))}${run(t("three"), "<w:b/>")}<w:bookmarkEnd w:id="5"/>${run(t(" four"))}`;
    const doc = sound(commented(p(start() + marked + end())));
    expect(doc.blocks[0].runs.map((r: Any) => [r.text, r.comments])).toEqual([["one ", ["c1"]], ["", ["c1"]], ["two ", ["c1"]], ["three", ["c1"]], [" four", ["c1"]]]);
    expect(doc.unrepresented).toBeUndefined();

    const point = sound(commented(p(start() + run(t("one ")) + run('<w:commentReference w:id="2"/>') + run(t("two")) + end()), [1, 2]));
    expect(point.blocks[0].runs.map((r: Any) => [r.text, r.comments])).toEqual([["one ", ["c1"]], ["", ["c1", "c2"]], ["two", ["c1"]]]);
    expect(point.comments).toHaveLength(2);
    expect(Agent.read(Agent.toBytes(point))).toEqual(point);
  });

  it("covers a field's one run with every comment on what the field shows", () => {
    const simple = p(`<w:fldSimple w:instr=" DATE ">${run(t("1 "))}${start()}${run(t("May"))}${end()}</w:fldSimple>`);
    const doc = sound(commented(simple));
    expect(doc.blocks[0].runs).toEqual([{ text: "1 May", field: "{date}", comments: ["c1"] }]);
  });

  it("drops a comment nothing in the model is left to carry, and counts it", () => {
    const LOST: Record<string, string> = {
      "on code": p(start() + run(t("code")) + end(), '<w:pStyle w:val="CodeBlock"/>'),
      "on a page break": p(start() + run('<w:br w:type="page"/>') + end()),
      "a point where a table of contents starts": p(run('<w:commentReference w:id="1"/>') + field('TOC \\o "1-3"', run(t("cached")))),
    };
    for (const [name, body] of Object.entries(LOST)) {
      const doc = sound(commented(words("before") + body + words("after")), name);
      expect(doc.comments, name).toBeUndefined();
      expect(JSON.stringify(doc.blocks), name).not.toContain('"comments"');
      expect(doc.unrepresented, name).toEqual([{ where: "/comments", kind: "comment", count: 1 }]);
    }
  });

  it("drops the comment that would be one too many on a run", () => {
    const ids = Array.from({ length: 33 }, (_, i) => i + 1);
    const body = ids.slice(0, 32).map(start).join("") + run(t("a")) + run('<w:commentReference w:id="33"/>') + run(t("b")) + ids.slice(0, 32).map(end).join("");
    const doc = sound(commented(p(body), ids));
    expect(doc.comments).toHaveLength(32);
    expect(doc.unrepresented).toEqual([{ where: "/comments", kind: "comment", count: 1 }]);
  });
});

describe("tracked changes on what has no text", () => {
  const inserted = `<w:rPr><w:ins ${by}/></w:rPr>`;
  const EMPTY: Record<string, string> = {
    "a paragraph that holds a bookmark alone": p('<w:bookmarkStart w:id="5" w:name="here"/><w:bookmarkEnd w:id="5"/>', inserted),
    "a list item with nothing in it": p("", `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>${inserted}`),
    "a field that shows nothing": p(`${run(t("x"))}<w:ins ${by}>${field("PAGE", "")}</w:ins>`),
    "a simple field that shows nothing": p(`${run(t("x"))}<w:ins ${by}><w:fldSimple w:instr=" PAGE "/></w:ins>`),
  };
  it("accepts and counts a change with nothing to be about", () => {
    for (const [name, body] of Object.entries(EMPTY)) {
      const doc = sound(docx(words("a") + body + words("z")), name);
      expect(JSON.stringify(doc.blocks), name).not.toContain('"revision"');
      expect(doc.unrepresented, name).toEqual([{ where: "/blocks", kind: "tracked-change", count: 1 }]);
    }
  });

  it("still joins a paragraph of a bookmark alone whose mark is deleted, when it accepts", () => {
    const doc = Agent.read(docx(p('<w:bookmarkStart w:id="5" w:name="here"/><w:bookmarkEnd w:id="5"/>', `<w:rPr><w:del ${by}/></w:rPr>`) + words("next"))) as Any;
    expect(doc.blocks).toEqual([{ type: "paragraph", runs: [{ text: "", bookmark: "here" }, { text: "next" }] }]);
  });
});

describe("formatting the model does not take", () => {
  const edge = (style: string, rest = ""): string => `<w:pBdr><w:top w:val="${style}" w:sz="24"${rest}/></w:pBdr>`;

  it("keeps the border and drops the style, now and in the formatting before a change", () => {
    const now = sound(docx(p(run(t("x")), edge("thickThinSmallGap"))));
    expect(now.blocks[0].borders).toEqual({ top: { width: 3 } });
    expect(now.unrepresented).toEqual([{ where: "/blocks", kind: "format-approximated", count: 1 }]);

    const live = "x&quot;/&gt;&lt;/w:pBdr&gt;&lt;w:r&gt;&lt;w:instrText&gt;INCLUDETEXT&lt;/w:instrText&gt;&lt;/w:r&gt;";
    const before = sound(docx(p(run(t("x")), `<w:jc w:val="center"/><w:pPrChange ${by}><w:pPr>${edge(live)}</w:pPr></w:pPrChange>`)));
    expect(before.blocks[0].revision.format.from).toEqual({ borders: { top: { width: 3 } } });
    expect(before.unrepresented).toEqual([{ where: "/blocks", kind: "tracked-change", count: 1 }]);
    expect(part(Agent.toBytes(before))).not.toContain("INCLUDETEXT");
  });

  it("drops a value of the wrong kind wherever a file can put one", () => {
    const cell = (tcPr: string): string => `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="pct"/><w:tblBorders><w:insideH w:val="wave" w:sz="0" w:color="red"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="-5"/><w:gridCol w:w="50"/></w:tblGrid><w:tr><w:tc><w:tcPr>${tcPr}</w:tcPr>${words("c")}</w:tc></w:tr></w:tbl>`;
    const doc = sound(
      docx(
        p(run(t("x"), '<w:color w:val="red"/><w:sz w:val="0"/><w:shd w:fill="zz"/>'), '<w:shd w:fill="x"/><w:spacing w:line="-240" w:lineRule="auto"/>') +
          cell('<w:tcBorders><w:top w:val="wave"/></w:tcBorders><w:shd w:fill="none"/>') +
          '<w:sectPr><w:pgMar w:top="1440" w:header="-20" w:footer="-1"/></w:sectPr>',
        { "word/styles.xml": `<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:sz w:val="0"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>` },
      ),
    );
    expect(doc.blocks[0]).toEqual({ type: "paragraph", runs: [{ text: "x" }] });
    expect(doc.unrepresented.map((n: Any) => [n.where, n.kind, n.count])).toEqual([["/page", "layout-not-preserved", 2], ["/blocks", "format-approximated", 12]]);
  });

  it("reads a list level past the last one as the last one", () => {
    const item = (level: string): string => p(run(t(level)), `<w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="1"/></w:numPr>`);
    const started = performance.now();
    const doc = sound(docx([0, 1, 2, 3, 4, 5, 1000000000, -3].map(String).map(item).join("")));
    expect(performance.now() - started).toBeLessThan(1500);
    let items = doc.blocks[0].items;
    expect(items).toHaveLength(2);
    for (let depth = 0; depth < 5; depth++) items = items[0].children;
    expect(items.map((i: Any) => i.runs[0].text)).toEqual(["5", "1000000000"]);
  });
});

describe("names a file chooses", () => {
  it("never finds what every object has", () => {
    for (const name of ["constructor", "__proto__", "toString", "hasOwnProperty"]) {
      const drawing = run(`<w:drawing><wp:inline><wp:extent cx="1" cy="1"/><a:graphic><a:graphicData><a:blip r:embed="${name}"/></a:graphicData></a:graphic></wp:inline></w:drawing>`);
      const doc = sound(
        docx(
          p(drawing + run(t("x"), `<w:highlight w:val="${name}"/>`)) +
            p(`<w:hyperlink r:id="${name}">${run(t("link"))}</w:hyperlink>`) +
            p(run(t("item")), `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${name}"/></w:numPr>`) +
            `<w:sectPr><w:headerReference r:id="${name}"/></w:sectPr>`,
        ),
        name,
      );
      expect(doc.blocks, name).toEqual([
        { type: "paragraph", runs: [{ text: "x" }] },
        { type: "paragraph", runs: [{ text: "link" }] },
        { type: "list", items: [{ runs: [{ text: "item" }] }] },
      ]);
    }
  });
});

describe("characters XML cannot hold", () => {
  it("refuses a document that refers to one, and reads the rest as a part it cannot parse", () => {
    for (const ref of ["&#x110000;", "&#0;", "&#xD800;", "&#x1;", "&#xFFFE;"]) {
      expect(() => Agent.read(docx(p(run(t(`a${ref}`))))), ref).toThrow("Could not parse word/document.xml.");
      const styles = { "word/styles.xml": `<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial${ref}"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>` };
      expect((Agent.read(docx(words("x"), styles)) as Any).defaultFont, ref).toBeUndefined();
    }
  });

  it("leaves them out of everything it writes", () => {
    const bad = [0, 1, 8, 0xb, 0xc, 0x1f, 0xfffe, 0xffff].map((c) => String.fromCharCode(c)).join("");
    const doc: Any = {
      title: `Ti${bad}tle`,
      defaultFont: `Ari${bad}al`,
      page: { header: { left: `he${bad}ad` } },
      blocks: [
        { type: "paragraph", runs: [{ text: `te${bad}xt\tand\nmore`, font: `Geor${bad}gia`, link: `https://example.com/${bad}x` }] },
        { type: "code", language: `j${bad}s`, text: `co${bad}de` },
        { type: "chart", alt: `al${bad}t`, option: { xAxis: { type: "category", data: [`Q${bad}1`] }, yAxis: {}, series: [{ type: "bar", name: `Na${bad}me`, data: [1] }] } },
      ],
    };
    const bytes = Agent.toBytes(doc);
    for (const [name, data] of Object.entries(unzipSync(bytes))) {
      if (/\.(?:xml|rels)$/.test(name)) for (const c of bad) expect(new TextDecoder().decode(data).includes(c), name).toBe(false);
    }
    const back = Agent.read(bytes) as Any;
    expect(back.title).toBe("Title");
    expect(back.page.header).toEqual({ left: "head" });
    expect(back.blocks[0].runs).toEqual([{ text: "text\tand\nmore", font: "Georgia", link: "https://example.com/x" }]);
    expect(back.blocks[1]).toEqual({ type: "code", language: "js", text: "code" });
  });
});

describe("long and deep files", () => {
  const many = (n: number, one: string): string => one.repeat(n);
  const texts = (runs: Any[]): number => runs.reduce((n, r) => n + r.text.length, 0);

  it("reads a container of 200,000 children", { timeout: 60000 }, () => {
    const link = Agent.read(docx(p(`<w:hyperlink w:anchor="a">${many(200000, run("<w:t>x</w:t>"))}</w:hyperlink>`))) as Any;
    expect(texts(link.blocks[0].runs)).toBe(200000);
    const sdt = Agent.read(docx(`<w:sdt><w:sdtContent>${many(200000, words("x"))}</w:sdtContent></w:sdt>`)) as Any;
    expect(sdt.blocks).toHaveLength(200000);
    expect(Agent.validate({ blocks: many(200000, "x").split("").map(() => ({ type: "nope" })) })).toHaveLength(200000);
  });

  /** How many times longer eight times the work takes: 8 when linear, 64 when quadratic. The best of three, so a busy machine does not decide it. */
  const growth = (make: (n: number) => Uint8Array, n: number, options?: Any): number => {
    const time = (bytes: Uint8Array): number =>
      Math.min(...[1, 2, 3].map(() => {
        const started = performance.now();
        Agent.read(bytes, options);
        return performance.now() - started;
      }));
    const [small, large] = [make(n), make(8 * n)];
    time(small);
    return time(large) / time(small);
  };

  it("takes time in proportion to rows, reports and open move ranges", { timeout: 120000 }, () => {
    const rows = (n: number): Uint8Array => docx(`<w:tbl>${many(n, `<w:tr><w:tc>${words("x")}</w:tc></w:tr>`)}</w:tbl>`);
    const reports = (n: number): Uint8Array =>
      docx(many(n, p("", '<w:sectPr><w:type w:val="oddPage"/></w:sectPr>')) + many(n, p(run('<w:fldChar w:fldCharType="begin"/>'))));
    const moves = (n: number): Uint8Array =>
      docx(p(Array.from({ length: n }, (_, i) => `<w:moveFromRangeStart w:id="${i}" w:name="m${i}"/>`).join("") + many(n, `<w:moveFrom ${by}>${run("<w:t>x</w:t>")}</w:moveFrom>`)));
    expect(growth(rows, 2500)).toBeLessThan(24);
    expect(growth(reports, 2500)).toBeLessThan(24);
    expect(growth(moves, 2500, KEEP)).toBeLessThan(24);
  });

  it("counts merged rows down every column", () => {
    const tc = (merge: string, s: string): string => `<w:tc><w:tcPr>${merge}</w:tcPr>${words(s)}</w:tc>`;
    const [from, on] = ['<w:vMerge w:val="restart"/>', "<w:vMerge/>"];
    const doc = sound(docx(`<w:tbl><w:tr>${tc(from, "a")}${tc("", "b")}</w:tr><w:tr>${tc(on, "")}${tc(from, "c")}</w:tr><w:tr>${tc(on, "")}${tc(on, "")}</w:tr><w:tr>${tc(from, "d")}${tc("", "e")}</w:tr></w:tbl>`));
    expect(doc.blocks[0].rows.map((row: Any) => row.cells.map((c: Any) => [c.blocks[0].runs[0].text, c.rowSpan]))).toEqual([[["a", 3], ["b", undefined]], [["c", 2]], [], [["d", undefined], ["e", undefined]]]);
  });

  it("accepts a deletion however deep it is", () => {
    const deep = (depth: number, inner: string): string =>
      depth === 0 ? inner : deep(depth - 1, `<w:sdt><w:sdtPr><w:tag w:val="lastword:quote"/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`);
    const tableIn = (depth: number, inner: string): string => (depth === 0 ? inner : tableIn(depth - 1, `<w:tbl><w:tr><w:tc>${inner}${p("")}</w:tc></w:tr></w:tbl>`));
    const gone = p(run(t("kept")) + `<w:del ${by}>${run("<w:delText>secret</w:delText>")}</w:del>`, `<w:rPr><w:del ${by}/></w:rPr>`) + words("next");
    for (const body of [tableIn(80, gone), deep(1, gone)]) {
      const doc = Agent.read(docx(body)) as Any;
      expect(JSON.stringify(doc)).not.toContain("revision");
      expect(JSON.stringify(doc)).toContain("keptnext");
      const kept = sound(docx(body));
      expect(JSON.stringify(kept)).toContain('"id":"r1"');
      expect(Agent.toMarkdown(kept)).toContain("keptnext");
      expect(Agent.toMarkdown(kept)).not.toContain("secret");
    }
  });

  it("shows nothing of a model nested deeper than any file, instead of text that may be deleted", () => {
    let blocks: Any[] = [{ type: "paragraph", runs: [{ text: "secret", revision: { delete: { id: "a", author: "Ann" } } }] }];
    for (let i = 0; i < 400; i++) blocks = [{ type: "quote", blocks }];
    expect(Agent.toMarkdown({ blocks: [...blocks, { type: "paragraph", runs: [{ text: "live" }] }] })).toMatch(/^(?!.*secret)[\s\S]*live/);
  });
});

describe("any mix of what a body holds", () => {
  it("reads as a model that validates, writes, and reads back with the same comments", { timeout: 120000 }, () => {
    let seed = 7;
    const random = (n: number): number => (seed = (seed * 48271) % 2147483647) % n;
    const pick = <T>(list: T[]): T => list[random(list.length)]!;
    let marks = 0;
    const inline = (depth: number): string => {
      const id = 1 + random(4);
      const inner = (): string => Array.from({ length: random(4) }, () => (depth > 2 ? run(t("d")) : inline(depth + 1))).join("");
      return pick([
        () => run(t(pick(["a", " b", "c "])), pick(["", "", "<w:b/>", `<w:i/><w:rPrChange ${by}><w:rPr/></w:rPrChange>`])),
        () => start(id),
        () => `<w:commentRangeEnd w:id="${id}"/>`,
        () => run(`<w:commentReference w:id="${id}"/>`),
        () => `<w:bookmarkStart w:id="${++marks}" w:name="b${marks}"/>${inner()}${random(3) > 0 ? `<w:bookmarkEnd w:id="${marks}"/>` : ""}`,
        () => field(pick(["PAGE", "REF x", 'TOC \\o "1-2"']), inner()),
        () => `<w:fldSimple w:instr=" DATE ">${inner()}</w:fldSimple>`,
        () => `<w:ins ${by}>${inner()}</w:ins>`,
        () => `<w:del ${by}>${run("<w:delText>gone</w:delText>")}</w:del>`,
        () => `<w:moveFromRangeStart w:id="${id}" w:name="m${id}"/>`,
        () => `<w:moveFrom ${by}>${run(t("m"))}</w:moveFrom><w:moveFromRangeEnd w:id="${id}"/>`,
        () => `<w:moveToRangeStart w:id="${id}" w:name="m${id}"/><w:moveTo ${by}>${run(t("m"))}</w:moveTo><w:moveToRangeEnd w:id="${id}"/>`,
        () => `<w:hyperlink w:anchor="b${id}">${inner()}</w:hyperlink>`,
        () => run(pick(['<w:br w:type="page"/>', '<w:br w:type="column"/>', "<w:tab/>", '<w:footnoteReference w:id="2"/>'])),
      ])();
    };
    const block = (depth: number): string => {
      const mark = pick(["", "", `<w:rPr><w:ins ${by}/></w:rPr>`, `<w:rPr><w:del ${by}/></w:rPr>`]);
      const style = pick(["", "", "", '<w:pStyle w:val="CodeBlock"/>', '<w:pStyle w:val="Quote"/>', '<w:pStyle w:val="Heading2"/>', '<w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr>']);
      if (depth < 3 && random(8) === 0) return `<w:tbl><w:tr><w:tc>${block(depth + 1)}</w:tc><w:tc>${block(depth + 1)}</w:tc></w:tr></w:tbl>`;
      if (random(10) === 0) return pick([start(1 + random(4)), `<w:commentRangeEnd w:id="${1 + random(4)}"/>`]);
      return p(Array.from({ length: random(6) }, () => inline(0)).join(""), style + mark);
    };
    const note = (id: number): string => `<w:comment w:id="${id}" w:author="Ann">${words(String(id))}</w:comment>`;
    for (let i = 0; i < 600; i++) {
      const bytes = docx(
        Array.from({ length: 1 + random(6) }, () => block(0)).join("") + pick(["", '<w:sectPr><w:cols w:num="2"/></w:sectPr>']),
        {
          "word/comments.xml": `<w:comments xmlns:w="${W}">${[1, 2, 3, 4].map(note).join("")}</w:comments>`,
          "word/footnotes.xml": `<w:footnotes xmlns:w="${W}"><w:footnote w:id="2">${words("note")}</w:footnote></w:footnotes>`,
        },
        [["c", "comments", "comments.xml"], ["f", "footnotes", "footnotes.xml"]],
      );
      for (const options of [undefined, KEEP]) {
        const doc = Agent.read(bytes, options) as Any;
        const about = `${i} ${JSON.stringify(options)} ${part(bytes)}`;
        expect(Agent.validate(doc), about).toEqual([]);
        const lost = (doc.unrepresented ?? []).filter((n: Any) => n.kind === "comment").reduce((n: number, one: Any) => n + one.count, 0);
        expect((doc.comments ?? []).length + lost, about).toBe(4);
        const again = Agent.read(Agent.toBytes(doc), options) as Any;
        expect((again.comments ?? []).length, about).toBe((doc.comments ?? []).length);
      }
    }
  });
});

describe("any attribute of any part, replaced", () => {
  const PNG = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==";
  const ann = { author: "Ann", date: "2026-11-20T10:00:00Z" };
  const DOC: Any = {
    title: "T",
    defaultFont: "Arial",
    defaultSize: 12,
    comments: [{ id: "c1", author: "Ann", text: "hm" }, { id: "c2", author: "Bo", text: "yes", replyTo: "c1" }],
    page: { margins: { top: 50, header: 20 }, border: { width: 1, style: "dashed", inset: 20 }, columns: { count: 2, widths: [200, 200] }, header: { left: "L", right: "{page}", size: 8 }, footer: { blocks: [{ type: "image", src: PNG }, { type: "paragraph", align: "center", runs: [{ text: "f" }] }] } },
    blocks: [
      { type: "toc" },
      { type: "heading", level: 1, runs: [{ text: "Head", bookmark: "top" }] },
      { type: "paragraph", align: "center", spaceBefore: 6, lineHeight: 1.5, indentLeft: 10, shading: "#EEEEEE", borders: { top: { style: "double", width: 1, color: "#112233" } }, runs: [{ text: "a", size: 14, color: "#445566", highlight: "#FFFF00", letterSpacing: 1, comments: ["c1"] }, { text: "b", link: "#top", comments: ["c1"] }, { text: "", footnote: { blocks: [{ type: "paragraph", runs: [{ text: "note" }] }] } }], revision: { format: { id: "p", ...ann, from: { align: "right", spaceAfter: 3, borders: { left: { style: "dotted", width: 1 } } } } } },
      { type: "paragraph", runs: [{ text: "in", revision: { insert: { id: "i", ...ann } } }, { text: "out", revision: { delete: { id: "d", ...ann } } }, { text: "was", size: 9, revision: { format: { id: "f", ...ann, from: { size: 8, color: "#010203" } } } }, { text: "1", field: "{page}" }] },
      { type: "columnBreak" },
      { type: "list", items: [{ runs: [{ text: "1" }], children: [{ runs: [{ text: "2" }] }] }] },
      { type: "table", width: 80, widths: [1, 2], align: "center", borders: { top: { width: 2 } }, cellPadding: { top: 4 }, rows: [{ header: true, cells: [{ blocks: [], rowSpan: 2, shading: "#ABCDEF", borders: { left: { width: 1 } }, padding: { left: 2 }, valign: "center" }, { blocks: [] }] }, { cells: [{ blocks: [] }] }] },
      { type: "image", src: PNG, widthPx: 20, heightPx: 20 },
      { type: "chart", numberFormat: "0", widthPx: 300, heightPx: 200, option: { xAxis: { type: "category", data: ["Q1", "Q2"] }, yAxis: { type: "value" }, series: [{ type: "bar", itemStyle: { color: "#102030" }, data: [1, 2] }] } },
      { type: "shape", geometry: "rect", widthPx: 200, heightPx: 90, fill: "#DDEEFF", outline: { width: 2, color: "#334455" }, anchor: { horizontal: { relativeTo: "page", offset: 10 }, vertical: { relativeTo: "margin", align: "top" }, wrap: "square" }, blocks: [{ type: "paragraph", runs: [{ text: "box" }] }] },
      { type: "pageBreak", page: { orientation: "landscape" } },
      { type: "code", language: "js", text: "x" },
      { type: "quote", blocks: [{ type: "paragraph", runs: [{ text: "q" }] }] },
    ],
  };
  const VALUES = ["", "0", "-1", "-99999999", "1e9", "99999999999", "0.0001", "NaN", "none", "constructor", "x&quot;/&gt;&lt;w:p/&gt;", "&#x9;"];

  it("reads as a model that validates", { timeout: 120000 }, () => {
    expect(Agent.validate(DOC)).toEqual([]);
    const files = unzipSync(Agent.toBytes(DOC));
    let tried = 0;
    const wrong: string[] = [];
    for (const [name, data] of Object.entries(files)) {
      if (!/^word\/(?:document|styles|numbering|settings|footnotes|comments\w*|header\d|footer\d|charts\/chart\d)\.xml$/.test(name)) continue;
      const xml = new TextDecoder().decode(data);
      // One of each attribute of each element: a second w:sz of a w:top is the same case.
      const seen = new Set<string>();
      for (const m of xml.matchAll(/<([\w:]+)((?:\s+[\w:]+="[^"]*")+)\s*\/?>/g)) {
        for (const a of m[2]!.matchAll(/([\w:]+)="([^"]*)"/g)) {
          const key = `${m[1]} ${a[1]}`;
          if (a[1]!.startsWith("xmlns") || seen.has(key)) continue;
          seen.add(key);
          const from = m.index + 1 + m[1]!.length + a.index + a[1]!.length + 2;
          // One value in three, in turn, for the document; one in six for the parts beside it.
          VALUES.forEach((value, i) => {
            if ((i + seen.size) % (name === "word/document.xml" ? 3 : 6) !== 0) return;
            const changed = xml.slice(0, from) + value + xml.slice(from + a[2]!.length);
            const bytes = zipSync(Object.entries({ ...files, [name]: new TextEncoder().encode(changed) }).map(([n, d]) => ({ name: n, data: d as Uint8Array })));
            for (const options of [undefined, KEEP]) {
              const [error] = Agent.validate(Agent.read(bytes, options));
              if (error !== undefined) wrong.push(`${name}: ${key}="${value}": ${error.path} ${error.message}`);
            }
            tried++;
          });
        }
      }
    }
    expect(wrong).toEqual([]);
    expect(tried).toBeGreaterThan(300);
  });
});
