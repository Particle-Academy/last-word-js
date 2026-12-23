import { describe, expect, it } from "vitest";
import { Agent } from "../src";
import { Comments } from "../src/schema/comments";
import { unzipSync } from "../src/zip";
import { NS, W, docx, p, run, t, words } from "./support/docx";

/** Where a tracked change, a comment, a chart or a character has no place of its own in the model, and what becomes of it. */

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

const KEEP = { preserveTrackedChanges: true };
const by = 'w:id="9" w:author="Ann"';
const GONE = `<w:rPr><w:del ${by}/></w:rPr>`;
const del = (s: string): string => `<w:del ${by}>${run(`<w:delText>${s}</w:delText>`)}</w:del>`;
const ins = (s: string): string => `<w:ins ${by}>${run(t(s))}</w:ins>`;
const para = (text: string, more: Any = {}): Any => ({ type: "paragraph", runs: text === "" ? [] : [{ text }], ...more });
const MARK = run('<w:footnoteReference w:id="2"/>');
const noted = (body: string, notes: string): Uint8Array =>
  docx(body, { "word/footnotes.xml": `<w:footnotes ${NS}><w:footnote w:id="2">${notes}</w:footnote></w:footnotes>` }, [["n", "footnotes", "footnotes.xml"]]);
const fields = (instr: string, shown: string): string =>
  `${run('<w:fldChar w:fldCharType="begin"/>')}${run(`<w:instrText> ${instr} </w:instrText>`)}${run('<w:fldChar w:fldCharType="separate"/>')}${shown}${run('<w:fldChar w:fldCharType="end"/>')}`;
const simple = (instr: string, shown: string): string => `<w:fldSimple w:instr=" ${instr} ">${shown}</w:fldSimple>`;

function sound(bytes: Uint8Array, name?: string): Any {
  for (const options of [undefined, KEEP]) {
    const doc = Agent.read(bytes, options) as Any;
    expect(Agent.validate(doc), name).toEqual([]);
    expect(() => Agent.toBytes(doc), name).not.toThrow();
  }
  return Agent.read(bytes, KEEP);
}
const texts = (blocks: Any[]): string[] => blocks.map((b) => (b.runs ? b.runs.map((r: Any) => r.text).join("") : b.type));

describe("a second mark on a footnote that holds tracked changes", () => {
  const body = p(run(t("a")) + MARK) + p(run(t("b")) + MARK) + p(run(t("c")) + MARK);

  it("holds it with the changes accepted, and counts them; the first keeps them", () => {
    const doc = sound(noted(body, p(run(t("x")) + ins("new") + del("old")) + p(run(t("joined")), GONE) + words("last")));
    const notes = doc.blocks.map((b: Any) => b.runs[1].footnote.blocks);
    expect(notes[0][0].runs.map((r: Any) => [r.text, Object.keys(r.revision ?? {})])).toEqual([["x", []], ["new", ["insert"]], ["old", ["delete"]]]);
    expect(notes[0][1].revision).toHaveProperty("delete");
    for (const note of notes.slice(1)) expect([texts(note), JSON.stringify(note).includes("revision")]).toEqual([["xnew", "joinedlast"], false]);
    expect(doc.unrepresented).toEqual([{ where: "/blocks", kind: "tracked-change", count: 6 }]);
    // Written, each change is in the file once.
    const again = Agent.read(Agent.toBytes(doc)) as Any;
    expect(again.trackedChanges).toMatchObject({ insertions: 1, deletions: 2 });
  });

  it("is the first that is kept: one in code is not, and takes nothing from it", () => {
    const note = p(run(t("x")) + ins("new") + del("old"));
    const code = (inner: string): string => p(run(t("let a")) + inner, '<w:pStyle w:val="CodeBlock"/>');
    const tagged = (inner: string): string => `<w:sdt><w:sdtPr><w:tag w:val="lastword:code"/></w:sdtPr><w:sdtContent>${code(inner)}</w:sdtContent></w:sdt>`;
    const first = p(run(t("a")) + MARK);
    for (const [name, before] of [["style", code(MARK)], ["tagged", tagged(MARK)], ["twice", code(MARK + MARK) + words("between") + tagged(MARK)]] as const) {
      const doc = sound(noted(before + first, note), name);
      expect(doc.blocks[0], name).toEqual({ type: "code", text: "let a" });
      expect(doc.blocks.at(-1).runs[1].footnote.blocks[0].runs.map((r: Any) => [r.text, Object.keys(r.revision ?? {})]), name).toEqual([["x", []], ["new", ["insert"]], ["old", ["delete"]]]);
      expect(doc.unrepresented, name).toBeUndefined();
    }
    // After the one that keeps them, a mark in code changes nothing; with no other, the changes are counted.
    expect(sound(noted(first + code(MARK), note)).unrepresented).toBeUndefined();
    expect(sound(noted(code(MARK), note)).unrepresented).toEqual([{ where: "/blocks", kind: "tracked-change", count: 2 }]);
  });

  it("has no footnote when nothing is left of it, and changes nothing where there are none", () => {
    const doc = sound(noted(body, p(del("old"))));
    expect(doc.blocks.map((b: Any) => b.runs.length)).toEqual([2, 1, 1]);
    const plain = sound(noted(body, words("n")));
    for (const b of plain.blocks) expect(b.runs[1].footnote).toEqual({ blocks: [para("n")] });
    expect(plain.unrepresented).toBeUndefined();
  });
});

describe("a deleted paragraph mark", () => {
  const A = p(run(t("A")), GONE);
  const EMPTY = "<w:p/>";
  const CASES: Record<string, [string, string[]]> = {
    "joins the paragraph after it": [A + words("B") + words("C"), ["AB", "C"]],
    "joins an empty one, and stops there": [A + EMPTY + words("B"), ["A", "B"]],
    "goes on through one whose own mark is deleted": [A + p("", GONE) + words("B") + words("C"), ["AB", "C"]],
    "stops at an empty one after that": [A + p("", GONE) + EMPTY + words("B"), ["A", "B"]],
    "has nothing to join at the end": [words("B") + A, ["B", "A"]],
  };
  const box = (inner: string): string => p(run(`<w:pict><v:rect style="width:90pt;height:40pt"><v:textbox><w:txbxContent>${inner}</w:txbxContent></v:textbox></v:rect></w:pict>`));
  const PLACES: Record<string, { file: (inner: string) => Uint8Array; of: (doc: Any) => Any[]; accepted?: boolean }> = {
    body: { file: (inner) => docx(inner), of: (doc) => doc.blocks },
    "a table cell": { file: (inner) => docx(`<w:tbl><w:tr><w:tc>${inner}</w:tc></w:tr></w:tbl>`), of: (doc) => doc.blocks[0].rows[0].cells[0].blocks },
    "a footnote": { file: (inner) => noted(p(run(t("x")) + MARK), inner), of: (doc) => doc.blocks[0].runs[1].footnote.blocks },
    "a text box": { file: (inner) => docx(box(inner)), of: (doc) => doc.blocks[0].blocks, accepted: true },
    "a header": {
      file: (inner) => docx(words("x") + '<w:sectPr><w:headerReference w:type="default" r:id="h"/></w:sectPr>', { "word/h.xml": `<w:hdr ${NS}>${words("top")}${inner}</w:hdr>` }, [["h", "header", "h.xml"]]),
      of: (doc) => doc.page.header.blocks.slice(1),
      accepted: true,
    },
  };

  it("joins the paragraph after it, also an empty one, and stops there, wherever it is", () => {
    for (const [place, { file, of, accepted }] of Object.entries(PLACES)) {
      for (const [name, [inner, want]] of Object.entries(CASES)) {
        const keep = sound(file(inner), `${name} in ${place}`);
        expect(texts(of(Agent.read(file(inner)))), `${name} in ${place}`).toEqual(want);
        if (accepted) expect(texts(of(keep)), `${name} in ${place}, kept`).toEqual(want);
        else {
          // Kept, it says the same once written and accepted.
          expect(JSON.stringify(of(keep)), `${name} in ${place}`).toContain('"delete"');
          expect(texts(of(Agent.read(Agent.toBytes(keep)))), `${name} in ${place}, written`).toEqual(want);
        }
      }
    }
  });

  it("joins two lines of code", () => {
    const code = (s: string, mark = ""): string => p(run(t(s)), `<w:pStyle w:val="CodeBlock"/>${mark}`);
    const lines = code("a ", GONE) + code("b") + code("c");
    for (const body of [lines, `<w:sdt><w:sdtPr><w:tag w:val="lastword:code:js"/></w:sdtPr><w:sdtContent>${lines}</w:sdtContent></w:sdt>`]) {
      sound(docx(body));
      for (const options of [undefined, KEEP]) expect((Agent.read(docx(body), options) as Any).blocks[0].text).toBe("a b\nc");
    }
  });
});

describe("deleted text in what a field shows", () => {
  it("is not live text, in a simple field or a complex one", () => {
    for (const field of [simple, fields]) {
      const bytes = docx(p(field("PAGE", del("3") + run(t("4")) + del("5"))));
      const doc = sound(bytes);
      expect(doc.blocks[0].runs).toEqual([{ text: "4", field: "{page}" }]);
      expect(doc.unrepresented).toEqual([{ where: "/blocks", kind: "tracked-change", count: 2 }]);
      expect((Agent.read(bytes) as Any).blocks[0].runs).toEqual([{ text: "4", field: "{page}" }]);
      const all = sound(docx(p(run(t("p. ")) + field("PAGE", del("3")))));
      expect(all.blocks[0].runs).toEqual([{ text: "p. " }, { text: "", field: "{page}" }]);
    }
  });

  it("stays, as deleted text, where the whole field is deleted", () => {
    const deleted = (inner: string): string => `<w:del ${by}>${inner}</w:del>`;
    for (const inner of [simple("PAGE", run("<w:delText>3</w:delText>")), fields("PAGE", run("<w:delText>3</w:delText>"))]) {
      const doc = sound(docx(p(run(t("x")) + deleted(inner))));
      expect(doc.blocks[0].runs[1]).toMatchObject({ text: "3", revision: { delete: { author: "Ann" } } });
      expect(doc.blocks[0].runs[1].field).toBeUndefined();
    }
  });
});

describe("a comment", () => {
  const commented = (body: string, parts: Record<string, string | Uint8Array> = {}, rels: [string, string, string][] = []): Uint8Array =>
    docx(body, { "word/comments.xml": `<w:comments xmlns:w="${W}"><w:comment w:id="1" w:author="Ann">${words("hm")}</w:comment></w:comments>`, ...parts }, [["c", "comments", "comments.xml"], ...rels]);
  const REF = run('<w:commentReference w:id="1"/>');
  const about = (inner: string): string => `<w:commentRangeStart w:id="1"/>${inner}<w:commentRangeEnd w:id="1"/>${REF}`;
  const TOC = fields('TOC \\o "1-3"', run(t("cached")));

  it("beside a table of contents is kept, before it or after it", () => {
    const point = para("", { runs: [{ text: "", comments: ["c1"] }] });
    const before = sound(commented(p(REF + TOC)));
    expect(before.blocks).toEqual([point, { type: "toc" }]);
    const after = sound(commented(p(TOC + REF) + words("x")));
    expect(after.blocks).toEqual([{ type: "toc" }, point, para("x")]);
    for (const doc of [before, after]) {
      expect(doc.comments).toEqual([{ id: "c1", author: "Ann", text: "hm" }]);
      expect(doc.unrepresented).toBeUndefined();
      expect(Agent.read(Agent.toBytes(doc))).toEqual(doc);
    }
  });

  it("beside one leaves a bookmark there too", () => {
    const doc = sound(docx(p('<w:bookmarkStart w:id="5" w:name="contents"/><w:bookmarkEnd w:id="5"/>' + TOC)));
    expect(doc.blocks).toEqual([para("", { runs: [{ text: "", bookmark: "contents" }] }), { type: "toc" }]);
  });

  it("on a picture or on code has nothing in the model to be about: dropped, and counted", () => {
    const png = Uint8Array.from(Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==", "base64"));
    const picture = run('<w:drawing><wp:inline><wp:extent cx="95250" cy="95250"/><a:graphic><a:graphicData uri="x"><a:blip r:embed="img"/></a:graphicData></a:graphic></wp:inline></w:drawing>');
    for (const [name, body, type] of [["picture", p(about(picture)), "image"], ["code", p(about(run(t("code"))), '<w:pStyle w:val="CodeBlock"/>'), "code"]] as const) {
      const doc = sound(commented(body, { "word/media/i.png": png }, [["img", "image", "media/i.png"]]), name);
      expect(doc.blocks.map((b: Any) => b.type), name).toEqual([type]);
      expect(doc.comments, name).toBeUndefined();
      expect(doc.unrepresented, name).toEqual([{ where: "/comments", kind: "comment", count: 1 }]);
    }
  });
});

describe("a chart the reader does not support", () => {
  const drawing = (uri: string, inner: string): string => run(`<w:drawing><wp:inline><wp:extent cx="952500" cy="952500"/><a:graphic><a:graphicData uri="${uri}">${inner}</a:graphicData></a:graphic></wp:inline></w:drawing>`);
  const C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
  const CX = "http://schemas.microsoft.com/office/drawing/2014/chartex";
  const radar = drawing(C, `<c:chart xmlns:c="${C}" r:id="c"/>`);
  const parts = { "word/c.xml": `<c:chartSpace xmlns:c="${C}"><c:chart><c:plotArea><c:radarChart><c:ser/></c:radarChart></c:plotArea></c:chart></c:chartSpace>` };

  it("is counted, in the body, a text box, a header and a footnote", () => {
    const rels: [string, string, string][] = [["c", "chart", "c.xml"]];
    const chart = (where: string, count = 1): Any[] => [{ where, kind: "chart", count }];
    expect(sound(docx(words("x") + p(radar) + p(radar), parts, rels)).unrepresented).toEqual(chart("/blocks", 2));
    expect(sound(docx(words("x") + p(drawing(CX, `<cx:chart xmlns:cx="${CX}" r:id="c"/>`)), parts, rels)).unrepresented).toEqual(chart("/blocks"));
    expect(sound(docx(words("x") + p(radar))).unrepresented).toEqual(chart("/blocks")); // no such part
    const box = p(run(`<w:pict><v:rect style="width:90pt;height:40pt"><v:textbox><w:txbxContent>${words("t")}${p(radar)}</w:txbxContent></v:textbox></v:rect></w:pict>`));
    expect(sound(docx(box, parts, rels)).unrepresented).toContainEqual(chart("/blocks")[0]);
    const header = { ...parts, "word/h.xml": `<w:hdr ${NS}>${words("t")}${p(radar)}</w:hdr>` };
    expect(sound(docx(words("x") + '<w:sectPr><w:headerReference w:type="default" r:id="h"/></w:sectPr>', header, [["h", "header", "h.xml"]])).unrepresented).toEqual(chart("/page/header"));
    const note = { "word/footnotes.xml": `<w:footnotes ${NS}><w:footnote w:id="2">${words("n")}${p(radar)}</w:footnote></w:footnotes>` };
    expect(sound(docx(p(run(t("x")) + MARK), note, [["n", "footnotes", "footnotes.xml"]])).unrepresented).toEqual(chart("/blocks"));
  });
});

describe("a vertical tab or a form feed in text", () => {
  const [VT, FF, SOH] = [0x0b, 0x0c, 0x01].map((c) => String.fromCharCode(c)) as [string, string, string];
  const CASES: [string, string][] = [
    [`one${VT}two`, "one two"],
    [`one${FF}${VT}two${VT}three`, "one two three"],
    [`one${SOH}${VT}${SOH}two`, "one two"],
    [`one ${VT}two${FF} three`, "one two three"],
    [`${VT}one${FF}`, "one"],
    [`one${SOH}two`, "onetwo"],
    [`one${VT}${VT} two`, "one two"],
    [`one ${FF}${VT}two`, "one two"],
    [`${VT}${VT}one${FF}${FF}`, "one"],
    [`one${VT}\ttwo`, "one\ttwo"],
  ];

  it("is a space between two words, and nothing anywhere else", () => {
    for (const [given, want] of CASES) {
      const doc: Any = { title: given, page: { header: { left: given } }, blocks: [para(given), { type: "code", text: given }] };
      const back = Agent.read(Agent.toBytes(doc)) as Any;
      expect([back.title, back.page.header.left, back.blocks[0].runs[0].text, back.blocks[1].text], JSON.stringify(given)).toEqual([want, want, want, want]);
      for (const [name, data] of Object.entries(unzipSync(Agent.toBytes(doc)))) {
        if (name.endsWith(".xml")) for (const c of [VT, FF, SOH]) expect(new TextDecoder().decode(data).includes(c), name).toBe(false);
      }
      expect(Comments.cleanText(given), JSON.stringify(given)).toBe(want);
    }
  });

  it("is nothing at either end of a run", () => {
    const runs = [{ text: `one${VT}` }, { text: "two", bold: true }, { text: `${FF}three` }, { text: ` ${VT}`, bold: true }, { text: `${FF}four` }];
    const back = Agent.read(Agent.toBytes({ blocks: [{ type: "paragraph", runs }] })) as Any;
    expect(back.blocks[0].runs.map((r: Any) => r.text)).toEqual(["one", "two", "three", " ", "four"]);
  });
});
