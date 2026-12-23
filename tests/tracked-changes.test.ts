import { describe, expect, it } from "vitest";
import { Agent, DocxWriter, Revisions, TrackedChangesRefused, unzipSync } from "../src";
import { parseDom } from "../src/reader/odt/xml-dom";
import { isWellFormed } from "../src/reader/well-formed";
import { PHP_READY, askPhp, sameFiles, sameReads, sameVerdicts } from "./support/php-engine";
import { docx, p, run, t, words } from "./support/docx";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

const by = (id: string, more: Any = {}): Any => ({ id, author: "Ann Editor", ...more });
const DATE = { date: "2026-11-20T10:00:00Z" };
const para = (runs: Any[], more: Any = {}): Any => ({ type: "paragraph", runs: runs.map((r) => (typeof r === "string" ? { text: r } : r)), ...more });
const r = (text: string, revision: Any, more: Any = {}): Any => ({ text, ...more, revision });
const xml = (doc: Any): string => Buffer.from(unzipSync(Agent.toBytes(doc))["word/document.xml"]!).toString("utf8");
const texts = (blocks: Any[]): string[] => blocks.map((b) => (b.runs ?? b.items?.flatMap((i: Any) => i.runs) ?? []).map((x: Any) => x.text).join(""));

/** Every kind, everywhere one may be, with ids and key order as read() gives them. */
const EVERY: Any = {
  blocks: [
    para(["The fee is ", r("ten", { delete: by("r1", DATE) }), r("twelve", { insert: by("r2") }), r(" pounds", { format: by("r3", { from: { italic: true, size: 9 } }) }, { bold: true }), "."]),
    para(["New clause"], { align: "center", revision: { insert: by("r4"), format: by("r5", { from: { align: "right", spaceAfter: 6 } }) } }),
    { type: "heading", level: 2, runs: [{ text: "Joined" }], revision: { delete: by("r6") } },
    para([r("in then out", { insert: by("r7"), delete: by("r8", { author: "Bo" }) }), r(" in", { insert: by("r7") })]),
    para(["Before ", r("the passage", { moveFrom: by("r9", { name: "move1" }) }), r(" bold", { moveFrom: by("r9", { name: "move1" }) }, { bold: true })]),
    { type: "list", items: [{ runs: [{ text: "one" }], revision: { insert: by("r10") }, children: [{ runs: [r("nested", { delete: by("r11") })] }] }] },
    { type: "table", rows: [{ cells: [{ blocks: [para([r("cell", { insert: by("r12") })])] }] }] },
    { type: "quote", blocks: [para([r("quoted", { insert: by("r13") }, { link: "https://example.com/" }), r("same link", { insert: by("r14") }, { link: "https://example.com/x" })])] },
    para([r("the passage bold", { moveTo: by("r15", { name: "move1" }) }), " after"]),
    para(["n", { text: "", footnote: { blocks: [para([r("noted", { delete: by("r17") }), "still"])] }, revision: { insert: by("r16") } }]),
  ],
};
const KEEP = { preserveTrackedChanges: true };
const read = (doc: Any, options?: Any): Any => Agent.read(Agent.toBytes(doc), options);

describe("tracked changes in the model", () => {
  it("writes each kind as Word does, and a preserving read gives the same model and file", () => {
    expect(Agent.validate(EVERY)).toEqual([]);
    const body = xml(EVERY);
    expect(body).toContain('<w:del w:id="1" w:author="Ann Editor" w:date="2026-11-20T10:00:00Z"><w:r><w:delText xml:space="preserve">ten</w:delText></w:r></w:del>');
    expect(body).toContain('<w:rPrChange w:id="3" w:author="Ann Editor"><w:rPr><w:i/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:rPrChange></w:rPr>');
    const back = read(EVERY, KEEP);
    expect(back.blocks).toEqual(EVERY.blocks);
    expect(back.trackedChanges).toEqual({ present: true, insertions: 8, deletions: 5, moves: 1, formatChanges: 2 });
    expect(xml(back)).toBe(body);
    expect(Agent.describe(back)).toContain("Tracked changes: 16 (8 insertions, 5 deletions, 1 move, 2 formatting changes)");
  });

  it("shows accepted text in markdown and in the word count", () => {
    const md = Agent.toMarkdown(EVERY);
    expect(md).toContain("The fee is twelve** pounds**.");
    expect(md).not.toMatch(/ten\b|nested|in then out/);
    expect(Agent.describe({ blocks: [para(["one ", r("two three", { delete: by("a") })])] })).toContain("Words: 1");
  });

  it("accepts by default, says so, and joins a paragraph whose mark is deleted to the next", () => {
    const back = read(EVERY);
    expect(JSON.stringify(back)).not.toContain('"revision"');
    expect(texts(back.blocks)).toEqual(["The fee is twelve pounds.", "New clause", "Joined in", "Before ", "one", "", "", "the passage bold after", "n"]);
    expect(back.trackedChanges.present).toBe(true);
    expect(read({ blocks: [para(["x"])] })).not.toHaveProperty("trackedChanges");
  });

  it("refuses on request with the counts and no text, and only boolean options", () => {
    const refuse = { refuseTrackedChanges: true };
    try {
      read(EVERY, refuse);
      expect.unreachable();
    } catch (error) {
      expect(error).toBeInstanceOf(TrackedChangesRefused);
      expect(error).toMatchObject({ reason: "tracked_changes_present", insertions: 8, deletions: 5, moves: 1, formatChanges: 2 });
      expect((error as Error).message).toContain("(8 insertions, 5 deletions, 1 move, 2 formatting changes)");
    }
    expect(texts(read({ blocks: [para(["x"])] }, refuse).blocks)).toEqual(["x"]);
    expect(() => read(EVERY, { refuseTrackedChanges: 1 })).toThrow("The read option refuseTrackedChanges must be a boolean.");
    expect(() => read(EVERY, { preserveTrackedChanges: "yes" })).toThrow("The read option preserveTrackedChanges must be a boolean.");
    expect(() => read(EVERY, { ...refuse, preserveTrackedChanges: true })).toThrow("cannot both be true");
  });

  it("refuses each mistake with its code", () => {
    const codes = (...runs: Any[]): Any[] => Agent.validate({ blocks: [para(runs)] }).map((e) => e.code);
    expect(codes(r("a", {}))).toEqual(["revision_invalid"]);
    expect(codes(r("a", { insert: by("-") }))).toEqual(["revision_id_invalid"]);
    expect(codes(r("a", { insert: { id: "a" } }))).toEqual(["revision_author_invalid"]);
    expect(codes(r("a", { insert: by("a", { date: "today" }) }))).toEqual(["revision_date_invalid"]);
    expect(codes(r("a", { insert: by("a"), delete: by("a") }))).toEqual(["revision_id_duplicate"]);
    expect(codes(r("a", { insert: by("a") }), "gap", r("b", { insert: by("a") }))).toEqual(["revision_range_broken"]);
    expect(codes(r("a", { format: by("a", { from: { bold: "yes" } }) }))).toEqual(["revision_from_invalid"]);
    expect(codes(r("", { delete: by("a") }))).toEqual(["revision_text_empty"]);
    expect(codes(r("a", { moveFrom: by("a", { name: "m" }) }))).toEqual(["revision_move_unpaired"]);
    expect(codes(r("a", { moveFrom: by("a", { name: "m" }) }), r("b", { moveTo: by("b", { name: "m" }) }))).toEqual(["revision_move_mismatch"]);
    expect(codes(r("1", { delete: by("a") }, { field: "{page}" }))).toEqual(["revision_combination_invalid"]);
    const many = Array.from({ length: Revisions.MAX_REVISIONS + 1 }, (_, i) => r("x", { insert: by(`i${i}`) }));
    expect(codes(...many)).toEqual(["revision_count_exceeded"]);
  });

  it("joins a hostile chain of deleted paragraphs in linear time", () => {
    const chain = Array.from({ length: 40000 }, (_, i) => para([{ text: "x", bold: i % 2 === 0 }], { revision: { delete: by(`d${i}`) } }));
    const started = performance.now();
    const joined = Revisions.accepted([...chain, para(["end"])] as Any[]) as Any[];
    expect(joined).toHaveLength(1);
    expect(joined[0].runs).toHaveLength(40001);
    expect(performance.now() - started).toBeLessThan(3000);
  });

  // What Word and others write, and this package's writer does not.
  const a = 'w:id="9" w:author="Ann"';
  const ins = (inner: string, attrs = a): string => `<w:ins ${attrs}>${inner}</w:ins>`;
  const del = (s: string, attrs = a): string => `<w:del ${attrs}>${run(`<w:delText>${s}</w:delText>`)}</w:del>`;
  const gone = `<w:rPr><w:del ${a}/></w:rPr>`;
  const from = (name: string, s: string): string => `<w:moveFromRangeStart w:id="1" w:name="${name}"/><w:moveFrom ${a}>${run(`<w:delText>${s}</w:delText>`)}</w:moveFrom><w:moveFromRangeEnd w:id="1"/>`;
  const to = (name: string, s: string): string => `<w:moveToRangeStart w:id="2" w:name="${name}"/><w:moveTo ${a}>${run(t(s))}</w:moveTo><w:moveToRangeEnd w:id="2"/>`;
  const table = (cell: string, trPr = "", tcPr = ""): string => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="9360"/></w:tblGrid><w:tr>${trPr}<w:tc>${tcPr}${cell}</w:tc></w:tr></w:tbl>`;
  const WORD: Record<string, Uint8Array> = {
    "nested insertions, and a deletion in one": docx(p(ins(run(t("a")) + ins(run(t("b"))) + del("c")))),
    "authors and dates cleaned": docx(p(ins(run(t("a")), 'w:id="1" w:author=" Ann " w:date="yesterday"') + ins(run(t("b")), 'w:id="2"'))),
    "a move, one without its pair, one whose texts differ": docx(p(run(t("x")) + from("m 1", "moved")) + p(run(t("y")) + to("m 1", "moved")) + p(from("lone", "left") + run(t("z"))) + p(from("diff", "this") + to("diff", "that"))),
    "a move range between paragraphs": docx(`<w:moveFromRangeStart w:id="1" w:name="m"/>${p(`<w:moveFrom ${a}>${run(t("para"))}</w:moveFrom>`)}<w:moveFromRangeEnd w:id="1"/>` + p(to("m", "para"))),
    "deleted marks in a chain, into a heading and into a list": docx(
      p(run(t("a")), gone) + p(run(t("b")), gone) + p(run(t("head")), '<w:pStyle w:val="Heading1"/>') + p(run(t("c")), gone) + p(run(t("item")), '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>') + p(run(t("last")), `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>${gone}`) + words("tail"),
    ),
    "a deleted mark before a table, and at the end of a cell": docx(p(run(t("a")), gone) + table(p(run(t("cell")), gone)) + words("b")),
    "deleted breaks and text beside them": docx(p(run(t("a")) + `<w:del ${a}>${run('<w:br w:type="page"/><w:delText>gone</w:delText>')}</w:del>`)),
    "rows, cells, sections and a mark's formatting: no slot": docx(
      table(words("c"), `<w:trPr><w:ins ${a}/></w:trPr>`, `<w:tcPr><w:cellIns ${a}/></w:tcPr>`) + p(run(t("x")), `<w:rPr><w:b/><w:rPrChange ${a}><w:rPr/></w:rPrChange></w:rPr>`) + `<w:sectPr><w:sectPrChange ${a}><w:sectPr/></w:sectPrChange></w:sectPr>`,
    ),
    "formatting and a style change": docx(
      p(run(t("x"), `<w:b/><w:rPrChange ${a}><w:rPr><w:i/><w:color w:val="ff0000"/></w:rPr></w:rPrChange>`), `<w:jc w:val="center"/><w:pPrChange ${a}><w:pPr><w:pStyle w:val="Heading1"/><w:spacing w:before="240"/></w:pPr></w:pPrChange>`),
    ),
    "a deleted field, and an inserted one": docx(p(del("x") + `<w:del ${a}>${run('<w:fldChar w:fldCharType="begin"/>')}${run("<w:instrText> PAGE </w:instrText>")}${run('<w:fldChar w:fldCharType="separate"/>')}${run("<w:delText>3</w:delText>")}${run('<w:fldChar w:fldCharType="end"/>')}</w:del>` + ins(`<w:fldSimple w:instr=" PAGE ">${run(t("4"))}</w:fldSimple>`))),
    "a code block": docx(p(run(t("keep")) + del("drop"), '<w:pStyle w:val="CodeBlock"/>') + words("x")),
    "a text box": docx(p(run(`<w:pict><v:rect style="width:90pt;height:90pt"><v:textbox><w:txbxContent>${p(ins(run(t("in"))) + del("out"))}</w:txbxContent></v:textbox></v:rect></w:pict>`)) + p(ins(run(t("after"))))),
    "a header and a footnote": docx(
      p(run(t("x")) + run('<w:footnoteReference w:id="2"/>')) + '<w:sectPr><w:headerReference w:type="default" r:id="h"/></w:sectPr>',
      {
        "word/header1.xml": `<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${p(ins(run(t("new"))) + del("old"))}</w:hdr>`,
        "word/footnotes.xml": `<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:footnote w:id="2">${p(run(t("note ")) + from("f", "moved") + ins(run(t("in"))))}</w:footnote></w:footnotes>`,
      },
      [["h", "header", "header1.xml"], ["f", "footnotes", "footnotes.xml"]],
    ),
  };

  it("brings whatever a file holds inside the rules, and counts what it cannot keep", () => {
    for (const [name, bytes] of Object.entries(WORD)) {
      const back = Agent.read(bytes, { preserveTrackedChanges: true }) as Any;
      expect(Agent.validate(back), name).toEqual([]);
      expect(Agent.validate(Agent.read(bytes)), name).toEqual([]);
      expect(JSON.stringify((Agent.read(bytes) as Any).blocks), name).not.toContain('"revision"');
    }
    const move = Agent.read(WORD["a move, one without its pair, one whose texts differ"]!, { preserveTrackedChanges: true }) as Any;
    expect(move.blocks[0].runs[1].revision.moveFrom.name).toBe("move1");
    expect(move.blocks[2].runs[0].revision).toHaveProperty("delete");
    expect(move.unrepresented).toEqual([{ where: "/blocks", kind: "tracked-change", count: 3 }]);
    const chain = Agent.read(WORD["deleted marks in a chain, into a heading and into a list"]!) as Any;
    expect(chain.blocks.map((b: Any) => b.type)).toEqual(["heading", "list", "paragraph"]);
    expect(texts(chain.blocks)).toEqual(["abhead", "citem", "lasttail"]);
  });

  it("keeps a footnote's move ranges out of the body's", () => {
    const back = Agent.read(
      docx(
        p('<w:moveFromRangeStart w:id="1" w:name="body"/>' + run('<w:footnoteReference w:id="2"/>') + `<w:moveFrom ${a}>${run(t("text"))}</w:moveFrom><w:moveFromRangeEnd w:id="1"/>`) + p(to("body", "text")),
        {
          // Opens a range of its own under the body's id, and never closes another.
          "word/footnotes.xml": `<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:footnote w:id="2">${p('<w:moveFromRangeStart w:id="1" w:name="note"/><w:moveFromRangeEnd w:id="1"/><w:moveFromRangeStart w:id="3" w:name="note"/>' + run(t("n")))}</w:footnote></w:footnotes>`,
        },
        [["f", "footnotes", "footnotes.xml"]],
      ),
      KEEP,
    ) as Any;
    expect(back.blocks[0].runs[1]).toMatchObject({ text: "text", revision: { moveFrom: { name: "body" } } });
    expect(back.blocks[1].runs[0].revision.moveTo.name).toBe("body");
  });

  it("names a move by the range opened last, a reused id included", () => {
    const open = (id: number, name: string): string => `<w:moveFromRangeStart w:id="${id}" w:name="${name}"/>`;
    const close = (id: number): string => `<w:moveFromRangeEnd w:id="${id}"/>`;
    const moved = (s: string): string => `<w:moveFrom ${a}>${run(t(s))}</w:moveFrom>`;
    const back = Agent.read(
      docx(p(open(1, "one") + open(2, "two") + open(1, "again") + moved("a") + close(1) + moved("b") + close(2)) + p(to("again", "a")) + p(to("two", "b"))),
      KEEP,
    ) as Any;
    expect(back.blocks[0].runs.map((x: Any) => x.revision.moveFrom?.name)).toEqual(["again", "two"]);
  });

  it("reads text that was inserted and then moved away as inserted and deleted", () => {
    const back = Agent.read(docx(p(ins(from("m", "x"))) + p(to("m", "x"))), KEEP) as Any;
    expect(Agent.validate(back)).toEqual([]);
    expect(Object.keys(back.blocks[0].runs[0].revision)).toEqual(["insert", "delete"]);
    expect(Object.keys(back.blocks[1].runs[0].revision)).toEqual(["insert"]);
  });

  it("holds the borders before a change to the rules every border has", () => {
    const doc = (borders: Any): Any => ({ blocks: [para(["x"], { revision: { format: by("f", { from: { borders } }) } })] });
    const live = 'x"/></w:pBdr></w:pPr></w:pPrChange></w:pPr><w:r><w:fldChar w:fldCharType="begin"/></w:r>';
    for (const borders of [{ top: { style: live } }, { top: { style: 1 } }, { left: { width: 0 } }, { right: { color: "red" } }, { bottom: "single" }, [], "x", null]) {
      expect(Agent.validate(doc(borders)).map((e) => [e.path, e.message, e.code])).toEqual([["/blocks/0/revision/format/from", "from.borders is not a valid borders", "revision_from_invalid"]]);
      expect(() => Agent.toBytes(doc(borders))).toThrow();
      const { ok, schema, errors } = Agent.validateAndRepair(doc(borders)) as Any;
      expect(ok).toBe(true);
      expect(errors).toEqual([{ path: "/blocks/0/revision/format/from/borders", message: "dropped a from key that is not valid formatting" }]);
      expect(schema.blocks[0].revision.format.from).toEqual({});
    }
    const good = { top: { style: "double", width: 1.5, color: "#A1B2C3" }, left: {} };
    expect(Agent.validate(doc(good))).toEqual([]);
    // Past validation, the markup is still closed.
    const raw = new TextDecoder().decode(unzipSync(new DocxWriter().toBytes(doc({ top: { style: live } })))["word/document.xml"]);
    expect(raw).not.toContain("<w:fldChar");
    expect(raw).toContain('w:val="x&quot;/&gt;');
  });

  it("puts a footnote's number after all of its first paragraph's properties", () => {
    const note = { text: "", footnote: { blocks: [para(["n"], { align: "center", revision: { format: by("f", { from: { align: "right" } }) } })] } };
    const doc: Any = { blocks: [para(["x", note])] };
    const bytes = Agent.toBytes(doc);
    const footnotes = new TextDecoder().decode(unzipSync(bytes)["word/footnotes.xml"]);
    expect(isWellFormed(footnotes) && parseDom(footnotes)).toBeTruthy();
    expect(footnotes).toContain('<w:jc w:val="right"/></w:pPr></w:pPrChange></w:pPr><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/>');
    const back = Agent.read(bytes, KEEP) as Any;
    expect(back.blocks[0].runs[1].footnote.blocks[0]).toMatchObject({ align: "center", runs: [{ text: "n" }], revision: { format: { from: { align: "right" } } } });
  });

  it("drops an old format the model does not take, so what is read validates", () => {
    const back = Agent.read(docx(p(run(t("A"), `<w:rPrChange ${a}><w:rPr><w:b/><w:sz w:val="0"/></w:rPr></w:rPrChange>`))), KEEP) as Any;
    expect(Agent.validate(back)).toEqual([]);
    expect(back.blocks[0].runs[0].revision.format.from).toEqual({ bold: true });
    expect(back.unrepresented).toEqual([{ where: "/blocks", kind: "tracked-change", count: 1 }]);
  });

  it("joins a paragraph whose mark was moved away, and drops an empty one whose mark is deleted", () => {
    const moved = '<w:rPr><w:moveFrom w:id="9" w:author="Ann"/></w:rPr>';
    const item = `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>${moved}`;
    const back = Agent.read(docx(p(from("m", "gone"), item) + words("b") + p("", gone) + words("c"))) as Any;
    expect(back.blocks).toEqual([para(["b"]), para(["c"])]);
  });

  const BAD: Record<string, Any> = {
    "not objects, unknown kinds and keys": {
      blocks: [para([r("a", "yes"), r("b", { typed: by("a") }), r("c", { insert: [1] }), r("d", { insert: by("d", { who: 1, name: "n" }) }), r("e", { moveTo: by("e") })], { revision: [1] }), para(["x"], { revision: { moveTo: by("z"), format: by("y", { from: [1] }) } }), { type: "list", items: [{ runs: [{ text: "i" }], revision: { format: by("q", { from: {} }) } }] }],
    },
    "authors, dates and ids to repair": { blocks: [para([r("a", { insert: { author: " Ann ", date: "2026-13-01T00:00:00Z", extra: 1 } }), r("b", { delete: by("r1") }), r("c", { format: by("f", { from: { bold: 1, italic: true, link: "x" } }) })])] },
    combinations: {
      blocks: [para([r("a", { insert: by("a"), moveTo: by("b", { name: "m" }) }), r("b", { delete: by("c"), moveFrom: by("d", { name: "m" }) }), r("c", { insert: by("e"), moveFrom: by("f", { name: "n" }) }), { text: "", footnote: { blocks: [para([r("q", { moveTo: by("h", { name: "o" }) })])] }, revision: { format: by("g", { from: {} }) } }, r("", { insert: by("i") })]), para([], { revision: { insert: by("j") } })],
    },
    ranges: { blocks: [para([r("a", { insert: by("a") }), "gap", r("b", { insert: by("a") }), r("c", { insert: by("a") }), r("d", { insert: by("b"), delete: by("c") }), r("e", { delete: by("c") }), r("f", { delete: by("k") }), r("g", { delete: by("k") }, { link: "https://example.com/" })]), para([r("h", { insert: by("a", { author: "Bo" }) })], { revision: { insert: by("k") } })] },
    moves: { blocks: [para([r("a", { moveFrom: by("a", { name: "m" }) }), "gap", r("b", { moveFrom: by("b", { name: "m" }) }), r("ab", { moveTo: by("c", { name: "m" }) }), r("z", { moveTo: by("d", { name: "lone" }) })])] },
    "in a band and a text box": {
      page: { header: { blocks: [para([r("h", { insert: by("a") })], { revision: { insert: by("b") } })] } },
      blocks: [{ type: "shape", widthPx: 200, heightPx: 90, blocks: [para([r("in", { insert: by("c") }), r("out", { delete: by("d") })]), para(["joined"], { revision: { delete: by("e") } }), para(["last"])] }],
    },
  };

  it.skipIf(!PHP_READY)("writes PHP's files", () => sameFiles([{ name: "every kind", doc: EVERY, read: { preserveTrackedChanges: true } }, { name: "every kind, accepted", doc: { blocks: EVERY.blocks.filter((_: Any, i: number) => i !== 6 && i !== 5) } }]));
  it.skipIf(!PHP_READY)("keeps what PHP keeps, and accepts what it accepts", () => {
    const every = Object.entries(WORD);
    sameReads(every.map(([name, bytes]) => ({ name, bytes, options: { preserveTrackedChanges: true } })));
    sameReads(every.filter(([name]) => name !== "a move range between paragraphs").map(([name, bytes]) => ({ name: `default: ${name}`, bytes })));
  });
  it.skipIf(!PHP_READY)("refuses and repairs what PHP does", () => sameVerdicts(Object.entries({ ...BAD, good: EVERY }).map(([name, doc]) => ({ name, doc })), /revision/));
  it.skipIf(!PHP_READY)("describes tracked changes in PHP's words", () => {
    const line = (s: string): string | undefined => s.split("\n").find((l) => l.startsWith("Tracked changes"));
    expect(line(Agent.describe(EVERY))).toBe(line(askPhp([{ say: EVERY }])[0].describe));
  });
});
