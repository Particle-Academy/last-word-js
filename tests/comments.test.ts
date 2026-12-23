import { describe, expect, it } from "vitest";
import { Agent, Comments, unzipSync } from "../src";
import { PHP_READY, sameFiles, sameReads, sameVerdicts } from "./support/php-engine";
import { NS, docx, run as rawRun, t } from "./support/docx";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

const para = (...runs: Any[]): Any => ({ type: "paragraph", runs: runs.map((r) => (typeof r === "string" ? { text: r } : r)) });
const on = (text: string, ...comments: string[]): Any => ({ text, comments });
const comment = (id: string, more: Any = {}): Any => ({ id, author: "Ann Reviewer", text: `about ${id}`, ...more });
const part = (doc: Any, name: string): string => Buffer.from(unzipSync(Agent.toBytes(doc))[name] ?? new Uint8Array()).toString("utf8");
const codes = (doc: Any): (string | undefined)[] => Agent.validate(doc).map((e) => e.code);
const char = (...points: number[]): string => String.fromCodePoint(...points);

const THREAD: Any = {
  blocks: [
    para("Revenue grew ", on("18%", "c1"), " on the prior year.", on("", "c3")),
    { type: "list", items: [{ runs: [on("one", "c4")], children: [{ runs: [on("two", "c4", "c5")] }] }] },
    { type: "table", rows: [{ cells: [{ blocks: [para(on("cell", "c5"))] }, { blocks: [para({ text: "", footnote: { blocks: [para("note")] }, comments: ["c5"] })] }] }] },
    para({ text: "linked", link: "https://example.com/", bookmark: "here", comments: ["c6"] }, { text: "3", field: "{page}", comments: ["c6"] }),
  ],
  comments: [
    comment("c1", { initials: "AR", date: "2026-11-21T09:30:00Z", text: 'Is "this" <audited> & signed?' }),
    comment("c2", { author: "Bo Editor", text: "Yes, FY2026.", replyTo: "c1", done: true }),
    comment("c3", { text: "Add the source.\nSecond\tparagraph.\n" }),
    comment("c4"),
    comment("c5", { done: true }),
    comment("c6"),
  ],
};

describe("review comments", () => {
  it("writes the parts, the markers and the threads, and reads them back as they were", () => {
    expect(Agent.validate(THREAD)).toEqual([]);
    const body = part(THREAD, "word/document.xml");
    expect(body).toContain('<w:commentRangeStart w:id="0"/><w:commentRangeStart w:id="1"/><w:r><w:t xml:space="preserve">18%</w:t></w:r><w:commentRangeEnd w:id="0"/><w:commentRangeEnd w:id="1"/>');
    expect(part(THREAD, "word/comments.xml")).toContain("Is &quot;this&quot; &lt;audited&gt; &amp; signed?");
    expect(part(THREAD, "word/commentsExtended.xml")).toContain('<w15:commentEx w15:paraId="00000002" w15:paraIdParent="00000001" w15:done="1"/>');
    const read = Agent.read(Agent.toBytes(THREAD)) as Any;
    expect(read.comments).toEqual(THREAD.comments);
    expect(read.blocks[0].runs).toEqual(THREAD.blocks[0].runs);
    expect(Agent.describe(read)).toContain("Comments: 6 (1 reply, 2 done)");
    expect(part(read, "word/document.xml")).toBe(body);
  });

  it("writes no comment part, style or relationship without a comment, and no extended part for plain ones", () => {
    const names = (doc: Any): string[] => Object.keys(unzipSync(Agent.toBytes(doc)));
    expect(names({ blocks: [para("x")] }).filter((n) => n.includes("comment"))).toEqual([]);
    expect(part({ blocks: [para("x")] }, "word/styles.xml")).not.toContain("Comment");
    expect(names({ blocks: [para(on("x", "c1"))], comments: [comment("c1")] }).filter((n) => n.includes("comment"))).toEqual(["word/comments.xml"]);
  });

  it("refuses each mistake with its code", () => {
    const one = (more: Any): Any => ({ blocks: [para(on("x", "c1"))], comments: [comment("c1", more)] });
    expect(codes(one({}))).toEqual([]);
    expect(codes(one({ extra: 1 }))).toEqual(["comment_invalid"]);
    expect(codes(one({ date: "2026-02-30T09:30:00Z" }))).toEqual(["comment_date_invalid"]);
    expect(codes(one({ author: `Ann${char(0x202e)}nnA` }))).toEqual(["comment_author_invalid"]);
    expect(codes(one({ author: ` Ann` }))).toEqual(["comment_author_invalid"]);
    expect(codes(one({ text: `a${char(0)}` }))).toEqual(["comment_text_invalid"]);
    expect(codes(one({ text: "x".repeat(Comments.MAX_TEXT + 1) }))).toEqual(["comment_text_too_long"]);
    expect(codes({ blocks: [para(on("a", "c1"), "gap", on("b", "c1"))], comments: [comment("c1")] })).toEqual(["comment_range_broken"]);
    expect(codes({ blocks: [para("a")], comments: [comment("c1")] })).toEqual(["comment_unanchored"]);
    expect(codes({ blocks: [para(on("a", "c9"))] })).toEqual(["comment_unknown"]);
    expect(codes({ blocks: [para("a")], page: { header: { blocks: [para(on("h", "c1"))] } }, comments: [comment("c1")] })).toEqual(["comment_outside_body", "comment_unanchored"]);
  });

  it("trims a name of a hundred thousand spaces at once", () => {
    const started = performance.now();
    expect(Comments.cleanName(" ".repeat(100000) + "a" + " ".repeat(100000) + "b", 255)).toBe("a");
    expect(performance.now() - started).toBeLessThan(1000);
  });

  const run = (text: string): string => rawRun(t(text));
  const EXTENDED = "http://schemas.microsoft.com/office/2011/relationships/commentsExtended";
  const word = (body: string, comments: string, extended?: string): Uint8Array =>
    docx(
      body,
      { "word/comments.xml": `<w:comments ${NS}>${comments}</w:comments>`, ...(extended === undefined ? {} : { "word/commentsExtended.xml": `<w15:commentsEx ${NS}>${extended}</w15:commentsEx>` }) },
      [["rIdC", "comments", "comments.xml"], ...(extended === undefined ? [] : [["rIdE", EXTENDED, "commentsExtended.xml"] as [string, string, string]])],
    );
  const c = (id: number | string, text = "t", more = 'w:author="Ann"', para = ""): string => `<w:comment w:id="${id}" ${more}><w:p${para}><w:r><w:t>${text}</w:t></w:r></w:p></w:comment>`;
  const start = (id: number): string => `<w:commentRangeStart w:id="${id}"/>`;
  const end = (id: number): string => `<w:commentRangeEnd w:id="${id}"/>`;
  const ref = (id: number): string => `<w:r><w:commentReference w:id="${id}"/></w:r>`;
  const wp = (inner: string): string => `<w:p>${inner}</w:p>`;
  const WORD: Record<string, Uint8Array> = {
    "a range over paragraphs, closed late": word(wp(run("a") + start(7) + run("b")) + wp(run("c") + end(7) + ref(7) + run("d")), c(7)),
    "no end: closed at the reference": word(wp(start(1) + run("a") + ref(1) + run("b")), c(1)),
    "never closed: dropped and counted": word(wp(start(1) + run("a")) + wp(run("b")), c(1)),
    "a reference alone, twice, and one to nothing": word(wp(run("a") + ref(1) + ref(1) + ref(9) + run("b")), c(1) + c(1, "again")),
    "an empty range": word(wp(run("a") + start(1) + end(1) + ref(1)), c(1)),
    "names and dates cleaned": word(wp(start(1) + run("a") + end(1) + ref(1) + start(2) + run("b") + end(2)), c(1, "x", `w:author=" A${char(0x202e)}nn " w:initials="${char(0x200b)}" w:date="yesterday"`) + c(2, "y", 'w:author="" w:date="2026-01-02T03:04:05"')),
    "a text cut at the cap": word(wp(start(1) + run("a") + end(1)), c(1, "x".repeat(Comments.MAX_TEXT + 5))),
    "threads three deep, a loop and a parent that is not there": word(
      wp([1, 2, 3, 4, 5, 6].map((i) => start(i) + run(`w${i}`) + end(i) + ref(i)).join("")),
      [1, 2, 3, 4, 5, 6].map((i) => c(i, `t${i}`, 'w:author="Ann"', ` w14:paraId="0000000A${i}"`)).join(""),
      `<w15:commentEx w15:paraId="0000000a1" w15:done="1"/><w15:commentEx w15:paraId="0000000A2" w15:paraIdParent="0000000A1"/><w15:commentEx w15:paraId="0000000A3" w15:paraIdParent="0000000A2" w15:done="true"/>` +
        `<w15:commentEx w15:paraId="0000000A4" w15:paraIdParent="0000000A5"/><w15:commentEx w15:paraId="0000000A5" w15:paraIdParent="0000000A4"/><w15:commentEx w15:paraId="0000000A6" w15:paraIdParent="FFFFFFFF"/>`,
    ),
    "forty deep: only as many as a run may carry": word(wp(Array.from({ length: 40 }, (_, i) => start(i)).join("") + run("a") + Array.from({ length: 40 }, (_, i) => end(i) + ref(i)).join("")), Array.from({ length: 40 }, (_, i) => c(i)).join("")),
  };

  it("reads the ranges and points Word and others write, and reports what it drops", () => {
    const read = (name: string): Any => Agent.read(WORD[name]!);
    expect(read("a range over paragraphs, closed late").blocks.map((b: Any) => b.runs)).toEqual([[{ text: "a" }, on("b", "c1")], [on("c", "c1"), { text: "d" }]]);
    const dropped = read("never closed: dropped and counted");
    expect(dropped.comments).toBeUndefined();
    expect(dropped.unrepresented).toEqual([{ where: "/comments", kind: "comment", count: 1 }]);
    const threads = read("threads three deep, a loop and a parent that is not there");
    expect(threads.comments.map((x: Any) => x.replyTo)).toEqual([undefined, "c1", "c1", undefined, undefined, undefined]);
    expect(threads.comments.map((x: Any) => x.done)).toEqual([true, undefined, true, undefined, undefined, undefined]);
    for (const [name, bytes] of Object.entries(WORD)) expect(Agent.validate(Agent.read(bytes)), name).toEqual([]);
  });

  const BAD: Record<string, Any> = {
    "a list that is not one": { blocks: [para("a")], comments: "c1" },
    "comments that are not objects": { blocks: [para("a")], comments: ["c1", {}, null, { id: "c1" }] },
    "ids, names and texts": {
      blocks: [para(on("a", "c1", "c2"))],
      comments: [comment("c1", { author: `${char(0x200b)} Ann ` }), comment("c1"), comment("-x"), comment("c2", { initials: char(0x2060), text: 5, done: "yes", date: 5 }), comment("c3", { author: "" })],
    },
    "replies": { blocks: [para(on("a", "c1", "c2"))], comments: [comment("c1"), comment("c2", { replyTo: "c1" }), comment("c3", { replyTo: "c2" }), comment("c4", { replyTo: "c4" }), comment("c5", { replyTo: "c9" })] },
    "anchors": {
      blocks: [para({ text: "a", comments: "c1" }, on("b", "c1", "c1"), on("c", "c1", "zz", "<no>"), { text: "d", comments: [5] }), { type: "shape", widthPx: 90, heightPx: 90, blocks: [para(on("box", "c1"))] }, para({ text: "", footnote: { blocks: [para(on("n", "c1"))] } }, on("e", "c1"))],
      page: { footer: { blocks: [para(on("f", "c2"))] } },
      comments: [comment("c1"), comment("c2"), comment("c3", { replyTo: "c2" })],
    },
    "too many on a run": { blocks: [para({ text: "a", comments: Array.from({ length: 33 }, (_, i) => `k${i}`) })], comments: Array.from({ length: 33 }, (_, i) => comment(`k${i}`)) },
  };

  it.skipIf(!PHP_READY)("writes PHP's files", () => sameFiles([{ name: "threads, points, lists, cells, footnotes", doc: THREAD }]));
  it.skipIf(!PHP_READY)("reads what PHP reads", () => sameReads(Object.entries(WORD).map(([name, bytes]) => ({ name, bytes }))));
  it.skipIf(!PHP_READY)("refuses and repairs what PHP does", () => sameVerdicts(Object.entries({ ...BAD, good: THREAD }).map(([name, doc]) => ({ name, doc })), /comments/));
});
