import { describe, expect, it } from "vitest";
import { Agent, unzipSync } from "../src";
import { PHP_READY, sameFiles, sameReads, sameVerdicts } from "./support/php-engine";
import { docx, p, run, t, words } from "./support/docx";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

const para = (text: string): Any => ({ type: "paragraph", runs: [{ text }] });
const brk = (page: Any): Any => ({ type: "pageBreak", page });
const xml = (doc: Any): string => Buffer.from(unzipSync(Agent.toBytes(doc))["word/document.xml"]!).toString("utf8");
const LETTER = `<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>`;
const IMAGE = { type: "image", src: "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==", widthPx: 10, heightPx: 10 };

const NEWSLETTER = {
  blocks: [
    { type: "heading", level: 1, runs: [{ text: "The Quarterly" }] },
    brk({ start: "continuous", columns: { count: 3, space: 12, separator: true } }),
    para("First story."),
    { type: "columnBreak" },
    para("Second story."),
    { type: "table", rows: [{ cells: [{ blocks: [para("a")] }, { blocks: [para("b")] }] }] },
    { type: "chart", option: { xAxis: { data: ["a"] }, series: [{ type: "bar", data: [1] }] } },
    brk({ start: "continuous", columns: { count: 1 } }),
    para("Back to one column."),
  ],
};
const GOOD: Record<string, Any> = {
  newsletter: NEWSLETTER,
  "on the document, inherited, then dropped": { page: { columns: { count: 2 } }, blocks: [para("a"), brk({ orientation: "landscape" }), para("b"), brk({ columns: { count: 1 } }), para("c")] },
  "unequal, one gap": { page: { columns: { count: 2, widths: [312, 138], space: 18 } }, blocks: [para("a")] },
  "unequal, a gap each": { page: { columns: { count: 3, widths: [100, 100.5, 200], spaces: [10, 20], separator: true } }, blocks: [para("a")] },
  "a break to a new page, said aloud": { blocks: [para("a"), brk({ start: "nextPage", margins: { left: 36 } }), para("b")] },
};
const page = (columns: Any, more: Any = {}): Any => ({ page: { ...more, columns }, blocks: [para("a")] });
const BAD: Record<string, [Any, string]> = {
  "not an object": [page("two"), "columns_invalid"],
  "an unknown key": [page({ count: 2, "<b>": 1 }), "columns_invalid"],
  "no count": [page({ space: 3 }), "columns_invalid"],
  "a count in words": [page({ count: "3" }), "columns_invalid"],
  "one column with a gap": [page({ count: 1, space: 3 }), "columns_invalid"],
  "46 columns": [page({ count: 46 }), "columns_count_exceeded"],
  "a negative gap": [page({ count: 2, space: -1 }), "columns_space_invalid"],
  "a gap in words": [page({ count: 2, space: "wide" }), "columns_space_invalid"],
  "a separator in words": [page({ count: 2, separator: "yes" }), "columns_invalid"],
  "spaces without widths": [page({ count: 2, spaces: [3] }), "columns_invalid"],
  "space and spaces": [page({ count: 2, widths: [100, 100], space: 1, spaces: [3] }), "columns_invalid"],
  "too few widths": [page({ count: 3, widths: [100, 100] }), "columns_width_invalid"],
  "a sliver": [page({ count: 2, widths: [17.9, 100] }), "columns_width_invalid"],
  "one twip too wide": [page({ count: 2, widths: [216.04, 216] }), "columns_too_wide"],
  "45 on Letter": [page({ count: 45, separator: true }), "columns_too_wide"],
  "margins past the page": [page({ count: 2 }, { margins: { left: 400, right: 400 } }), "columns_too_wide"],
  "landscape widths on portrait": [{ page: { orientation: "landscape", columns: { count: 2, widths: [300, 300] } }, blocks: [para("a"), brk({ orientation: "portrait" })] }, "columns_too_wide"],
  "start on the document": [{ page: { start: "continuous" }, blocks: [] }, "section_start_invalid"],
  "an odd page start": [{ blocks: [para("a"), brk({ start: "oddPage" })] }, "section_start_invalid"],
  "a continuous break that turns the page": [{ blocks: [para("a"), brk({ start: "continuous", orientation: "landscape", header: { left: "x" } })] }, "section_continuous_invalid"],
  "a break in one column": [{ blocks: [para("a"), { type: "columnBreak" }, para("b")] }, "column_break_outside_columns"],
  "a break in a quote": [{ page: { columns: { count: 2 } }, blocks: [{ type: "quote", blocks: [{ type: "columnBreak" }, para("q")] }] }, "column_break_nested"],
};
const NEAR_MISS = { blocks: [para("a"), { type: "pageBreak", start: "continuous", columns: { count: 2 } }, para("b")] };

const sect = (cols: string, type = ""): string => `<w:sectPr>${type ? `<w:type w:val="${type}"/>` : ""}${LETTER}${cols}</w:sectPr>`;
const TWO = `<w:cols w:num="2" w:space="720"/>`;
const mid = run(`${t("Before")}<w:br w:type="column"/>${t("After")}`);
const FILES: Record<string, string> = {
  "Word's unequal columns, no w:num": words("a") + sect(`<w:cols w:space="720" w:equalWidth="0"><w:col w:w="6000" w:space="720"/><w:col w:w="2640"/></w:cols>`),
  "gaps that differ": words("a") + sect(`<w:cols w:num="3" w:equalWidth="0"><w:col w:w="2000" w:space="200"/><w:col w:w="2000" w:space="400"/><w:col w:w="2000"/></w:cols>`),
  "99 columns": words("a") + sect(`<w:cols w:num="99"/>`),
  "a number too long": words("a") + sect(`<w:cols w:num="99999999999999999999"/>`),
  "not a number": words("a") + sect(`<w:cols w:num="abc"/>`),
  "a zero width": words("a") + sect(`<w:cols w:num="2" w:equalWidth="0"><w:col w:w="0"/><w:col w:w="4000"/></w:cols>`),
  "too few w:col": words("a") + sect(`<w:cols w:num="3" w:equalWidth="0"><w:col w:w="3000"/><w:col w:w="3000"/></w:cols>`),
  "46 w:col": words("a") + sect(`<w:cols w:equalWidth="0">${`<w:col w:w="400"/>`.repeat(46)}</w:cols>`),
  "a gap wider than the page": words("a") + sect(`<w:cols w:num="2" w:space="99999"/>`),
  "a column break mid-paragraph": p(mid) + sect(TWO),
  "a heading that splits": p(mid, `<w:pStyle w:val="Heading2"/>`) + sect(TWO),
  "two breaks and a page break": p(run(`<w:br w:type="column"/><w:br w:type="column"/><w:br w:type="page"/>`)) + words("a") + sect(TWO),
  "a column break in one column": p(mid) + sect(""),
  "a column break in a list, a cell and a quote":
    p(mid, `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>`) + `<w:tbl><w:tblGrid><w:gridCol w:w="4320"/></w:tblGrid><w:tr><w:tc>${p(mid)}</w:tc></w:tr></w:tbl>` + p(mid, `<w:pStyle w:val="Quote"/>`) + sect(TWO),
  "a continuous section that also changes a margin": p(run(t("a")), sect("")) + words("b") + sect(TWO, "continuous").replace('w:top="1440"', 'w:top="720"'),
  "a continuous section on other paper": p(run(t("a")), sect(TWO)) + words("b") + sect("", "continuous").replace('w:w="12240" w:h="15840"', 'w:w="15840" w:h="12240" w:orient="landscape"'),
  "an even page": p(run(t("a")), sect("")) + words("b") + sect(TWO, "evenPage"),
};

describe("text columns", () => {
  it("writes w:cols, the continuous type and the column break, and reads the same model", () => {
    for (const [name, doc] of Object.entries(GOOD)) {
      expect(Agent.validate(doc), name).toEqual([]);
      const read = Agent.read(Agent.toBytes(doc));
      expect(Buffer.from(Agent.toBytes(read)).equals(Buffer.from(Agent.toBytes(doc))), name).toBe(true);
    }
    expect(Agent.read(Agent.toBytes(NEWSLETTER)).blocks).toEqual(NEWSLETTER.blocks.map((b) => (b.type === "chart" ? expect.anything() : b)));
    expect(xml(NEWSLETTER)).toContain(`<w:type w:val="continuous"/>${LETTER}<w:cols w:num="3" w:sep="1" w:space="240"/></w:sectPr>`);
    expect(xml(NEWSLETTER)).toContain(`<w:p><w:r><w:br w:type="column"/></w:r></w:p>`);
    expect(xml(GOOD["unequal, one gap"])).toContain(`<w:cols w:num="2" w:space="360" w:equalWidth="0"><w:col w:w="6240" w:space="360"/><w:col w:w="2760"/></w:cols>`);
  });

  it("lays tables and charts out against the narrowest column", () => {
    expect(xml(NEWSLETTER)).toContain(`<w:tblGrid><w:gridCol w:w="1480"/><w:gridCol w:w="1480"/></w:tblGrid>`);
    expect(xml(NEWSLETTER)).toContain(`<wp:extent cx="${2960 * 635}"`);
  });

  it("refuses what the page cannot hold, with a code, and repairs it to a valid document", () => {
    for (const [name, [doc, code]] of Object.entries(BAD)) {
      expect(Agent.validate(doc).map((e) => e.code), name).toContain(code);
      const repaired = Agent.validateAndRepair(doc);
      expect(repaired.ok, name).toBe(true);
      if (JSON.stringify(doc).includes('"text":"a"')) expect(JSON.stringify(repaired.schema), name).toContain('"text":"a"');
    }
    expect(Agent.validateAndRepair(NEAR_MISS).schema.blocks).toEqual([para("a"), brk({ columns: { count: 2 }, start: "continuous" }), para("b")]);
  });

  it("splits a body paragraph at a column break, and says so where it cannot", () => {
    const read = (name: string): Any => Agent.read(docx(FILES[name]!));
    expect(read("a column break mid-paragraph").blocks).toEqual([para("Before"), { type: "columnBreak" }, para("After")]);
    expect(read("a column break in one column").blocks).toEqual([para("Before\nAfter")]);
    expect(read("a column break in one column").unrepresented).toEqual([{ where: "/blocks", kind: "layout-not-preserved", count: 1 }]);
    for (const [name, body] of Object.entries(FILES)) expect(Agent.validate(Agent.read(docx(body))), name).toEqual([]);
  });

  it("looks at no more w:col than the model can hold", () => {
    const read = Agent.read(docx(words("a") + sect(`<w:cols w:equalWidth="0">${`<w:col w:w="100"/>`.repeat(100000)}</w:cols>`))) as Any;
    expect(read.page).toBeUndefined();
    expect(read.unrepresented).toEqual([{ where: "/page", kind: "layout-not-preserved", count: 1 }]);
  });

  it("describe() names them, markdown drops the breaks", () => {
    expect(Agent.describe(NEWSLETTER)).toContain("Columns: 1, 3, 1 (by stretch); column breaks: 1; continuous breaks: 2");
    expect(Agent.describe({ blocks: [para("a")] })).not.toContain("Columns:");
    expect(Agent.toMarkdown({ page: { columns: { count: 2 } }, blocks: [para("a"), { type: "columnBreak" }, para("b")] })).toBe("a\n\nb\n");
  });

  it.skipIf(!PHP_READY)("is PHP's: the files, the reads, the codes, messages and repairs", () => {
    sameFiles([
      ...Object.entries(GOOD).map(([name, doc]) => ({ name, doc })),
      { name: "an image in a column", doc: page({ count: 2 }, { header: { blocks: [IMAGE] } }) },
    ]);
    sameReads(Object.entries(FILES).map(([name, body]) => ({ name, bytes: docx(body) })));
    sameVerdicts([...Object.entries(BAD).map(([name, [doc]]) => ({ name, doc })), { name: "near miss", doc: NEAR_MISS }]);
  });
});
