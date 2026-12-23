import { describe, expect, it } from "vitest";
import { Agent, Shapes, unzipSync } from "../src";
import { PHP_READY, sameFiles, sameReads, sameVerdicts } from "./support/php-engine";
import { docx, p, run, t, words } from "./support/docx";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

const para = (...runs: Any[]): Any => ({ type: "paragraph", runs: runs.map((r) => (typeof r === "string" ? { text: r } : r)) });
const box = (blocks: Any[] | undefined, more: Any = {}): Any => ({ type: "shape", widthPx: 240, heightPx: 96, ...(blocks ? { blocks } : {}), ...more });
const table = (...blocks: Any[]): Any => ({ type: "table", rows: [{ cells: [{ blocks }] }] });
const xml = (doc: Any): string => Buffer.from(unzipSync(Agent.toBytes(doc))["word/document.xml"]!).toString("utf8");

const SIDEBAR = box([{ type: "heading", level: 3, runs: [{ text: "Key & figures" }] }, { type: "list", items: [{ runs: [{ text: "up" }] }] }, table(para("cell"))], {
  geometry: "roundRect",
  fill: "#f3f6fa",
  outline: { color: "#1F6FEB", width: 1.5, style: "dashed" },
  anchor: { horizontal: { relativeTo: "margin", align: "right" }, vertical: { offset: -12.345 }, wrap: "tight", allowOverlap: false },
  verticalAlign: "middle",
  alt: 'A "side" bar',
});
const GOOD: Record<string, Any> = {
  "a sidebar": { blocks: [para("Beside"), SIDEBAR, para("After")] },
  "shapes without text": {
    blocks: [
      box(undefined),
      box(undefined, { geometry: "line", heightPx: 0, flipV: true, flipH: true, outline: { width: 2, headEnd: "oval", tailEnd: "triangle", style: "dotted" } }),
      box(undefined, { geometry: "star5", outline: { style: "none" }, fill: "#ABCDEF" }),
    ],
  },
  "every wrap": { blocks: Anchors() },
  "an empty text box, one ending in a table, and links and footnotes about": {
    blocks: [box([]), box([para("a"), table(para("b"))], { verticalAlign: "bottom" }), box([para({ text: "x", link: "https://example.com/" })]), para("n", { text: "", footnote: { blocks: [para("note")] } })],
  },
  "in a quote and a cell": { blocks: [{ type: "quote", blocks: [box([para("q")])] }, table(box([para("c")]), para("d"))] },
};
function Anchors(): Any[] {
  return ["square", "tight", "through", "topAndBottom", "behind", "inFront"].map((wrap, i) => box([para(wrap)], { anchor: { wrap, vertical: { relativeTo: "page", offset: i * 10.1 } } })).concat(box(undefined, { anchor: {} }));
}

const BAD: Record<string, Any> = {
  "wrong keys": {
    blocks: [
      box(undefined, { geometry: "blob", fill: "red", outline: { color: "x", width: 0, style: "wavy", headEnd: "blunt", extra: 1 }, flipH: 1, alt: 5, verticalAlign: "top" }),
      box(undefined, { outline: "thick", alt: ["x"], widthPx: "300", heightPx: -1 }),
      { type: "shape" },
      box(undefined, { widthPx: 0 }),
      box(undefined, { geometry: "line", widthPx: 0, heightPx: 0 }),
      box(undefined, { widthPx: 5000, outline: { width: 500 } }),
    ],
  },
  "wrong anchors": {
    blocks: [
      "right",
      [1],
      { wrap: "around", allowOverlap: "yes", z: 1, horizontal: "left", vertical: { align: "top" } },
      { horizontal: { relativeTo: "moon", offset: "12", align: "left", q: 1, r: 2 }, vertical: { relativeTo: "page", align: "left" } },
      { horizontal: { offset: 99999 }, vertical: { offset: null } },
    ].map((anchor) => box(undefined, { anchor })),
  },
  "text on a line, and blocks that are not a list": {
    blocks: [box([para("words")], { geometry: "line", heightPx: 0 }), box("just text" as Any), box(para("one") as Any), box(7 as Any), box(null as Any)],
  },
  "what a box refuses": {
    blocks: [
      box([
        para("a", { text: "b", bookmark: "b" }, { text: "", footnote: { blocks: [para("noted")] } }),
        { type: "pageBreak" },
        { type: "toc" },
        { type: "columnBreak" },
        { type: "chart", option: { series: [{ type: "bar", data: [1] }] } },
        box([para("inner"), box([para("innermost")])]),
        { type: "quote", blocks: [{ type: "pageBreak" }, box([para("quoted")])] },
        table({ type: "pageBreak" }, para("kept")),
        { type: "list", items: [{ runs: [{ text: "i", bookmark: "i" }], children: [{ runs: [{ text: "", footnote: "short" }] }] }] },
      ]),
      para("after"),
    ],
  },
  "a shape where none goes": {
    page: { header: { blocks: [box([para("head"), box([para("er")])])] } },
    blocks: [para("n", { text: "", footnote: { blocks: [box([para("foot")]), { type: "quote", blocks: [box([para("note")])] }] } })],
  },
  "too many blocks and too much text": {
    blocks: [box(Array.from({ length: 502 }, (_, i) => para(`${i}`))), box([para("é".repeat(32768)), para("😀")]), box([para("x".repeat(40000))])],
  },
  "too many shapes": { blocks: Array.from({ length: 1002 }, (_, i) => box([para(`${i}`)])) },
};

const WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
interface Drawn { spPr?: string; after?: string; content?: string | null; anchor?: string; attrs?: string; extent?: string }
const drawing = ({ spPr = '<a:prstGeom prst="rect"/><a:ln/>', after = "", content = words("in"), anchor, attrs = "", extent = '<wp:extent cx="952500" cy="476250"/>' }: Drawn = {}): string => {
  const wsp = `<wps:wsp><wps:spPr>${spPr}</wps:spPr>${after}${content === null ? "" : `<wps:txbx><w:txbxContent>${content}</w:txbxContent></wps:txbx>`}</wps:wsp>`;
  const inner = `${extent}<wp:docPr id="1" name="x" descr="alt"/><a:graphic><a:graphicData uri="${WPS}">${wsp}</a:graphicData></a:graphic>`;
  return anchor === undefined ? `<w:drawing><wp:inline>${inner}</wp:inline></w:drawing>` : `<w:drawing><wp:anchor ${attrs}>${anchor}${inner}</wp:anchor></w:drawing>`;
};
const vml = (shape: string): string => `<w:pict>${shape}</w:pict>`;
const alternate = (choice: string, fallback: string, requires = "wps"): string => `<mc:AlternateContent><mc:Choice Requires="${requires}">${choice}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`;
const place = (h: string, v: string, wrap = "<wp:wrapSquare/>"): string => `<wp:positionH ${h}</wp:positionH><wp:positionV ${v}</wp:positionV>${wrap}`;
const COLUMN = 'relativeFrom="column"><wp:posOffset>12700</wp:posOffset>';
const PARAGRAPH = 'relativeFrom="paragraph"><wp:posOffset>-6350</wp:posOffset>';
const NOTES = {
  "word/footnotes.xml": `<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:footnote w:id="1">${words("noted")}</w:footnote></w:footnotes>`,
};

const FILES: Record<string, string> = {
  "one branch of alternate content": p(run(alternate(drawing(), vml(`<v:rect><v:textbox><w:txbxContent>${words("again")}</w:txbxContent></v:textbox></v:rect>`)))),
  "the VML fallback": p(run(alternate("<w:t>no</w:t>", vml(`<v:roundrect style="position:absolute;margin-left:1in;margin-top:-9pt;width:100pt;height:50.255pt;z-index:-5" fillcolor="#fa0" strokecolor="#123456" strokeweight="2pt" alt="v"><v:textbox><w:txbxContent>${words("vml")}</w:txbxContent></v:textbox></v:roundrect>`), "wpg"))),
  "VML's other shapes": p(
    run(vml('<v:line from="0,0" to="72pt,1cm" stroked="t"/>')) + run(vml('<v:line from="5pt" to="5pt"/>')) + run(vml('<v:oval filled="f" stroked="FALSE" style="width:10mm;height:junk"/>')) +
      run(vml('<v:shape style="width:10pt;height:10pt;position:absolute;mso-position-horizontal:right;mso-position-horizontal-relative:left-margin-area;mso-position-vertical:top;mso-position-vertical-relative:text" o:allowoverlap="f"><w10:wrap type="tight"/></v:shape>')) +
      run(vml(`<v:line from="0,0" to="9,9"><v:textbox><w:txbxContent>${words("on a line")}</w:txbxContent></v:textbox></v:line>`)) + run(t("text")),
  ),
  "colours, lines and turns the model approximates": p(
    [
      { spPr: '<a:xfrm rot="60000" flipH="1" flipV="true"/><a:prstGeom prst="cloud"/><a:solidFill><a:srgbClr val="ffee00"/></a:solidFill><a:ln w="25400"><a:solidFill><a:prstClr val="white"/></a:solidFill><a:prstDash val="lgDashDot"/><a:headEnd type="oval"/><a:tailEnd type="none"/></a:ln>' },
      { spPr: '<a:prstGeom prst="gear9"/><a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:ln w="0"><a:gradFill/></a:ln>' },
      { spPr: '<a:custGeom/><a:gradFill/><a:ln w="99999999"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:prstDash val="sysDot"/></a:ln>' },
      { spPr: '<a:prstGeom prst="rect"/>', after: '<wps:style><a:lnRef idx="2"/><a:fillRef idx="1"/></wps:style>' },
      { spPr: '<a:prstGeom prst="rect"/><a:noFill/><a:ln><a:noFill/></a:ln>', after: '<wps:bodyPr anchor="ctr"/>' },
    ].map((d) => run(drawing(d))).join(""),
  ),
  "sizes out of range or missing": p(
    [
      { extent: '<wp:extent cx="99999999999" cy="0"/>' },
      { extent: "", spPr: '<a:xfrm><a:ext cx="95250" cy="12"/></a:xfrm><a:prstGeom prst="rect"/><a:ln/>' },
      { extent: '<wp:extent cx="1e9" cy="-5"/>' },
      { extent: '<wp:extent cx="0" cy="0"/>', spPr: '<a:prstGeom prst="line"/><a:ln/>', content: null },
    ].map((d) => run(drawing(d))).join(""),
  ),
  "positions": [
    drawing({ anchor: place(COLUMN, PARAGRAPH) }),
    drawing({ anchor: place('relativeFrom="margin"><wp:align>center</wp:align>', 'relativeFrom="page"><wp:align>bottom</wp:align>', "<wp:wrapNone/>"), attrs: 'behindDoc="1" allowOverlap="0"' }),
    drawing({ anchor: place('relativeFrom="leftMargin"><wp:posOffset>junk</wp:posOffset>', 'relativeFrom="paragraph"><wp:align>top</wp:align>', "<wp:wrapNone/>") }),
    drawing({ anchor: place('relativeFrom="page"><wp:posOffset>99999999999</wp:posOffset>', 'relativeFrom="line">', "") }),
    drawing({ anchor: `<wp:simplePos x="12700" y="25400"/>${place(COLUMN, PARAGRAPH, "<wp:wrapThrough/>")}`, attrs: 'simplePos="1"' }),
    drawing({ anchor: "<wp:wrapTopAndBottom/>" }),
    drawing({ anchor: place(`relativeFrom="page">${alternate("<wp:pctPosHOffset>1</wp:pctPosHOffset>", "<wp:posOffset>12700</wp:posOffset>", "wp14")}`, PARAGRAPH) }),
  ].map((d) => p(run(d))).join(""),
  "what a box cannot hold": p(
    run(
      drawing({
        content:
          `<w:p><w:bookmarkStart w:id="1" w:name="in"/>${run(t("a"))}<w:bookmarkEnd w:id="1"/>${run('<w:footnoteReference w:id="1"/>')}${run('<w:br w:type="page"/>')}${run(drawing({ content: words("nested") }))}</w:p>` +
          `<w:tbl><w:tr><w:tc>${words("cell")}</w:tc></w:tr></w:tbl><w:p/>`,
      }),
    ),
  ) + words("after"),
  "a shape in a table cell, beside text": `<w:tbl><w:tr><w:tc>${p(run(t("a") + drawing() + t("b")))}</w:tc></w:tr></w:tbl>`,
  "a box in a chain, and a foreign graphic": p(run(drawing({ content: null, after: '<wps:linkedTxbx id="1" seq="1"/>' })) + run(drawing().split(WPS).join("urn:x"))) + words("a"),
  "a full box": p(run(drawing({ content: words("x").repeat(505) }))),
};

describe("shapes and text boxes", () => {
  it("writes a text box as a wps:wsp, floating when it has an anchor", () => {
    const written = xml({ blocks: [SIDEBAR] });
    expect(written).toContain('<a:prstGeom prst="roundRect">');
    expect(written).toContain('<wp:positionH relativeFrom="margin"><wp:align>right</wp:align></wp:positionH>');
    expect(written).toContain('descr="A &quot;side&quot; bar"');
    expect(xml({ blocks: [box([para("a")])] })).toContain("<wp:inline ");
  });

  it("round-trips the model, with the anchor in full", () => {
    const read = Agent.read(Agent.toBytes({ blocks: [SIDEBAR] })) as Any;
    expect(read.unrepresented).toBeUndefined();
    expect(read.blocks[0]).toMatchObject({ geometry: "roundRect", widthPx: 240, fill: "#F3F6FA", outline: SIDEBAR.outline, verticalAlign: "middle", alt: SIDEBAR.alt });
    expect(read.blocks[0].anchor).toEqual({
      horizontal: { relativeTo: "margin", align: "right" },
      vertical: { relativeTo: "paragraph", offset: -12.35 },
      wrap: "tight",
      allowOverlap: false,
    });
    expect(read.blocks[0].blocks.map((b: Any) => b.type)).toEqual(["heading", "list", "table"]);
  });

  it("refuses what a text box cannot hold with codes, and repair never drops the text", () => {
    const codes = Agent.validate(BAD["what a box refuses"]).map((e) => e.code);
    expect(new Set(codes)).toEqual(new Set(["shape_nested", "shape_content_refused"]));
    const { ok, schema } = Agent.validateAndRepair(BAD["what a box refuses"]);
    expect(ok).toBe(true);
    for (const word of ["inner", "innermost", "quoted", "kept", "noted", "short"]) expect(JSON.stringify(schema)).toContain(`"${word}"`);
  });

  it("writes a shape as its text where none may go, for a caller that skipped validation", () => {
    expect(Shapes.flatten([box([para("a"), box([para("b")])])])).toEqual([para("a"), para("b")]);
  });

  it("reads a hostile file of nested boxes in bounded time, and keeps its text", () => {
    let content = words("deepest");
    for (let i = 0; i < 20; i++) content = p(run(drawing({ content })));
    const read = Agent.read(docx(content)) as Any;
    expect(read.blocks).toEqual([expect.objectContaining({ type: "shape", blocks: [para("deepest")] })]);
    expect(read.unrepresented).toEqual([{ where: "/blocks", kind: "shape", count: 19 }]);

    const from = performance.now();
    Agent.read(docx(p(run(vml(`<v:rect style="${"a:b;".repeat(200000)}" strokeweight="${" ".repeat(200000)}x"/>`)))));
    expect(performance.now() - from).toBeLessThan(3000);
  });

  it("describes them and keeps their words in markdown", () => {
    const doc = { blocks: [SIDEBAR, box(undefined), para("body")] };
    expect(Agent.describe(doc)).toContain("Shapes: 2 (1 text box, 1 floating)");
    expect(Agent.toMarkdown({ blocks: [box([para("inside")]), box(undefined), para("body")] })).toBe("inside\n\nbody\n");
  });

  it.skipIf(!PHP_READY)("writes the files PHP writes, and reads them the same", () => sameFiles(Object.entries(GOOD).map(([name, doc]) => ({ name, doc }))));
  it.skipIf(!PHP_READY)("validates and repairs as PHP does", () => sameVerdicts(Object.entries({ ...GOOD, ...BAD }).map(([name, doc]) => ({ name, doc }))));
  it.skipIf(!PHP_READY)("reads Word's files as PHP does", () =>
    sameReads(Object.entries(FILES).map(([name, body]) => ({ name, bytes: docx(body, NOTES, [["rId1", "footnotes", "footnotes.xml"]]) }))),
  );
});
