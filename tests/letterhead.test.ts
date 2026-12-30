import { describe, expect, it } from "vitest";
import { Agent, TemplateException, unzipSync } from "../src";
import { PHP_READY, askPhp, b64, sameFiles, sameReads } from "./support/php-engine";
import { PNG, documentPart, hdr, letterhead, logo, rels, text, variants } from "./support/letterhead";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

const ALL = ["styles", "headers", "footers", "page"] as const;
const IMAGE = { type: "image", src: `data:image/png;base64,${b64(PNG)}`, widthPx: 100, heightPx: 50, alt: "Logo" };
const doc = (page?: Any, blocks: Any[] = [{ type: "paragraph", runs: [{ text: "Our quote" }] }]): Any => ({ ...(page ? { page } : {}), blocks });
const parts = (bytes: Uint8Array): Record<string, string> =>
  Object.fromEntries(Object.entries(unzipSync(bytes)).map(([n, d]) => [n, Buffer.from(d).toString("latin1")]));
const sectPr = (p: Record<string, string>): string => /<w:sectPr>.*<\/w:sectPr>/s.exec(p["word/document.xml"]!)![0];

/** Every document × template pair both writers must write the same. */
const WRITES: { name: string; doc: Any; options: Any }[] = [
  { name: "the look alone", doc: doc(), options: { template: letterhead() } },
  { name: "all of it", doc: doc(), options: { template: letterhead(), templateParts: ALL } },
  { name: "the section without the styles", doc: doc(), options: { template: letterhead(), templateParts: ["headers", "footers", "page"] } },
  { name: "the page alone", doc: doc({ margins: { left: 36 } }), options: { template: letterhead(), templateParts: ["page"] } },
  { name: "a named size over the template's", doc: doc({ size: "a4" }), options: { template: letterhead(variants({})), templateParts: ALL } },
  { name: "portrait over a landscape template", doc: doc({ orientation: "portrait" }), options: { template: letterhead(variants({})), templateParts: ALL } },
  { name: "first and even parts, switches off", doc: doc(), options: { template: letterhead(variants({})), templateParts: ALL } },
  { name: "first and even parts, switches on", doc: doc(), options: { template: letterhead(variants({ titlePg: true, even: true })), templateParts: ALL } },
  { name: "the document's own header", doc: doc({ header: { left: "Mine" } }), options: { template: letterhead(variants({ titlePg: true, even: true })), templateParts: ALL } },
  { name: "the document's own first footer", doc: doc({ firstFooter: { left: "One" } }), options: { template: letterhead(), templateParts: ALL } },
  { name: "its own media, links, charts beside the template's", doc: doc({ footer: { blocks: [IMAGE] } }, [IMAGE, { type: "chart", option: { xAxis: { data: ["a"] }, series: [{ type: "bar", data: [1] }] } }, { type: "paragraph", runs: [{ text: "l", link: "https://example.org/" }] }]), options: { template: letterhead(), templateParts: ALL } },
  { name: "first page only", doc: doc({ header: { left: "Later" } }), options: { template: letterhead(), templateParts: ALL, templateFirstPageOnly: true } },
  { name: "first page only, from the template's first part", doc: doc(), options: { template: letterhead(variants({ titlePg: true, even: true })), templateParts: ALL, templateFirstPageOnly: true } },
  { name: "first page only, the document's first wins", doc: doc({ firstHeader: { left: "Mine" } }), options: { template: letterhead(), templateParts: ALL, templateFirstPageOnly: true } },
  {
    name: "later stretches keep it until they name the band",
    doc: doc({}, [
      { type: "paragraph", runs: [{ text: "1" }] },
      { type: "pageBreak", page: { orientation: "landscape" } },
      { type: "paragraph", runs: [{ text: "2" }] },
      { type: "pageBreak", page: { header: { blocks: [] }, evenFooter: { left: "e" } } },
      { type: "paragraph", runs: [{ text: "3" }] },
    ]),
    options: { template: letterhead(variants({ titlePg: true, even: true })), templateParts: ALL },
  },
];

const EMF = new Uint8Array([1, 0, 0, 0, ...new Array(36).fill(0), 0x20, 0x45, 0x4d, 0x46]);
const withImage = (name: string, bytes: Uint8Array): Record<string, string | Uint8Array> => ({
  "word/_rels/header1.xml.rels": rels(["rId1", "image", `media/${name}`]),
  [`word/media/${name}`]: bytes,
});
const headerOnly = (inner: string, relations: string | null = null): Record<string, string | null> => ({ "word/header1.xml": hdr(inner), "word/_rels/header1.xml.rels": relations });
const HOSTILE: Record<string, Record<string, string | Uint8Array | null>> = {
  "a DOCTYPE in the header": { "word/header1.xml": `<!DOCTYPE x [<!ENTITY e "x">]>${hdr("<w:p/>").replace('<?xml version="1.0"?>', "")}` },
  "a header that does not parse": { "word/header1.xml": hdr("<w:p>") },
  "a footer in a header's place": { "word/header1.xml": hdr("<w:p/>", "ftr") },
  "a missing header part": { "word/header1.xml": null },
  "a header over the size limit": { "word/header1.xml": hdr(`<w:p>${text("x".repeat(2097152))}</w:p>`) },
  "a linked image": headerOnly(`<w:p>${logo("rId1")}</w:p>`, rels(["rId1", "image", "https://example.com/beacon.png", true])),
  "a link that is not a web link": headerOnly(`<w:p><w:hyperlink r:id="rId1"/></w:p>`, rels(["rId1", "hyperlink", "file:///c:/x", true])),
  "an embedded object": headerOnly("<w:p/>", rels(["rId1", "oleObject", "embeddings/o.bin"])),
  "an SVG": withImage("image1.svg", PNG),
  "a PNG that is not one": withImage("image1.png", new TextEncoder().encode("<svg/>")),
  "an image that is not there": { "word/media/image1.png": null },
  "a target outside the package": { "word/_rels/header1.xml.rels": rels(["rId1", "image", "../../x.png"]) },
  "a target with a scheme": { "word/_rels/header1.xml.rels": rels(["rId1", "image", "file:x.png"]) },
  "a fetching field": headerOnly(`<w:p><w:fldSimple w:instr=" INCLUDEPICTURE &quot;https://example.com/x&quot; "/></w:p>`),
  "a fetching field in pieces": headerOnly(`<w:p><w:r><w:fldChar w:fldCharType="begin"/><w:instrText>INCLUDE</w:instrText><w:instrText>TEXT x</w:instrText></w:r></w:p>`),
  "a direct VML link": headerOnly(`<w:p><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" src="https://example.com/x.png"/></w:pict></w:r></w:p>`),
  "a relationship it does not declare": headerOnly(`<w:p>${logo("rId9")}</w:p>`),
  "a repeated relationship id": { "word/_rels/header1.xml.rels": rels(["rId1", "image", "media/image1.png"], ["rId1", "image", "media/image1.png"]) },
  "a reference that names no header": { "word/_rels/document.xml.rels": rels(["rId5", "image", "header1.xml"], ["rId6", "footer", "footer1.xml"]) },
  "an unknown reference type": { "word/document.xml": documentPart(`<w:sectPr><w:headerReference w:type="odd" r:id="rId5"/></w:sectPr>`) },
  "no document": { "word/document.xml": null, "word/doc.xml": "<x/>" },
};

const utf8 = (s: string): Uint8Array => new TextEncoder().encode(s);
const inHeader = (inner: string): Record<string, string> => ({ "word/header1.xml": hdr(inner), "word/_rels/header1.xml.rels": rels() });
/** Parts Word cannot open. A template's are copied as they are, so each is refused. */
const MALFORMED: Record<string, Record<string, string | Uint8Array>> = {
  "a bare ampersand": inHeader(`<w:p>${text("R & D")}</w:p>`),
  "a prefix nobody declared": inHeader("<q:p/>"),
  "an entity nobody declared": inHeader(`<w:p>${text("a&nbsp;b")}</w:p>`),
  "a reference to no character": inHeader(`<w:p>${text("&#0;")}</w:p>`),
  "a bare ampersand in an attribute": inHeader('<w:p w:rsidR="a&b"/>'),
  "a repeated attribute": inHeader('<w:p w:rsidR="1" w:rsidR="2"/>'),
  "one attribute under two prefixes": inHeader('<w:p xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:rsidR="1" x:rsidR="2"/>'),
  "an unquoted attribute": inHeader("<w:p w:rsidR=1/>"),
  "an attribute with no value": inHeader("<w:p w:rsidR/>"),
  "attributes with nothing between them": inHeader('<w:p w:rsidR="1"w:rsidP="2"/>'),
  "a < in an attribute": inHeader('<w:p w:rsidR="<"/>'),
  "a control character": inHeader(`<w:p>${text(`a${String.fromCharCode(1)}b`)}</w:p>`),
  "bytes that are not UTF-8": { ...inHeader("<w:p/>"), "word/header1.xml": new Uint8Array(Buffer.concat([Buffer.from(hdr("<w:p>").replace("</w:hdr>", "")), Buffer.from([0x3c, 0x21, 0x2d, 0x2d, 0xc3, 0x28, 0x2d, 0x2d, 0x3e]), Buffer.from("</w:p></w:hdr>")])) },
  "an element name that starts with a digit": inHeader("<w:1p/>"),
  "an element name with two colons": inHeader("<w:p:q/>"),
  "an element name with a bad character": inHeader("<w:p!/>"),
  "]]> in text": inHeader(`<w:p>${text("a]]>b")}</w:p>`),
  "-- in a comment": inHeader("<!-- a -- b --><w:p/>"),
  "a comment that ends in a dash": inHeader("<!-- a ---><w:p/>"),
  "a late XML declaration": inHeader('<?xml version="1.0"?><w:p/>'),
  "white space before the XML declaration": { ...inHeader(""), "word/header1.xml": ` ${hdr("<w:p/>")}` },
  "an XML declaration with no version": { ...inHeader(""), "word/header1.xml": hdr("<w:p/>").replace('version="1.0"', 'encoding="UTF-8"') },
  "an attribute on an end tag": inHeader('<w:p></w:p w:x="1">'),
  "malformed styles": { "word/styles.xml": '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:styleId="a&b"/></w:styles>' },
  "a malformed theme": { "word/theme/theme1.xml": "<a:theme" },
};

describe("templateParts: a customer's letterhead", () => {
  it("refuses a part that is not well-formed, and carries every legal way of writing one", () => {
    for (const [name, over] of Object.entries(MALFORMED)) {
      expect(() => Agent.toBytes(doc(), { template: letterhead(over), templateParts: ALL }), name).toThrow(/^The template's [\w ]+ part is not well-formed XML[.]$/);
    }
    const legal =
      `<!-- a - b --><?mso-application progid="x"?><?empty?><w:p\n w:rsidR = '"' w:rsidP="&#x41;&#10;&apos;>"\t></w:p ><w:p>${text("&amp;&lt; ]] > é\u{1F600}")}<w:r><w:t><![CDATA[a & b < c]]></w:t></w:r></w:p>`;
    const header = `\uFEFF${hdr(legal).replace(/<\?xml[^>]*\?>/, "<?xml version='1.0' encoding='utf-8' standalone='yes' ?>\n")}\n<!-- end -->\n`;
    const out = unzipSync(Agent.toBytes(doc(), { template: letterhead({ ...inHeader(""), "word/header1.xml": utf8(header) }), templateParts: ALL }));
    expect(Buffer.from(out["word/header1.xml"]!)).toEqual(Buffer.from(header));
  });

  it("carries the header and footer byte for byte, with their media, links and page", () => {
    const template = letterhead();
    const ours = parts(Agent.toBytes(doc(), { template, templateParts: ALL }));
    const theirs = parts(template);
    expect(ours["word/header1.xml"]).toBe(theirs["word/header1.xml"]);
    expect(ours["word/footer1.xml"]).toBe(theirs["word/footer1.xml"]);
    expect(ours["word/media/template1.png"]).toBe(theirs["word/media/image1.png"]);
    expect(ours["word/_rels/header1.xml.rels"]).toContain('Id="rId1"');
    expect(ours["word/_rels/footer1.xml.rels"]).toContain('Target="https://example.com/" TargetMode="External"');
    expect(sectPr(ours)).toContain('<w:headerReference w:type="default" r:id="rIdTplHeader1"/>');
    expect(sectPr(ours)).toContain('<w:pgSz w:w="11000" w:h="15000"/><w:pgMar w:top="2000" w:right="1000" w:bottom="1500" w:left="1100" w:header="400" w:footer="300" w:gutter="0"/>');
    expect(Object.values(ours).join("")).not.toContain("Dear customer");
  });

  it("takes nothing of the section unless asked, so a hostile one cannot fail the look", () => {
    const ours = parts(Agent.toBytes(doc(), { template: letterhead(HOSTILE["a linked image"]) }));
    expect(ours["word/header1.xml"]).toBeUndefined();
    expect(sectPr(ours)).toContain('<w:pgSz w:w="12240" w:h="15840"/>');
  });

  it("numbers its own drawings past the template's, and declares every media type", () => {
    const ours = parts(Agent.toBytes(doc({}, [IMAGE]), { template: letterhead(withImage("image1.emf", EMF)), templateParts: ALL }));
    expect(ours["word/document.xml"]).toContain('<wp:docPr id="8" name="Picture 1"');
    expect(ours["[Content_Types].xml"]).toContain('<Default Extension="emf" ContentType="image/x-emf"/>');
  });

  it("refuses a hostile letterhead rather than carrying it", () => {
    for (const [name, over] of Object.entries(HOSTILE)) {
      expect(() => Agent.toBytes(doc(), { template: letterhead(over), templateParts: ALL }), name).toThrow(TemplateException);
    }
  });

  it("refuses parts it does not know, and a templateFirstPageOnly that is not a boolean", () => {
    for (const templateParts of [[], ["header"], "headers", { a: "styles" }, [1]] as Any[]) {
      expect(() => Agent.toBytes(doc(), { template: letterhead(), templateParts })).toThrow(/^templateParts m/);
    }
    expect(() => Agent.toBytes(doc(), { template: letterhead(), templateFirstPageOnly: "yes" as Any })).toThrow("templateFirstPageOnly must be true or false.");
  });

  it.skipIf(!PHP_READY)("is PHP's: the parts and the read for every pair, and the refusals", { timeout: 60000 }, () => {
    sameFiles(WRITES);
    const theirs = askPhp(Object.values(HOSTILE).map((over) => ({ write: doc(), options: { template: b64(letterhead(over)), templateParts: ALL } })));
    Object.entries(HOSTILE).forEach(([name, over], i) => {
      let message = "";
      try {
        Agent.toBytes(doc(), { template: letterhead(over), templateParts: ALL });
      } catch (e) {
        message = (e as Error).message;
      }
      expect(`LastWord\\Exceptions\\TemplateException: ${message}`, name).toBe(theirs[i].error);
    });
  });
});

const alternate = (choice: string, fallback: string, requires = "wps"): string =>
  `<w:r xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"><mc:AlternateContent><mc:Choice Requires="${requires}">${choice}</mc:Choice>${fallback === "" ? "" : `<mc:Fallback>${fallback}</mc:Fallback>`}</mc:AlternateContent></w:r>`;
const bare = (run: string): string => run.replace(/^<w:r>|<\/w:r>$/g, "");
const field = (instr: string, cached: string): string =>
  `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> ${instr} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${text(cached)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const BANDS: Record<string, Record<string, string | Uint8Array | null>> = {
  "a logo above an address": {},
  "a logo beside an address": headerOnly(`<w:p>${logo("rId1")}${text("Address")}</w:p>`, rels(["rId1", "image", "media/image1.png"])),
  "a logo after the text": headerOnly(`<w:p>${text("Address")}${logo("rId1")}</w:p>`, rels(["rId1", "image", "media/image1.png"])),
  "one line stays the slots": headerOnly(`<w:p>${text("Left")}<w:r><w:tab/></w:r><w:r><w:tab/></w:r>${field("PAGE", "3")}</w:p><w:p/>`),
  "Word's page-number control": headerOnly(`<w:sdt><w:sdtContent><w:p>${text("Page ", "<w:rPr><w:b/></w:rPr>")}${field("PAGE", "3")}${text(" of ")}<w:fldSimple w:instr=" NUMPAGES ">${text("9")}</w:fldSimple> ${field("REF x", "kept")}</w:p></w:sdtContent></w:sdt>`),
  "a table, a list and a page break": headerOnly(
    `<w:tbl><w:tblGrid><w:gridCol w:w="1"/></w:tblGrid><w:tr><w:tc><w:p>${text("cell")}</w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:br w:type="page"/></w:r></w:p><w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="4"/></w:numPr></w:pPr>${text("item")}</w:p>`,
  ),
  "a VML picture, a linked one and one that is not a PNG": {
    "word/header1.xml": hdr(`<w:p>${text("x")}<w:r><w:pict/></w:r>${logo("rId1")}${logo("rId2")}</w:p>`),
    "word/_rels/header1.xml.rels": rels(["rId1", "image", "https://example.com/x.png", true], ["rId2", "image", "media/bad.png"]),
    "word/media/bad.png": new TextEncoder().encode("<svg/>"),
  },
  "one branch of alternate content": headerOnly(`<w:p>${alternate("<w:t>choice</w:t>", "<w:t>fallback</w:t>")}</w:p><w:p>${alternate("<w:t>theirs</w:t>", "<w:t>ours</w:t>", "wpg")}</w:p>`),
  "alternate content with no branch": headerOnly(`<w:p>${alternate(`<w:pict><w:p>${text("in a group")}</w:p></w:pict>`, "", "wpg")}</w:p><w:p>${text("after")}</w:p>`),
  "one line with a branch": headerOnly(`<w:p>${text("A")}${alternate("<w:t>B</w:t>", "<w:t>C</w:t>")}${alternate("<w:t>D</w:t>", "", "wpg")}</w:p>`),
  "a picture in alternate content, once": headerOnly(`<w:p>${alternate(bare(logo("rId1")), "<w:pict/>")}</w:p>`, rels(["rId1", "image", "media/image1.png"])),
  "a header over the part limit": headerOnly(`<w:p>${text("x".repeat(2097152))}</w:p><w:p>${text("more")}</w:p>`),
};

describe("a header or footer read back as blocks", () => {
  it("reads a letterhead's logo and address, and the footer's link", () => {
    const page = Agent.read(letterhead()).page as Any;
    // Its styles name no spacing, size or colour, so it is in Word's own.
    expect(page.header).toEqual({ blocks: [IMAGE, { type: "paragraph", runs: [{ text: "1 Example Street" }], spaceAfter: 0, lineHeight: 1 }] });
    expect(page.footer).toEqual({ left: "example.com", size: 10, color: "#000000" });
  });

  it("round-trips a blocks band, even of one plain paragraph", () => {
    const page = { header: { blocks: [IMAGE, { type: "paragraph", runs: [{ text: "Page {page} of {pages}", bold: true }] }] }, footer: { blocks: [{ type: "paragraph", runs: [{ text: "Plain" }] }] } };
    expect(Agent.read(Agent.toBytes(doc(page))).page).toEqual(page);
    expect(Agent.diff(doc(page), Agent.read(Agent.toBytes(doc(page))))).toEqual([]);
  });

  it("reports what blocks cannot hold, and never loses a letterhead in silence", () => {
    const read = Agent.read(letterhead(BANDS["a VML picture, a linked one and one that is not a PNG"]));
    expect(read.unrepresented).toContainEqual({ where: "/page/header", kind: "image", count: 3 });
  });

  it.skipIf(!PHP_READY)("is PHP's read for every header", () => {
    sameReads(Object.entries(BANDS).map(([name, over]) => ({ name, bytes: letterhead(over) })));
  });
});
