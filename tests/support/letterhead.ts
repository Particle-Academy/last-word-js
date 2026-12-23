import { zipSync } from "../../src";

const enc = new TextEncoder();
export const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS = `xmlns:w="${W}" xmlns:r="${R}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"`;
const RELS = "http://schemas.openxmlformats.org/package/2006/relationships";

export const PNG = Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==", "base64");

export const text = (t: string, rPr = ""): string => `<w:r>${rPr}<w:t xml:space="preserve">${t}</w:t></w:r>`;
export const logo = (rid: string, id = 7): string =>
  `<w:r><w:drawing><wp:inline><wp:extent cx="952500" cy="476250"/><wp:docPr id="${id}" name="Logo" descr="Logo"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="${rid}"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
export const rels = (...items: [id: string, type: string, target: string, external?: boolean][]): string =>
  `<Relationships xmlns="${RELS}">${items
    .map(([id, type, target, ext]) => `<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"${ext ? ' TargetMode="External"' : ""}/>`)
    .join("")}</Relationships>`;
export const hdr = (inner: string, tag = "hdr"): string => `<?xml version="1.0"?><w:${tag} ${NS}>${inner}</w:${tag}>`;
export const documentPart = (body: string): string => `<?xml version="1.0"?><w:document ${NS}><w:body>${body}</w:body></w:document>`;

/**
 * A customer's letterhead as a plain .docx with a sample letter in it: a header with a logo
 * and an address, a footer with a web link, and a page of its own. `over` replaces or adds
 * parts by name; null removes one.
 */
export function letterhead(over: Record<string, string | Uint8Array | null> = {}): Uint8Array {
  const parts: Record<string, string | Uint8Array | null> = {
    "[Content_Types].xml": `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
    "word/document.xml": documentPart(
      `<w:p>${text("Dear customer")}</w:p><w:sectPr><w:headerReference w:type="default" r:id="rId5"/><w:footerReference w:type="default" r:id="rId6"/><w:pgSz w:w="11000" w:h="15000"/><w:pgMar w:top="2000" w:right="1000" w:bottom="1500" w:left="1100" w:header="400" w:footer="300" w:gutter="0"/></w:sectPr>`,
    ),
    "word/_rels/document.xml.rels": rels(["rId5", "header", "header1.xml"], ["rId6", "footer", "footer1.xml"], ["rId7", "header", "header2.xml"], ["rId8", "header", "header3.xml"]),
    "word/header1.xml": hdr(`<w:p>${logo("rId1")}</w:p><w:p>${text("1 Example Street")}</w:p>`),
    "word/_rels/header1.xml.rels": rels(["rId1", "image", "media/image1.png"]),
    "word/header2.xml": hdr(`<w:p>${text("First page letterhead")}</w:p>`),
    "word/header3.xml": hdr(`<w:p>${text("Even page letterhead")}</w:p>`),
    "word/footer1.xml": hdr(`<w:p><w:hyperlink r:id="rId1">${text("example.com")}</w:hyperlink></w:p>`, "ftr"),
    "word/_rels/footer1.xml.rels": rels(["rId1", "hyperlink", "https://example.com/", true]),
    "word/media/image1.png": PNG,
    "word/styles.xml": `<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`,
    ...over,
  };
  return zipSync(
    Object.entries(parts)
      .filter(([, data]) => data !== null)
      .map(([name, data]) => ({ name, data: typeof data === "string" ? enc.encode(data) : (data as Uint8Array) })),
  );
}

/** The letterhead with first and even references too, and the switches that show them. */
export const variants = (switches: { titlePg?: boolean; even?: boolean }): Record<string, string> => ({
  "word/document.xml": documentPart(
    `<w:p>${text("Dear customer")}</w:p><w:sectPr><w:headerReference w:type="default" r:id="rId5"/><w:headerReference w:type="first" r:id="rId7"/><w:headerReference w:type="even" r:id="rId8"/><w:footerReference w:type="default" r:id="rId6"/><w:pgSz w:w="15000" w:h="11000" w:orient="landscape"/>${switches.titlePg ? "<w:titlePg/>" : ""}</w:sectPr>`,
  ),
  ...(switches.even ? { "word/settings.xml": `<w:settings xmlns:w="${W}"><w:evenAndOddHeaders/></w:settings>` } : {}),
});
