import { zipSync } from "../../src/zip";

/** Raw WordprocessingML as a .docx, for what this package's writer never writes. */
export const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
export const NS =
  `xmlns:w="${W}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ` +
  `xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ` +
  `xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" ` +
  `xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w10="urn:schemas-microsoft-com:office:word" ` +
  `xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"`;

const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const encode = (s: string): Uint8Array => new TextEncoder().encode(s);

/** `parts` are further parts, by name; `rels` the document's own, as [id, type, target, external?]. */
export function docx(body: string, parts: Record<string, string | Uint8Array> = {}, rels: [string, string, string, boolean?][] = []): Uint8Array {
  const files: Record<string, string | Uint8Array> = {
    "[Content_Types].xml":
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>` +
      `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
    "_rels/.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`,
    "word/document.xml": `<w:document ${NS}><w:body>${body}</w:body></w:document>`,
    "word/_rels/document.xml.rels":
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      rels.map(([id, type, target, external]) => `<Relationship Id="${id}" Type="${type.includes(":") ? type : `${REL}/${type}`}" Target="${target}"${external ? ' TargetMode="External"' : ""}/>`).join("") +
      `</Relationships>`,
    ...parts,
  };
  return zipSync(Object.entries(files).map(([name, xml]) => ({ name, data: typeof xml === "string" ? encode(xml) : xml })));
}

export const run = (inner: string, rPr = ""): string => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ""}${inner}</w:r>`;
export const t = (s: string): string => `<w:t xml:space="preserve">${s}</w:t>`;
export const p = (inner: string, pPr = ""): string => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ""}${inner}</w:p>`;
export const words = (s: string): string => p(run(t(s)));
