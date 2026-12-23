import { TemplateException } from "../exceptions";
import { Xml } from "../helpers/xml";
import { NamespaceScope, declaresDoctype, decodeExactly, decodePart } from "../reader/part-xml";
import { isWellFormed } from "../reader/well-formed";
import { isElement, parseDom, textContent, type DomElement } from "../reader/odt/xml-dom";
import type { SourceArchive } from "../zip/source-archive";

/**
 * A template's SECTION: its running header and footer parts (with their own
 * relationships and media) and its page size and margins -- the letterhead
 * (last-word#5). The Node twin of PHP's `LastWord\Writer\TemplateSection`.
 *
 * Taken from the template's body-level `w:sectPr` and nothing else: the body is
 * never read for content, because a letterhead often arrives as a plain `.docx`
 * with a sample letter in it.
 *
 * Header and footer XML and their media are copied byte for byte. What is renamed is
 * everything a collision could happen in: parts become `word/header{n}.xml` /
 * `word/footer{n}.xml` with relationship ids `rIdTplHeader{n}`, media become
 * `word/media/template{n}.{ext}`, and each part's `.rels` is regenerated with the
 * same ids, so the part itself is not touched.
 *
 * Whatever could not be carried safely is REFUSED with a `TemplateException` rather
 * than dropped: a DOCTYPE or malformed XML; a part, an image or the images together
 * over their limits; an external relationship that is not a web or mail hyperlink (a
 * linked image is fetched every time the document opens); an internal relationship
 * that is not an image; an image that is not one of the carried formats, by extension
 * AND by its first bytes; a field that pulls content in; a URL-bearing `src` / `href`
 * attribute; and a relationship id the part uses that its `.rels` does not declare.
 *
 * @internal
 */

/** Largest header/footer XML part carried. A letterhead's is a few KiB. */
export const PART_LIMIT = 2097152;
/** Largest single media file carried. */
export const MEDIA_LIMIT = 16777216;
/** Largest total of media carried. */
export const MEDIA_TOTAL_LIMIT = 33554432;

/** Media extensions carried, and the content type each is declared with. */
export const TEMPLATE_MEDIA: Readonly<Record<string, string>> = {
  png: "image/png",
  jpeg: "image/jpeg",
  jpg: "image/jpeg",
  gif: "image/gif",
  bmp: "image/bmp",
  tif: "image/tiff",
  tiff: "image/tiff",
  emf: "image/x-emf",
  wmf: "image/x-wmf",
};

export type SectionKind = "header" | "footer";
export type ReferenceType = "default" | "first" | "even";
export const SECTION_KINDS: readonly SectionKind[] = ["header", "footer"];
const REFERENCE_TYPES: readonly string[] = ["default", "first", "even"];

/**
 * The number a part carried by templateFirstPageOnly takes (`word/header4.xml`): there it
 * sits beside the document's own bands of the same kind, which are numbered 1 to 3.
 */
const FIRST_PAGE_ONLY_NUMBER = 4;

const NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const NS_XML = "http://www.w3.org/XML/1998/namespace";
const REL_PREFIX = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
/** Fields that pull content from outside the document when updated. */
const FETCHING_FIELDS = /\b(?:INCLUDEPICTURE|INCLUDETEXT|LINK|DDE|DDEAUTO|IMPORT)\b/i;
/** Twips: Word's largest page edge is 22in. */
const MAX_TWIPS = 31680;

/** An element with its namespaces resolved, as PHP's DOM gives it. */
interface Node {
  ns: string;
  local: string;
  attrs: { ns: string; local: string; value: string }[];
  children: Node[];
  source: DomElement;
}

export interface TemplatePart {
  /** The part's own bytes. */
  xml: Uint8Array;
  /** Its regenerated relationships, or null when it has none. */
  rels: string | null;
  rId: string;
}

/** The template's page in twips. A null field was absent or out of range: the writer's own stands. */
export interface TemplatePage {
  w: number | null;
  h: number | null;
  landscape: boolean;
  top: number | null;
  right: number | null;
  bottom: number | null;
  left: number | null;
  header: number | null;
  footer: number | null;
  gutter: number | null;
}

interface Carried {
  media: Map<string, Uint8Array>;
  /** Source path => output path, shared by both kinds. */
  mediaNames: Map<string, string>;
  mediaTotal: number;
  maxDrawingId: number;
}

interface Relation {
  type: string;
  target: string;
  external: boolean;
}

export class TemplateSection {
  private constructor(
    private readonly refs: Record<SectionKind, { type: ReferenceType; rId: string }[]>,
    private readonly carriedParts: Record<SectionKind, Map<string, TemplatePart>>,
    private readonly carriedMedia: Record<SectionKind, Map<string, Uint8Array>>,
    /** The page's size and margins; null when not asked for, or the section has none. */
    readonly page: TemplatePage | null,
    /** `w:titlePg`: the section has a distinct first-page header/footer. */
    readonly titlePg: boolean,
    /** `w:evenAndOddHeaders` in the template's settings. */
    readonly evenAndOdd: boolean,
    /** The largest `wp:docPr` id any carried part uses: the writer numbers its own above it. */
    readonly maxDrawingId: number,
    /** Opened for templateFirstPageOnly: each kind's one carried part is the first page's. */
    readonly firstPageOnly: boolean,
  ) {}

  static from(zip: SourceArchive, kinds: readonly SectionKind[], page: boolean, firstPageOnly = false): TemplateSection {
    const documentXml = zip.read("word/document.xml");
    if (documentXml === null) {
      throw new TemplateException("The template has no word/document.xml, so it has no section to take.");
    }
    const sectPr = bodySectPr(dom(documentXml, "word/document.xml"));
    const titlePg = sectPr !== null && isOn(child(sectPr, "titlePg"));

    const refs: Record<SectionKind, { type: ReferenceType; rId: string }[]> = { header: [], footer: [] };
    const parts: Record<SectionKind, Map<string, TemplatePart>> = { header: new Map(), footer: new Map() };
    const media: Record<SectionKind, Map<string, Uint8Array>> = { header: new Map(), footer: new Map() };
    const carried: Carried = { media: media.header, mediaNames: new Map(), mediaTotal: 0, maxDrawingId: 0 };

    if (sectPr !== null && kinds.length > 0) {
      const docRels = readRels(zip, "word/_rels/document.xml.rels");
      for (const kind of kinds) {
        carried.media = media[kind];
        const sources = new Map<string, string>(); // source part => output path
        const all = sectPr.children.filter((n) => n.ns === NS_W && n.local === `${kind}Reference`);
        for (const node of firstPageOnly ? firstPageReference(all, kind, titlePg) : all) {
          // templateFirstPageOnly: the one part chosen is carried as the FIRST page's.
          const type = firstPageOnly ? "first" : referenceType(node, kind);
          const rel = docRels.get(relId(node));
          if (rel === undefined || rel.external || rel.type !== kind) {
            throw new TemplateException(`The template's ${kind} reference does not name an internal ${kind} part.`);
          }
          const source = resolve("word/", rel.target);
          let out = sources.get(source);
          if (out === undefined) {
            const n = firstPageOnly ? FIRST_PAGE_ONLY_NUMBER : sources.size + 1;
            out = `word/${kind}${n}.xml`;
            sources.set(source, out);
            const rId = `rIdTpl${kind === "header" ? "Header" : "Footer"}${n}`;
            parts[kind].set(out, { ...takePart(zip, source, kind, carried), rId });
          }
          // One reference per type: Word keeps the first it meets.
          if (refs[kind].some((r) => r.type === type)) continue;
          refs[kind].push({ type, rId: parts[kind].get(out)!.rId });
        }
      }
    }

    return new TemplateSection(
      refs,
      parts,
      media,
      page && sectPr !== null ? geometry(sectPr) : null,
      // Carried as first-page parts, they need the switch whatever the template set;
      // and no even part is carried, so no even switch.
      firstPageOnly ? refs.header.length + refs.footer.length > 0 : titlePg,
      firstPageOnly ? false : readEvenAndOdd(zip),
      carried.maxDrawingId,
      firstPageOnly,
    );
  }

  /** Whether the template's section references any part of this kind (and it was asked for). */
  has(kind: SectionKind): boolean {
    return this.refs[kind].length > 0;
  }

  references(kind: SectionKind): readonly { type: ReferenceType; rId: string }[] {
    return this.refs[kind];
  }

  /** Output path => part. */
  parts(kind: SectionKind): ReadonlyMap<string, TemplatePart> {
    return this.carriedParts[kind];
  }

  /** Output path => bytes. */
  media(kind: SectionKind): ReadonlyMap<string, Uint8Array> {
    return this.carriedMedia[kind];
  }
}

function referenceType(node: Node, kind: string): ReferenceType {
  const type = wAttr(node, "type") || "default";
  if (!REFERENCE_TYPES.includes(type)) {
    throw new TemplateException(`The template's ${kind} reference has an unknown type.`);
  }
  return type as ReferenceType;
}

/**
 * The one reference of a kind that becomes the document's first-page part: the
 * template's own first-page part when it has one in force, else its default. Its even
 * part is never carried. The first reference of a type wins, as in Word.
 */
function firstPageReference(nodes: Node[], kind: string, titlePg: boolean): Node[] {
  const byType: Partial<Record<ReferenceType, Node>> = {};
  for (const node of nodes) byType[referenceType(node, kind)] ??= node;
  const chosen = titlePg && byType.first !== undefined ? byType.first : byType.default;
  return chosen === undefined ? [] : [chosen];
}

// ── Parts ───────────────────────────────────────────────────────────────────

/** One header/footer part, checked, with its regenerated `.rels` and its media queued. */
function takePart(zip: SourceArchive, source: string, kind: SectionKind, carried: Carried): { xml: Uint8Array; rels: string | null } {
  const bytes = zip.read(source);
  if (bytes === null) throw new TemplateException(`The template's ${kind} part is missing from the package.`);
  if (bytes.length > PART_LIMIT) {
    throw new TemplateException(`The template's ${kind} part is larger than ${PART_LIMIT} bytes.`);
  }
  const root = dom(bytes, kind);
  if (root.ns !== NS_W || root.local !== (kind === "header" ? "hdr" : "ftr")) {
    throw new TemplateException(`The template's ${kind} part is not a WordprocessingML ${kind}.`);
  }
  const elements = everyElement(root);
  refuseFetchingContent(elements, kind);
  for (const el of elements) {
    const id = el.local === "docPr" ? plainAttr(el, "id") : "";
    if (/^\d{1,9}$/.test(id)) carried.maxDrawingId = Math.max(carried.maxDrawingId, Number(id));
  }

  const slash = source.lastIndexOf("/") + 1;
  const base = source.slice(0, slash);
  const rels = readRels(zip, `${base}_rels/${source.slice(slash)}.rels`);
  for (const el of elements) {
    for (const a of el.attrs) {
      if (a.ns.endsWith("/relationships") && a.value !== "" && !rels.has(a.value)) {
        throw new TemplateException(`The template's ${kind} part uses a relationship its package does not declare.`);
      }
    }
  }

  let out = "";
  for (const [id, rel] of rels) {
    if (rel.external) {
      if (rel.type !== "hyperlink" || !/^(?:https?:\/\/|mailto:)/i.test(rel.target)) {
        throw new TemplateException(
          `The template's ${kind} links to something outside the document that is not a web or mail link; a linked image would be fetched every time the document opens.`,
        );
      }
      out += `<Relationship Id="${Xml.attr(id)}" Type="${REL_PREFIX}hyperlink" Target="${Xml.attr(rel.target)}" TargetMode="External"/>`;
      continue;
    }
    if (rel.type !== "image") {
      throw new TemplateException(`The template's ${kind} embeds something other than an image, which is not carried.`);
    }
    const from = resolve(base, rel.target);
    let name = carried.mediaNames.get(from);
    if (name === undefined) {
      const file = from.slice(from.lastIndexOf("/") + 1);
      const ext = file.includes(".") ? file.slice(file.lastIndexOf(".") + 1).toLowerCase() : "";
      const image = zip.read(from);
      if (image === null) throw new TemplateException(`An image in the template's ${kind} is missing from the package.`);
      if (!Object.prototype.hasOwnProperty.call(TEMPLATE_MEDIA, ext) || !looksLike(ext, image)) {
        throw new TemplateException(`An image in the template's ${kind} is not a PNG, JPEG, GIF, BMP, TIFF, EMF or WMF.`);
      }
      carried.mediaTotal += image.length;
      if (image.length > MEDIA_LIMIT || carried.mediaTotal > MEDIA_TOTAL_LIMIT) {
        throw new TemplateException("The images in the template's header and footer exceed the size limit.");
      }
      name = `word/media/template${carried.mediaNames.size + 1}.${ext}`;
      carried.mediaNames.set(from, name);
    }
    carried.media.set(name, zip.read(from)!);
    out += `<Relationship Id="${Xml.attr(id)}" Type="${REL_PREFIX}image" Target="${Xml.attr(name.slice("word/".length))}"/>`;
  }

  return {
    xml: bytes,
    rels:
      out === ""
        ? null
        : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${out}</Relationships>`,
  };
}

function refuseFetchingContent(elements: Node[], kind: string): void {
  const refuse = (): never => {
    throw new TemplateException(`The template's ${kind} has a field that pulls content in from outside the document.`);
  };
  const stack: string[] = [];
  for (const el of elements) {
    for (const a of el.attrs) {
      if (["src", "href"].includes(a.local.toLowerCase()) && /^(?:[a-z][a-z0-9+.\-]*:|\/\/|\\)/i.test(a.value.trim())) {
        throw new TemplateException(`The template's ${kind} carries a direct link to an outside resource.`);
      }
    }
    if (el.ns !== NS_W) continue;
    let instr: string | undefined;
    if (el.local === "fldSimple") {
      instr = wAttr(el, "instr");
    } else if (el.local === "fldChar") {
      const type = wAttr(el, "fldCharType");
      if (type === "begin") stack.push("");
      else if (type === "end") instr = stack.pop();
      else if (type === "separate") instr = stack[stack.length - 1];
    } else if (el.local === "instrText" && stack.length > 0) {
      stack[stack.length - 1] += textContent(el.source);
    }
    if (instr !== undefined && FETCHING_FIELDS.test(instr)) refuse();
  }
  if (stack.some((instr) => FETCHING_FIELDS.test(instr))) refuse();
}

/** Magic bytes for each carried media format. */
export function looksLike(ext: string, bytes: Uint8Array): boolean {
  const at = (from: number, ...want: number[]): boolean => want.every((b, i) => bytes[from + i] === b);
  const ascii = (from: number, want: string): boolean => at(from, ...[...want].map((c) => c.charCodeAt(0)));
  switch (ext) {
    case "png":
      return at(0, 0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a);
    case "jpeg":
    case "jpg":
      return at(0, 0xff, 0xd8, 0xff);
    case "gif":
      return ascii(0, "GIF87a") || ascii(0, "GIF89a");
    case "bmp":
      return ascii(0, "BM");
    case "tif":
    case "tiff":
      return at(0, 0x49, 0x49, 0x2a, 0) || at(0, 0x4d, 0x4d, 0, 0x2a);
    case "emf":
      return at(0, 1, 0, 0, 0) && ascii(40, " EMF");
    case "wmf":
      return at(0, 0xd7, 0xcd, 0xc6, 0x9a) || ((at(0, 1, 0) || at(0, 2, 0)) && at(2, 9, 0));
    default:
      return false;
  }
}

// ── Section ─────────────────────────────────────────────────────────────────

/** The body's own (last) `w:sectPr` -- the section the document ends with. */
function bodySectPr(root: Node): Node | null {
  const body = child(root, "body");
  const last = body?.children[body.children.length - 1];
  return last !== undefined && last.ns === NS_W && last.local === "sectPr" ? last : null;
}

function geometry(sectPr: Node): TemplatePage {
  const pgSz = child(sectPr, "pgSz");
  const pgMar = child(sectPr, "pgMar");
  const twips = (el: Node | null, name: string, min: number): number | null => {
    const raw = el === null ? "" : wAttr(el, name);
    if (!/^-?\d{1,6}$/.test(raw)) return null;
    const value = Number(raw);
    return value >= min && value <= MAX_TWIPS ? value : null;
  };
  return {
    w: twips(pgSz, "w", 1),
    h: twips(pgSz, "h", 1),
    landscape: pgSz !== null && wAttr(pgSz, "orient") === "landscape",
    // Word allows a negative top/bottom: "exactly this, even if text overlaps".
    top: twips(pgMar, "top", -MAX_TWIPS),
    right: twips(pgMar, "right", 0),
    bottom: twips(pgMar, "bottom", -MAX_TWIPS),
    left: twips(pgMar, "left", 0),
    header: twips(pgMar, "header", 0),
    footer: twips(pgMar, "footer", 0),
    gutter: twips(pgMar, "gutter", 0),
  };
}

function readEvenAndOdd(zip: SourceArchive): boolean {
  const xml = zip.read("word/settings.xml");
  return xml !== null && isOn(child(dom(xml, "settings"), "evenAndOddHeaders"));
}

// ── Relationships ───────────────────────────────────────────────────────────

/** A `.rels` part as id => relation, `type` its last path segment; empty when there is none. */
function readRels(zip: SourceArchive, path: string): Map<string, Relation> {
  const out = new Map<string, Relation>();
  const xml = zip.read(path);
  if (xml === null) return out;
  if (xml.length > PART_LIMIT) throw new TemplateException("A relationship part in the template is too large.");
  for (const el of everyElement(dom(xml, "relationships"))) {
    if (el.local !== "Relationship") continue;
    const id = plainAttr(el, "Id");
    if (id === "" || out.has(id)) {
      throw new TemplateException("A relationship part in the template has a missing or repeated id.");
    }
    const type = plainAttr(el, "Type");
    out.set(id, {
      type: type.slice(type.lastIndexOf("/") + 1),
      target: plainAttr(el, "Target"),
      external: plainAttr(el, "TargetMode").toLowerCase() === "external",
    });
  }
  return out;
}

function relId(el: Node): string {
  return el.attrs.find((a) => a.local === "id" && a.ns.endsWith("/relationships"))?.value ?? "";
}

/** A relationship target as a package path: `..` may climb, but never out of the package. */
function resolve(base: string, raw: string): string {
  const target = rawUrlDecode(raw);
  if (target === "" || target.includes("\0") || target.includes("\\") || /^[a-z][a-z0-9+.\-]*:/i.test(target)) {
    throw new TemplateException("A relationship in the template has a target that is not a part of the package.");
  }
  const out: string[] = [];
  for (const segment of (target.startsWith("/") ? target.slice(1) : base + target).split("/")) {
    if (segment === "" || segment === ".") continue;
    if (segment === "..") {
      if (out.length === 0) throw new TemplateException("A relationship in the template points outside the package.");
      out.pop();
      continue;
    }
    out.push(segment);
  }
  return out.join("/");
}

/** `%XX` decoded; what does not decode is left as written, so it names no part. */
function rawUrlDecode(s: string): string {
  try {
    return decodeURIComponent(s);
  } catch {
    return s;
  }
}

// ── XML ─────────────────────────────────────────────────────────────────────

function dom(bytes: Uint8Array, what: string): Node {
  if (declaresDoctype(decodePart(bytes))) {
    throw new TemplateException(`The template's ${what} part declares a DOCTYPE, which is refused.`);
  }
  // Its bytes are copied into the output, so nothing the parser would forgive is let through.
  const text = decodeExactly(bytes);
  try {
    if (text === null || !isWellFormed(text)) throw new Error("not well-formed");
    return resolved(parseDom(text), new NamespaceScope(null, new Map([["xml", NS_XML]])));
  } catch {
    throw new TemplateException(`The template's ${what} part is not well-formed XML.`);
  }
}

/** The element with its names resolved. An undeclared prefix, and one attribute under two prefixes, are refused: Word cannot open the file. */
function resolved(source: DomElement, outer: NamespaceScope): Node {
  const scope = outer.inside(source.attrs);
  const lookup = (name: string): string => {
    const ns = scope.of(name);
    if (ns === undefined && name.includes(":")) throw new Error(`undeclared prefix in ${name}`);
    return ns ?? "";
  };
  const attrs: Node["attrs"] = [];
  const seen = new Set<string>();
  for (const [key, value] of source.attrs) {
    if (key === "xmlns" || key.startsWith("xmlns:")) continue;
    const attr = { ns: key.includes(":") ? lookup(key) : "", local: key.slice(key.indexOf(":") + 1), value };
    if (seen.has(`${attr.ns}|${attr.local}`)) throw new Error(`repeated attribute ${key}`);
    seen.add(`${attr.ns}|${attr.local}`);
    attrs.push(attr);
  }
  return {
    ns: lookup(source.name),
    local: source.local,
    attrs,
    children: source.children.filter(isElement).map((c) => resolved(c, scope)),
    source,
  };
}

/** Every element under the root in document order, the root included. */
function everyElement(root: Node): Node[] {
  const out: Node[] = [];
  const stack: Node[] = [root];
  while (stack.length > 0) {
    const node = stack.pop()!;
    out.push(node);
    for (let i = node.children.length - 1; i >= 0; i--) stack.push(node.children[i]!);
  }
  return out;
}

function child(parent: Node, local: string): Node | null {
  return parent.children.find((n) => n.ns === NS_W && n.local === local) ?? null;
}

/** A `w:` attribute, or "" as `getAttributeNS()` gives. */
function wAttr(el: Node, local: string): string {
  return el.attrs.find((a) => a.ns === NS_W && a.local === local)?.value ?? "";
}

/** An attribute with no prefix, or "". */
function plainAttr(el: Node, local: string): string {
  return el.attrs.find((a) => a.ns === "" && a.local === local)?.value ?? "";
}

/** An on/off property: present and not `false` / `0` / `off`. */
function isOn(el: Node | null): boolean {
  return el !== null && !["false", "0", "off"].includes(wAttr(el, "val").toLowerCase());
}
