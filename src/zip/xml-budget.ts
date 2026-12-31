import { ArchiveRefused } from "../exceptions";
import type { ArchiveLimits } from "./source-archive";

const MODEL_ELEMENTS = new Set(["p", "r", "tc"]);
const ODF_MODEL_ELEMENTS = new Set(["h", "span", "table-cell", "a"]);
const NAME_END = delimiters(" \t\r\n/<>\"'");
const CLOSE_END = delimiters(" \t\r\n><");
const ATTRIBUTE_END = delimiters(" \t\r\n=/<>'\"");
const RAW_END = delimiters(" \t\r\n<>");
const DOUBLE_END = delimiters('"<');
const SINGLE_END = delimiters("'<");
const WHITESPACE = delimiters(" \t\r\n");
const encoder = new TextEncoder();
const COMMENT = encoder.encode("<!--"), COMMENT_END = encoder.encode("-->");
const CDATA = encoder.encode("<![CDATA["), CDATA_END = encoder.encode("]]>");
const INSTRUCTION_END = encoder.encode("?>");
// Names only, never values or a whole part. Every byte stays distinct.
const names = new TextDecoder("windows-1252");

/** @internal Bounds XML work before a tree, without a decoded copy of UTF8 content. */
export class XmlBudget {
  private structure = 0;
  private styles = 0;
  private attributes = 0;
  private models = 0;
  constructor(private readonly limits: Readonly<Required<ArchiveLimits>>) {}

  check(xml: Uint8Array, part: string): void {
    const styleFile = /(?:^|\/)(?:(?:styles|fontTable|numbering|theme[^/]*)\.xml$|theme\/[^/]+\.xml$)/i.test(part);
    const odfPart = /(?:^|\/)content\.xml$/.test(part);
    const text = markup(xml);
    if (text === null) {
      // The existing tag guard refuses large opaque encodings first.
      for (let i = 0, n = Math.ceil(xml.length / 3); i < n; i++) this.element(styleFile);
      return;
    }
    let at = 0, overflow = 0, styleDepth: number | null = null, certain = true;
    const stack: string[] = [];
    while (true) {
      const open = text.indexOf(60, at);
      if (open < 0) break;
      const kind = text[open + 1];
      const close = kind === 33 && starts(text, open, COMMENT) ? COMMENT_END
        : kind === 33 && starts(text, open, CDATA) ? CDATA_END : kind === 63 ? INSTRUCTION_END : null;
      const skip = close === COMMENT_END ? 4 : close === CDATA_END ? 9 : 2;
      if (close !== null && certain) {
        const end = find(text, close, open + skip);
        if (end >= 0 && end - open <= 10000000) { at = end + close.length; continue; }
        certain = false;
      }
      if (kind === 47) {
        const from = open + 2, end = span(text, from, CLOSE_END);
        const name = names.decode(text.subarray(from, end));
        if (end >= text.length || text[end] === 60) certain = false;
        if (overflow > 0) { overflow--; certain = false; }
        else if (stack.pop() !== name) certain = false;
        if (styleDepth !== null && stack.length + overflow <= styleDepth && certain) styleDepth = null;
        at = end; continue;
      }
      if (kind === undefined || kind === 33 || kind === 63) { at = open + 1; continue; }
      const from = open + 1, end = span(text, from, NAME_END);
      if (end === from) { certain = false; at = from; continue; }
      const name = names.decode(text.subarray(from, end)), local = name.slice(name.lastIndexOf(":") + 1);
      const ownStyle = local === "styles" || local === "automatic-styles";
      this.element(styleFile || styleDepth !== null || ownStyle, MODEL_ELEMENTS.has(local) || (odfPart && ODF_MODEL_ELEMENTS.has(local)));
      let cursor = end, closed = false, empty = false;
      while (cursor < text.length) {
        cursor = blanks(text, cursor);
        if (cursor >= text.length || text[cursor] === 60) break;
        if (text[cursor] === 62 || (text[cursor] === 47 && text[cursor + 1] === 62)) {
          empty = text[cursor] === 47; cursor += empty ? 2 : 1; closed = true; break;
        }
        const end = span(text, cursor, ATTRIBUTE_END);
        if (end === cursor) { certain = false; cursor++; continue; }
        cursor = blanks(text, end);
        if (text[cursor] !== 61) { certain = false; continue; }
        this.over("maxTotalAttributes", ++this.attributes);
        cursor = blanks(text, cursor + 1);
        const quote = text[cursor];
        if (quote === 34 || quote === 39) {
          cursor = span(text, cursor + 1, quote === 34 ? DOUBLE_END : SINGLE_END);
          if (text[cursor] === quote) cursor++;
          else { certain = false; break; }
        } else { certain = false; cursor = span(text, cursor, RAW_END); }
      }
      if (closed && !empty) {
        if (ownStyle && styleDepth === null) styleDepth = stack.length + overflow;
        // Uncertain markup can look deeper than XML. Bound memory, not counting.
        if (overflow > 0 || stack.length >= 257) { overflow++; certain = false; }
        else stack.push(name);
      }
      at = Math.max(open + 1, cursor);
    }
  }
  private element(style: boolean, model = true): void {
    if (style) this.over("maxStyles", ++this.styles);
    else {
      this.over("maxStructureElements", ++this.structure);
      if (model) this.over("maxModelElements", ++this.models);
    }
  }
  private over(name: "maxStyles" | "maxStructureElements" | "maxTotalAttributes" | "maxModelElements", actual: number): void {
    if (actual > this.limits[name]) throw new ArchiveRefused("archive_limit", name, this.limits[name], actual);
  }
}
function delimiters(chars: string): Uint8Array {
  const table = new Uint8Array(256);
  for (const char of chars) table[char.charCodeAt(0)] = 1;
  return table;
}
function span(text: Uint8Array, at: number, ends: Uint8Array): number {
  while (at < text.length && ends[text[at]!] === 0) at++;
  return at;
}
function blanks(text: Uint8Array, at: number): number {
  while (at < text.length && WHITESPACE[text[at]!] === 1) at++;
  return at;
}
function starts(text: Uint8Array, at: number, needle: Uint8Array): boolean {
  if (at + needle.length > text.length) return false;
  for (let i = 0; i < needle.length; i++) if (text[at + i] !== needle[i]) return false;
  return true;
}
function find(text: Uint8Array, needle: Uint8Array, from: number): number {
  let at = from;
  while ((at = text.indexOf(needle[0]!, at)) >= 0) {
    if (starts(text, at, needle)) return at;
    at++;
  }
  return -1;
}
/** An ASCII-markup byte view. UTF8 needs no allocation; wide encodings need half their input. */
function markup(xml: Uint8Array): Uint8Array | null {
  const [a, b, c, d] = xml;
  const little = (a === 0xff && b === 0xfe) || (a === 60 && b === 0 && c !== 0 && d === 0);
  const big = (a === 0xfe && b === 0xff) || (a === 0 && b === 60 && c === 0 && d !== 0);
  if (little || big) {
    const from = (a === 0xff && b === 0xfe) || (a === 0xfe && b === 0xff) ? 2 : 0;
    const out = new Uint8Array(Math.floor((xml.length - from) / 2));
    let used = 0;
    for (let at = from; at + 1 < xml.length; at += 2) {
      const low = xml[at + (little ? 0 : 1)]!, high = xml[at + (little ? 1 : 0)]!;
      if (high !== 0 || low > 127) out[used++] = 128;
      else if (low !== 0) out[used++] = low;
    }
    return out.subarray(0, used);
  }
  if (xml.subarray(0, 4).includes(0) || (a === 0x4c && b === 0x6f && c === 0xa7 && d === 0x94)) return null;
  return xml;
}
