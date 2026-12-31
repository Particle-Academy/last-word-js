import { ArchiveRefused } from "../exceptions";
import type { ArchiveLimits } from "./source-archive";

/** @internal Bounds retained XML work before a tree is built. Mirrors PHP XmlBudget. */
export class XmlBudget {
  private structure = 0;
  private styles = 0;
  private attributes = 0;
  constructor(private readonly limits: Readonly<Required<ArchiveLimits>>) {}

  check(xml: Uint8Array, part: string): void {
    const styleFile = /(?:^|\/)(?:(?:styles|fontTable|numbering|theme[^/]*)\.xml$|theme\/[^/]+\.xml$)/i.test(part);
    const text = markup(xml);
    if (text === null) {
      // The existing tag guard refuses large opaque encodings first.
      for (let i = 0, n = Math.ceil(xml.length / 3); i < n; i++) this.element(styleFile);
      return;
    }
    let at = 0, overflow = 0, styleDepth: number | null = null, certain = true;
    const stack: string[] = [];
    while (true) {
      const open = text.indexOf("<", at);
      if (open < 0) break;
      const close: [string, number] | null = text.startsWith("<!--", open) ? ["-->", 4]
        : text.startsWith("<![CDATA[", open) ? ["]]>", 9] : text.startsWith("<?", open) ? ["?>", 2] : null;
      if (close !== null && certain) {
        const end = text.indexOf(close[0], open + close[1]);
        if (end >= 0 && end - open <= 10000000) { at = end + close[0].length; continue; }
        certain = false;
      }
      const kind = text[open + 1] ?? "";
      if (kind === "/") {
        const from = open + 2, end = span(text, from, " \t\r\n>");
        const name = text.slice(from, end);
        if (overflow > 0) { overflow--; certain = false; }
        else if (stack.pop() !== name) certain = false;
        if (styleDepth !== null && stack.length + overflow <= styleDepth) styleDepth = null;
        at = from; continue;
      }
      if (kind === "" || "!?".includes(kind)) { at = open + 1; continue; }
      const from = open + 1, end = span(text, from, " \t\r\n/<>\"'");
      if (end === from) { certain = false; at = from; continue; }
      const name = text.slice(from, end), local = name.slice(name.lastIndexOf(":") + 1);
      const ownStyle = local === "styles" || local === "automatic-styles";
      this.element(styleFile || styleDepth !== null || ownStyle);
      let cursor = end, closed = false, empty = false;
      while (cursor < text.length) {
        cursor = blanks(text, cursor);
        if (cursor >= text.length || text[cursor] === "<") break;
        if (text[cursor] === ">" || (text[cursor] === "/" && text[cursor + 1] === ">")) {
          empty = text[cursor] === "/"; cursor += empty ? 2 : 1; closed = true; break;
        }
        const end = span(text, cursor, " \t\r\n=/<>'\"");
        if (end === cursor) { certain = false; cursor++; continue; }
        cursor = blanks(text, end);
        if (text[cursor] !== "=") { certain = false; continue; }
        this.over("maxTotalAttributes", ++this.attributes);
        cursor = blanks(text, cursor + 1);
        const quote = text[cursor];
        if (quote === "\"" || quote === "'") {
          cursor = span(text, cursor + 1, quote + "<");
          if (text[cursor] === quote) cursor++;
          else { certain = false; break; }
        } else { certain = false; cursor = span(text, cursor, " \t\r\n<>"); }
      }
      if (closed && !empty) {
        if (ownStyle && styleDepth === null) styleDepth = stack.length + overflow;
        // Uncertain markup may appear deeper than real XML. Bound memory, not counting.
        if (overflow > 0 || stack.length >= 257) { overflow++; certain = false; }
        else stack.push(name);
      }
      at = Math.max(open + 1, cursor);
    }
  }
  private element(style: boolean): void {
    if (style) this.over("maxStyles", ++this.styles);
    else this.over("maxStructureElements", ++this.structure);
  }
  private over(name: "maxStyles" | "maxStructureElements" | "maxTotalAttributes", actual: number): void {
    if (actual > this.limits[name]) throw new ArchiveRefused("archive_limit", name, this.limits[name], actual);
  }
}
function span(text: string, at: number, delimiters: string): number {
  while (at < text.length && !delimiters.includes(text[at]!)) at++;
  return at;
}
function blanks(text: string, at: number): number {
  while (at < text.length && " \t\r\n".includes(text[at]!)) at++;
  return at;
}
/** The same ASCII-markup view as PHP; values are never interpreted. */
function markup(xml: Uint8Array): string | null {
  const [a, b, c, d] = xml;
  const little = (a === 0xff && b === 0xfe) || (a === 60 && b === 0 && c !== 0 && d === 0);
  const big = (a === 0xfe && b === 0xff) || (a === 0 && b === 60 && c === 0 && d !== 0);
  if (little || big) return new TextDecoder(little ? "utf-16le" : "utf-16be").decode(xml).replace(/[^\x00-\x7f]/g, "\x80").replace(/\0/g, "");
  if (xml.subarray(0, 4).includes(0) || (a === 0x4c && b === 0x6f && c === 0xa7 && d === 0x94)) return null;
  return new TextDecoder("windows-1252").decode(xml);
}
