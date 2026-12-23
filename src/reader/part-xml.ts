/**
 * The one way an XML part of an uploaded file gets parsed. Mirrors PHP
 * `Archive\PartXml`.
 *
 * A part carrying a DOCTYPE is refused, because no Office or ODF part has one and
 * an internal subset is the entry point for entity expansion. A refusal looks
 * exactly like malformed XML, so each caller keeps its own handling of a part it
 * cannot read.
 *
 * The check has two halves, and the second is the one that decides:
 *
 * - `prologDeclaresDoctype()` looks at the text before anything is parsed. It reads
 *   only the prolog: searching the whole part for the word would refuse legitimate
 *   text.
 * - Each parser (`parseXml` in `xml.ts`, `parseDom` in `odt/xml-dom.ts`) starts here
 *   and refuses a DOCTYPE it meets itself.
 *
 * This port parses text, so decode a part through `decodePart`: the check then sees
 * what the part actually says, whatever encoding it uses.
 */

/**
 * The deepest element nesting read, the root counting as 1: 257 is read, 258 is
 * refused, in every part and both parsers. PHP and Python refuse at the same depth,
 * and it bounds every recursive walk over a parsed part.
 */
export const MAX_DEPTH = 257;

/** Whether XML 1.0 can hold a character at all. */
export function isXmlChar(code: number): boolean {
  return code === 0x9 || code === 0xa || code === 0xd || (code >= 0x20 && code <= 0xd7ff) || (code >= 0xe000 && code <= 0xfffd) || (code >= 0x10000 && code <= 0x10ffff);
}

/**
 * The `name="value"` pairs of a start tag from `at`, values as written, in one pass:
 * a long run of anything that is not an attribute costs its length and no more.
 */
export function scanAttributes(tag: string, at: number): [name: string, raw: string][] {
  const out: [string, string][] = [];
  const space = (i: number): boolean => " \t\r\n".includes(tag[i]!);
  const n = tag.length;
  while (at < n) {
    while (at < n && (space(at) || tag[at] === "=" || tag[at] === "/")) at++;
    const start = at;
    while (at < n && !space(at) && tag[at] !== "=" && tag[at] !== "/") at++;
    const name = tag.slice(start, at);
    while (at < n && space(at)) at++;
    if (tag[at] !== "=") continue;
    at++;
    while (at < n && space(at)) at++;
    const quote = tag[at];
    if (quote !== '"' && quote !== "'") continue;
    const end = tag.indexOf(quote, at + 1);
    if (end < 0) break;
    if (name !== "") out.push([name, tag.slice(at + 1, end)]);
    at = end + 1;
  }
  return out;
}

/**
 * The namespace prefixes in scope at an element. An element that declares any holds only
 * its own and points at its parent's, so a part of many declarations costs what it says
 * and a lookup costs the nesting, which is capped.
 */
export class NamespaceScope {
  constructor(
    private readonly outer: NamespaceScope | null = null,
    private readonly own: ReadonlyMap<string, string> = new Map(),
  ) {}

  /** The scope inside a start tag with these attributes: this one, unless they declare a namespace. */
  inside(attrs: Iterable<readonly [string, string]>): NamespaceScope {
    let own: Map<string, string> | null = null;
    for (const [key, value] of attrs) {
      if (key === "xmlns" || key.startsWith("xmlns:")) (own ??= new Map()).set(key === "xmlns" ? "" : key.slice(6), value);
    }
    return own === null ? this : new NamespaceScope(this, own);
  }

  /** The namespace a prefix ("" for none) names, or undefined. */
  get(prefix: string): string | undefined {
    for (let scope: NamespaceScope | null = this; scope !== null; scope = scope.outer) {
      const ns = scope.own.get(prefix);
      if (ns !== undefined) return ns;
    }
    return undefined;
  }

  /** The namespace of a qualified element name. */
  of(name: string): string | undefined {
    const colon = name.indexOf(":");
    return this.get(colon < 0 ? "" : name.slice(0, colon));
  }
}

const UTF8 = new TextDecoder();

/** The encoding a part is written in, or null when this port cannot decode it. */
function partEncoding(b: Uint8Array): string | null {
  if (b[0] === 0xff && b[1] === 0xfe) return b[2] === 0 && b[3] === 0 ? null : "utf-16le";
  if (b[0] === 0xfe && b[1] === 0xff) return "utf-16be";
  if (b[0] === 0 && b[1] === 0) return null;
  if (b[0] === 0x3c && b[1] === 0) return b[2] === 0 ? null : "utf-16le";
  if (b[0] === 0 && b[1] === 0x3c) return "utf-16be";
  const start = b[0] === 0xef && b[1] === 0xbb && b[2] === 0xbf ? 3 : 0;
  const head = String.fromCharCode(...b.subarray(start, start + 200));
  const label = /^<\?xml\s[^>]*?encoding\s*=\s*["']([A-Za-z0-9._-]+)["']/.exec(head)?.[1]?.toLowerCase();
  // Bytes that got this far are not UTF-16, whatever the declaration claims.
  if (label === undefined || label === "utf-8" || label.startsWith("utf-16") || label === "utf16") return "utf-8";
  try {
    new TextDecoder(label);
    return label;
  } catch {
    return null;
  }
}

function decodeOrNull(bytes: Uint8Array): string | null {
  const encoding = partEncoding(bytes);
  if (encoding === null) return null;
  return encoding === "utf-8" ? UTF8.decode(bytes) : new TextDecoder(encoding).decode(bytes);
}

/** A part's text, or "" when this port cannot decode it, which parses as nothing. */
export function decodePart(bytes: Uint8Array): string {
  return decodeOrNull(bytes) ?? "";
}

/** A part's text, or null when its bytes are not valid in the encoding it says it is in. */
export function decodeExactly(bytes: Uint8Array): string | null {
  const encoding = partEncoding(bytes);
  if (encoding === null) return null;
  try {
    return new TextDecoder(encoding, { fatal: true }).decode(bytes);
  } catch {
    return null;
  }
}

/** Whether a part is refused, as opposed to merely malformed or fine. */
export function partIsRefused(bytes: Uint8Array): boolean {
  const text = decodeOrNull(bytes);
  return text === null || declaresDoctype(text);
}

/** A DOCTYPE at this offset. Names are case-sensitive in XML; the check is not, on purpose. */
function doctypeAt(xml: string, at: number): boolean {
  return xml.slice(at, at + 9).toUpperCase() === "<!DOCTYPE";
}

/** Whether a DOCTYPE comes before the root element. */
export function prologDeclaresDoctype(source: string): boolean {
  const xml = source.slice(0, 4).includes("\0") ? source.split("\0").join("") : source;
  let at = 0;
  while (at < xml.length && (xml[at] === "﻿" || xml[at] === "�" || xml[at] === "ÿ" || xml[at] === "þ")) at++;
  for (;;) {
    while (at < xml.length && " \t\r\n".includes(xml[at]!)) at++;
    const close = xml.startsWith("<?", at) ? "?>" : xml.startsWith("<!--", at) ? "-->" : null;
    if (close === null) return doctypeAt(xml, at);
    const end = xml.indexOf(close, at);
    if (end < 0) return false;
    at = end + close.length;
  }
}

/**
 * Whether a part declares a DOCTYPE, for a part that is carried or named in an error
 * rather than read. It walks the part as the parsers do, skipping comments, CDATA and
 * processing instructions, so a part that merely mentions the word is not one.
 */
export function declaresDoctype(xml: string): boolean {
  if (prologDeclaresDoctype(xml)) return true;
  let at = 0;
  for (;;) {
    const open = xml.indexOf("<!", at);
    if (open < 0) return false;
    if (xml.startsWith("<!--", open)) {
      const end = xml.indexOf("-->", open);
      if (end < 0) return false;
      at = end + 3;
    } else if (xml.startsWith("<![CDATA[", open)) {
      const end = xml.indexOf("]]>", open);
      if (end < 0) return false;
      at = end + 3;
    } else if (doctypeAt(xml, open)) {
      return true;
    } else {
      at = open + 2;
    }
  }
}
