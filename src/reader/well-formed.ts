import { isXmlChar } from "./part-xml";

/**
 * Whether a part is well-formed XML 1.0, to the letter, for a part that is copied into the
 * output as it is: one Word cannot open makes the whole document unreadable. A part that is
 * only read goes through the parsers, which forgive more.
 *
 * What the parsers check already is left to them: elements that balance, one root, the depth,
 * and a DOCTYPE. One pass, no backtracking: a hostile part costs its length.
 */
export function isWellFormed(xml: string): boolean {
  for (const char of xml) if (!isXmlChar(char.codePointAt(0)!)) return false;
  let at = 0;
  if (/^<\?xml[ \t\r\n]/.test(xml)) {
    at = xml.indexOf("?>") + 2;
    if (at < 2 || !DECLARATION.test(xml.slice(0, at))) return false;
  }
  while (at < xml.length) {
    const open = xml.indexOf("<", at);
    const text = xml.slice(at, open < 0 ? xml.length : open);
    if (text.includes("]]>") || !referencesOk(text)) return false;
    if (open < 0) return true;
    if (xml.startsWith("<!--", open)) {
      const end = xml.indexOf("--", open + 4);
      if (end < 0 || xml[end + 2] !== ">") return false;
      at = end + 3;
    } else if (xml.startsWith("<![CDATA[", open)) {
      const end = xml.indexOf("]]>", open + 9);
      if (end < 0) return false;
      at = end + 3;
    } else if (xml.startsWith("<?", open)) {
      const end = xml.indexOf("?>", open + 2);
      if (end < 0) return false;
      const target = nameAt(xml, open + 2);
      const after = xml[open + 2 + target.length] ?? "";
      // The declaration is the part's first characters or nowhere.
      if (target === "" || target.toLowerCase() === "xml" || (open + 2 + target.length !== end && !isSpace(after))) return false;
      at = end + 2;
    } else {
      const end = tagEnd(xml, open + 1);
      if (end < 0 || !tagOk(xml.slice(open + 1, end))) return false;
      at = end + 1;
    }
  }
  return true;
}

const DECLARATION =
  /^<\?xml[ \t\r\n]+version[ \t\r\n]*=[ \t\r\n]*(?:"1[.]\d+"|'1[.]\d+')(?:[ \t\r\n]+encoding[ \t\r\n]*=[ \t\r\n]*(?:"[A-Za-z][\w.-]*"|'[A-Za-z][\w.-]*'))?(?:[ \t\r\n]+standalone[ \t\r\n]*=[ \t\r\n]*(?:"(?:yes|no)"|'(?:yes|no)'))?[ \t\r\n]*\?>$/;

const isSpace = (char: string | undefined): boolean => char === " " || char === "\t" || char === "\r" || char === "\n";

/** Characters a name may start with, and the ones it may only go on with (XML 1.0, fifth edition). */
const NAME_START: [number, number][] = [
  [0x41, 0x5a], [0x5f, 0x5f], [0x61, 0x7a], [0xc0, 0xd6], [0xd8, 0xf6], [0xf8, 0x2ff], [0x370, 0x37d], [0x37f, 0x1fff],
  [0x200c, 0x200d], [0x2070, 0x218f], [0x2c00, 0x2fef], [0x3001, 0xd7ff], [0xf900, 0xfdcf], [0xfdf0, 0xfffd], [0x10000, 0xeffff],
];
const NAME_MORE: [number, number][] = [[0x2d, 0x2e], [0x30, 0x39], [0xb7, 0xb7], [0x300, 0x36f], [0x203f, 0x2040]];
const isIn = (ranges: [number, number][], code: number): boolean => ranges.some(([from, to]) => code >= from && code <= to);

/** The name at a place, "" for none: at most one colon, with a name on both sides of it. */
function nameAt(xml: string, from: number): string {
  let at = from;
  let colon = false;
  let first = true;
  while (at < xml.length) {
    const code = xml.codePointAt(at)!;
    if (code === 0x3a) {
      if (first || colon) return "";
      [colon, first] = [true, true];
    } else if (isIn(NAME_START, code) || (!first && isIn(NAME_MORE, code))) {
      first = false;
    } else {
      break;
    }
    at += code > 0xffff ? 2 : 1;
  }
  return first ? "" : xml.slice(from, at);
}

/** Every `&` starts one of the five entities or a reference to a character XML can hold. */
function referencesOk(text: string): boolean {
  for (let at = text.indexOf("&"); at >= 0; at = text.indexOf("&", at + 1)) {
    const body = /^&(?:(?:amp|lt|gt|quot|apos)|#(\d{1,8})|#x([0-9a-fA-F]{1,8}));/.exec(text.slice(at, at + 12));
    if (body === null) return false;
    const code = body[1] !== undefined ? parseInt(body[1], 10) : body[2] !== undefined ? parseInt(body[2], 16) : 0x20;
    if (!isXmlChar(code)) return false;
  }
  return true;
}

function tagEnd(xml: string, from: number): number {
  let quote = "";
  for (let i = from; i < xml.length; i++) {
    const char = xml[i]!;
    if (quote !== "") {
      if (char === quote) quote = "";
    } else if (char === '"' || char === "'") {
      quote = char;
    } else if (char === ">") {
      return i;
    }
  }
  return -1;
}

/** What is between a tag's `<` and its `>`. */
function tagOk(tag: string): boolean {
  const closing = tag.startsWith("/");
  const name = nameAt(tag, closing ? 1 : 0);
  if (name === "") return false;
  let at = name.length + (closing ? 1 : 0);
  const seen = new Set<string>();
  for (;;) {
    const gap = at;
    while (isSpace(tag[at])) at++;
    if (at === tag.length) return true;
    if (closing) return false;
    if (tag[at] === "/") return at === tag.length - 1;
    const attribute = nameAt(tag, at);
    if (at === gap || attribute === "" || seen.has(attribute)) return false;
    seen.add(attribute);
    at += attribute.length;
    while (isSpace(tag[at])) at++;
    if (tag[at++] !== "=") return false;
    while (isSpace(tag[at])) at++;
    const quote = tag[at];
    if (quote !== '"' && quote !== "'") return false;
    const end = tag.indexOf(quote, at + 1);
    if (end < 0) return false;
    const value = tag.slice(at + 1, end);
    if (value.includes("<") || !referencesOk(value)) return false;
    at = end + 1;
  }
}
