import { ArchiveRefused } from "../exceptions";

/**
 * Refuses a part with too many attributes on one element, before it is parsed. This
 * package reads such a part quickly; the parser under the PHP package takes time that
 * grows with the square of their number. One file gets one answer in all of them.
 *
 * What counts is what that parser does, on malformed parts too, because it goes on after
 * most errors. So this does not follow the markup from tag to tag, where one thing read
 * differently hides all that comes after. Every `<` is taken by itself: an attribute
 * cannot hold a `<`, so a tag with too many is a long run without one, and what is taken
 * from it is one well-formed attribute after another. Only a tag found that way is looked
 * at in its place, and it is let through when it is certainly text: in a comment, a CDATA
 * section or a processing instruction, with nothing malformed before it.
 *
 * Dark Slide and Last Word carry the same file; the two are meant to stay the same.
 * Mirrors PHP `Archive\TagLimit`.
 */

const NAME = /[^ \t\r\n=<>"'/]+/y;
const ATTRIBUTE = /[ \t\r\n]+[^ \t\r\n=<>"'/]+[ \t\r\n]*=[ \t\r\n]*(?:"[^"<]*"|'[^'<]*')/y;
const TAG_END = /[ \t\r\n]*\/?[ \t\r\n]*>/y;
const CLOSING_END = /[ \t\r\n]*>/y;
const INSTRUCTION = /<\?[A-Za-z_]/y;
const DECLARATION =
  /^<\?xml[ \t\r\n]+version[ \t\r\n]*=[ \t\r\n]*(?:"[0-9.]+"|'[0-9.]+')(?:[ \t\r\n]+encoding[ \t\r\n]*=[ \t\r\n]*(["'])([A-Za-z0-9._:-]+)\1)?(?:[ \t\r\n]+standalone[ \t\r\n]*=[ \t\r\n]*(["'])(?:yes|no)\3)?[ \t\r\n]*\?>/;

/** Encodings whose bytes below 64 are the characters they are in ASCII, wherever they stand. */
const ASCII_BASED =
  /^(?:utf-?8|utf-?16|us-ascii|ascii|iso-?8859-[0-9]+|latin[0-9]|(?:windows-|cp)125[0-9]|koi8-[a-z]+|shift_jis|sjis|gbk|gb2312|gb18030|big5|euc-[a-z]+)$/i;

/** An attribute with the blank before it takes this many characters at least: ` a=""`. */
const SHORTEST = 5;

/** The PHP package's parser gives up on a longer comment, CDATA section or instruction, and reads on inside it. */
const LONGEST_TEXT = 10_000_000;

/**
 * Throws `ArchiveRefused`: `archive_limit` past `max` attributes, `archive_unsupported` for
 * a part that could hold as many in an encoding this cannot read.
 */
export function checkAttributes(xml: Uint8Array, max: number): void {
  if (xml.length <= SHORTEST * max) return;
  const text = asciiText(xml);
  if (text === null) throw new ArchiveRefused("archive_unsupported", null, null, null, "a part is in an encoding that these files do not use");
  const count = attributesPast(text, max);
  if (count !== null) throw new ArchiveRefused("archive_limit", "maxAttributes", max, count);
}

/** Where the match at `at` ends, or -1. */
function past(pattern: RegExp, text: string, at: number): number {
  pattern.lastIndex = at;
  return pattern.test(text) ? pattern.lastIndex : -1;
}

/** The attributes in a row from `at`, and where they end. */
function attributes(text: string, at: number): [count: number, end: number] {
  let count = 0;
  for (let next = past(ATTRIBUTE, text, at); next >= 0; next = past(ATTRIBUTE, text, at)) {
    count++;
    at = next;
  }
  return [count, at];
}

/** The attributes of the first tag with more than `max`, or null. */
function attributesPast(text: string, max: number): number | null {
  const long = SHORTEST * max;
  let read = 0; // how far the markup was followed
  for (let tag = text.indexOf("<"); tag >= 0 && text.length - tag > long; ) {
    const next = text.indexOf("<", tag + 1);
    const at = tag;
    tag = next;
    if ((next < 0 ? text.length : next) - at - 1 < long || "!?/".includes(text[at + 1]!) || at < read) continue;
    const name = past(NAME, text, at + 1);
    const [count] = attributes(text, name < 0 ? at + 1 : name);
    if (count > max) {
      const end = textAround(text, read, at);
      if (end === null) return count;
      read = end;
    }
  }
  return null;
}

/**
 * Where the comment, CDATA section or instruction that holds the `<` at `tag` ends, following
 * the markup from `at`; null when none does, or when that is not certain.
 */
function textAround(text: string, at: number, tag: number): number | null {
  for (at = text.indexOf("<", at); at >= 0 && at < tag; at = text.indexOf("<", at)) {
    const [open, close] = text.startsWith("<!--", at)
      ? [4, "-->"]
      : text.startsWith("<![CDATA[", at)
        ? [9, "]]>"]
        : past(INSTRUCTION, text, at) >= 0
          ? [2, "?>"]
          : [0, ""];
    if (open > 0) {
      const end = text.indexOf(close, at + open);
      if (end < 0 || end - at > LONGEST_TEXT) return null;
      at = end + close.length;
      if (at > tag) return at;
      continue;
    }
    const closing = text[at + 1] === "/";
    if (!closing && "!?".includes(text[at + 1]!)) return null;
    const name = past(NAME, text, at + (closing ? 2 : 1));
    if (name < 0) return null;
    at = closing ? past(CLOSING_END, text, name) : past(TAG_END, text, attributes(text, name)[1]);
    if (at < 0) return null;
  }
  return null;
}

/** The part with its markup in ASCII, or null when a parser may read it as something else than is seen here. */
function asciiText(xml: Uint8Array): string | null {
  const [a, b, c, d] = xml as unknown as [number, number, number, number];
  const wide = (a === 0xff && b === 0xfe) || (a === 0x3c && b === 0 && c !== 0 && d === 0) ? "le"
    : (a === 0xfe && b === 0xff) || (a === 0 && b === 0x3c && c === 0 && d !== 0) ? "be" : "";
  let text: string;
  let encodings = ASCII_BASED;
  if (wide === "") {
    // A NUL here is UTF-32, and this is `<?xml` in EBCDIC, which some parsers know by sight.
    if (a === 0 || b === 0 || c === 0 || d === 0 || (a === 0x4c && b === 0x6f && c === 0xa7 && d === 0x94)) return null;
    const from = a === 0xef && b === 0xbb && c === 0xbf ? 3 : 0;
    text = new TextDecoder("windows-1252").decode(from > 0 ? xml.subarray(from) : xml);
  } else {
    text = new TextDecoder(`utf-16${wide}`).decode(xml).split("\0").join("");
    encodings = wide === "le" ? /^utf-?(?:8|16(?:le)?)$/i : /^utf-?(?:8|16(?:be)?)$/i;
  }
  if (!/^<\?xml[ \t\r\n]/.test(text)) return text;
  const declared = DECLARATION.exec(text);
  if (declared === null) return null;
  return declared[2] === undefined || encodings.test(declared[2]) ? text : null;
}
