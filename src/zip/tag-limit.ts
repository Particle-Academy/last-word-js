import { ArchiveRefused } from "../exceptions";

/**
 * Refuses a part that would keep a parser busy, before it is parsed. This package reads such
 * a part quickly; the parser under the PHP package does not. One file gets one answer in all
 * of them. Two things take that parser time out of proportion to a part's length:
 *
 * - the attributes of ONE element, each of which is compared with all the others;
 * - names times namespace declarations: for the name of each element and of each prefixed
 *   attribute the declarations in scope are looked through. What is limited is that work, the
 *   declarations in scope added up over the elements and attributes.
 *
 * What counts is what that parser does, on malformed parts too, because it goes on after
 * most errors. The attribute count therefore does not follow the markup from tag to tag,
 * where one thing read differently hides all that comes after. Every `<` is taken by itself:
 * an attribute cannot hold a `<`, so a tag with too many is a long run without one, and what
 * is taken from it is one well-formed attribute after another. Only a tag found that way is
 * looked at in its place, and it is let through when it is certainly text: in a comment, a
 * CDATA section or a processing instruction, with nothing malformed before it. The namespace
 * count does follow the markup, and from the first thing that is not certain takes every
 * declaration as in scope everywhere.
 *
 * Dark Slide and Last Word carry the same file; the two are meant to stay the same. Only
 * `refuse()` belongs to the package. Mirrors PHP `Archive\TagLimit`.
 */

const NAME = /[^ \t\r\n=<>"'/]+/y;
const ATTRIBUTE = /[ \t\r\n]+[^ \t\r\n=<>"'/]+[ \t\r\n]*=[ \t\r\n]*(?:"[^"<]*"|'[^'<]*')/y;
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

/** Deeper than the PHP package's parser goes; elements in elements are not followed further. */
const DEEPEST = 300;

/** A shorter part is not worth a look. */
const SHORT = 1280;

/** A part whose names times declarations are fewer than this is not followed; that product is its count. */
const FEW = 100_000;

/**
 * The namespace lookups of a file: `lookups`, those of its parts checked before, and this part's.
 * Throws `ArchiveRefused`: `archive_limit` past `maxAttributes` on one element or `maxLookups`
 * in the file, `archive_unsupported` for a part in an encoding this cannot read.
 */
export function checkTags(xml: Uint8Array, maxAttributes: number, maxLookups: number, lookups = 0): number {
  if (xml.length <= Math.min(SHORT, SHORTEST * maxAttributes)) return lookups;
  const text = asciiText(xml);
  if (text === null) return refuse();
  const count = attributesPast(text, maxAttributes);
  if (count !== null) refuse("maxAttributes", maxAttributes, count);
  lookups += namespaceLookups(text);
  return lookups > maxLookups ? refuse("maxNamespaceLookups", maxLookups, lookups) : lookups;
}

/** One limit exceeded, or without one an encoding this cannot read. */
function refuse(limit: string | null = null, max = 0, actual = 0): never {
  throw limit === null
    ? new ArchiveRefused("archive_unsupported", null, null, null, "a part is in an encoding that these files do not use")
    : new ArchiveRefused("archive_limit", limit, max, actual);
}

/**
 * The namespace declarations in scope, added up over the elements and attributes: at every
 * `<` that begins no end tag and every `=`, wherever it stands. Never fewer than there are.
 */
function namespaceLookups(text: string): number {
  const declared = occurrences(text, "xmlns", 0);
  if (declared * names(text, 0, text.length) <= FEW) return declared * names(text, 0, text.length);
  const around: number[] = []; // the declarations in scope outside each element around this place
  const last = text.lastIndexOf("xmlns"); // past it the scope only shrinks
  let lookups = 0;
  let scope = 0; // and here
  for (let at = 0; at < text.length; ) {
    if (at > last) return lookups + scope * names(text, at, text.length);
    let end: number | null;
    const next = text[at] === "<" ? (text[at + 1] ?? "") : "";
    if (next === "" || next === "!" || next === "?") {
      const following = next === "" ? text.indexOf("<", at + 1) : -1;
      end = next !== "" ? textEnd(text, at) : following < 0 ? text.length : following;
      if (end !== null) lookups += scope * names(text, at, end);
    } else {
      const tag = tagAt(text, at);
      end = tag === null || (next === "/" ? around.length === 0 : around.length >= DEEPEST) ? null : tag.end;
      if (end !== null && next === "/") {
        scope = around.pop()!;
      } else if (end !== null) {
        const inside = scope + tag!.declared;
        lookups += inside * names(text, at, end);
        if (!tag!.empty) {
          around.push(scope);
          scope = inside;
        }
      }
    }
    if (end === null) return lookups + (scope + occurrences(text, "xmlns", at)) * names(text, at, text.length);
    at = end;
  }
  return lookups;
}

function occurrences(text: string, word: string, from: number): number {
  let count = 0;
  for (let at = text.indexOf(word, from); at >= 0; at = text.indexOf(word, at + word.length)) count++;
  return count;
}

/** At least the elements and attributes that begin between two places. */
function names(text: string, from: number, to: number): number {
  let count = 0;
  for (let i = from; i < to; i++) {
    const c = text.charCodeAt(i);
    if (c === 0x3d || (c === 0x3c && (i + 1 === to || text.charCodeAt(i + 1) !== 0x2f))) count++;
  }
  return count;
}

const isBlank = (c: number): boolean => c === 0x20 || c === 0x0a || c === 0x0d || c === 0x09;
/** What ends a name: a blank, the end, or one of `= < > " ' /`. */
const endsName = (c: number): boolean =>
  isBlank(c) || c === 0x3d || c === 0x3c || c === 0x3e || c === 0x22 || c === 0x27 || c === 0x2f || Number.isNaN(c);

/** The well-formed tag at `at`: where it ends, how many namespaces it declares, and whether it is an empty element. */
function tagAt(text: string, at: number): { end: number; declared: number; empty: boolean } | null {
  const closing = text[at + 1] === "/";
  let i = at + (closing ? 2 : 1);
  const name = i;
  while (!endsName(text.charCodeAt(i))) i++;
  if (i === name) return null;
  let declared = 0;
  for (;;) {
    const blank = i;
    while (isBlank(text.charCodeAt(i))) i++;
    if (closing || i === blank || endsName(text.charCodeAt(i))) break;
    if (text.startsWith("xmlns", i)) declared++;
    while (!endsName(text.charCodeAt(i))) i++;
    while (isBlank(text.charCodeAt(i))) i++;
    if (text[i++] !== "=") return null;
    while (isBlank(text.charCodeAt(i))) i++;
    const quote = text.charCodeAt(i++);
    if (quote !== 0x22 && quote !== 0x27) return null;
    for (let c = text.charCodeAt(i); c !== quote; c = text.charCodeAt(++i)) if (c === 0x3c || Number.isNaN(c)) return null;
    i++;
  }
  const empty = !closing && text[i] === "/";
  if (empty) for (i++; isBlank(text.charCodeAt(i)); ) i++;
  return text[i] === ">" ? { end: i + 1, declared, empty } : null;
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
    const end = textEnd(text, at);
    if (end !== null && end > tag) return end;
    const past = end ?? tagAt(text, at)?.end;
    if (past === undefined) return null;
    at = past;
  }
  return null;
}

/** Where the comment, CDATA section or instruction that begins at `at` ends; null when none does, or when that is not certain. */
function textEnd(text: string, at: number): number | null {
  if (text[at + 1] !== "!" && text[at + 1] !== "?") return null;
  const [open, close] = text.startsWith("<!--", at)
    ? [4, "-->"]
    : text.startsWith("<![CDATA[", at)
      ? [9, "]]>"]
      : past(INSTRUCTION, text, at) >= 0
        ? [2, "?>"]
        : [0, ""];
  if (open === 0) return null;
  const end = text.indexOf(close, at + open);
  return end < 0 || end - at > LONGEST_TEXT ? null : end + close.length;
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
