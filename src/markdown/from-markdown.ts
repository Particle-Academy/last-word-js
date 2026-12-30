/**
 * GFM markdown → Doc — the Editor bridge. Hand-rolled line-based block parser
 * plus an inline tokenizer (bold/italic/strike/code/links with backslash
 * escapes). No external markdown dependency. Mirrors PHP
 * `Markdown\MarkdownBridge::fromMarkdown`.
 */

import { MAX_NESTING } from "../schema/nesting";
import { mergeRuns } from "../reader/docx-reader";
import type { Block, Doc, ListItem, Run } from "../schema/types";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

// With `s`, U+2028 is text in a line, as it is in PHP; without it, each space of a long run is tried as the last.
const HEADING_RE = /^(#{1,6})\s+(.*)$/s;
const HR_RE = /^(-{3,}|\*{3,}|_{3,})\s*$/;
const FENCE_RE = /^```(.*)$/;
const LIST_RE = /^(\s*)([-*+]|\d{1,9}\.)\s+(.*)$/s;
const IMAGE_LINE_RE = /^!\[((?:\\.|[^\]\\])*)\]\(([^)]*)\)\s*$/;
const TABLE_SEP_CELL_RE = /^:?-{3,}:?$/;

/** Quotes in quotes a document may hold: what is deeper is read as text of the last one. */
const MAX_QUOTES = MAX_NESTING / 2;

export function fromMarkdown(markdown: string): Doc {
  const lines = String(markdown ?? "")
    .replace(/\r\n?/g, "\n")
    .split("\n");
  return { blocks: parseBlocks(lines) };
}

function parseBlocks(lines: string[], quotes = 0): Block[] {
  const blocks: Block[] = [];
  let i = 0;

  while (i < lines.length) {
    const line = lines[i]!;

    if (line.trim() === "") {
      i++;
      continue;
    }

    // Fenced code block
    const fence = FENCE_RE.exec(line);
    if (fence) {
      const language = fence[1]!.trim();
      const body: string[] = [];
      i++;
      while (i < lines.length && !/^```\s*$/.test(lines[i]!)) {
        body.push(lines[i]!);
        i++;
      }
      i++; // closing fence (or EOF)
      const block: Any = { type: "code", text: body.join("\n") };
      if (language !== "") block.language = language;
      blocks.push(reorderCode(block));
      continue;
    }

    // Heading
    const heading = HEADING_RE.exec(line);
    if (heading) {
      blocks.push({
        type: "heading",
        level: heading[1]!.length as 1 | 2 | 3 | 4 | 5 | 6,
        runs: parseInline(heading[2]!),
      });
      i++;
      continue;
    }

    // Horizontal rule
    if (HR_RE.test(line)) {
      blocks.push({ type: "hr" });
      i++;
      continue;
    }

    // Blockquote
    if (line.startsWith(">")) {
      const inner: string[] = [];
      while (i < lines.length && lines[i]!.startsWith(">")) {
        inner.push(lines[i]!.replace(quotes + 1 < MAX_QUOTES ? /^> ?/ : /^[> ]+/, ""));
        i++;
      }
      blocks.push({ type: "quote", blocks: parseBlocks(inner, quotes + 1) });
      continue;
    }

    // Table
    if (line.trimStart().startsWith("|") && i + 1 < lines.length && isTableSeparator(lines[i + 1]!)) {
      const rows: Any[] = [];
      const headerCells = splitTableRow(line);
      rows.push({ header: true, cells: headerCells });
      i += 2; // header + separator
      while (i < lines.length && lines[i]!.trimStart().startsWith("|")) {
        rows.push({ cells: splitTableRow(lines[i]!) });
        i++;
      }
      blocks.push({ type: "table", rows } as Block);
      continue;
    }

    // List
    if (LIST_RE.test(line)) {
      const entries: { indent: number; ordered: boolean; content: string }[] = [];
      while (i < lines.length) {
        const m = LIST_RE.exec(lines[i]!);
        if (!m) break;
        entries.push({
          indent: m[1]!.length,
          ordered: /\d/.test(m[2]![0]!),
          content: m[3]!,
        });
        i++;
      }
      blocks.push(buildListBlock(entries));
      continue;
    }

    // Standalone image
    const image = IMAGE_LINE_RE.exec(line);
    if (image) {
      const block: Any = { type: "image", src: image[2]! };
      const alt = image[1]!.replace(/\\([[\]\\])/g, "$1");
      if (alt !== "") block.alt = alt;
      blocks.push(block as Block);
      i++;
      continue;
    }

    // Paragraph: consecutive plain lines soft-wrapped with a space.
    const para: string[] = [line];
    i++;
    while (i < lines.length && lines[i]!.trim() !== "" && !isBlockStart(lines[i]!)) {
      para.push(lines[i]!);
      i++;
    }
    blocks.push({ type: "paragraph", runs: parseInline(para.join(" ")) });
  }

  return blocks;
}

function isBlockStart(line: string): boolean {
  return (
    HEADING_RE.test(line) ||
    HR_RE.test(line) ||
    FENCE_RE.test(line) ||
    LIST_RE.test(line) ||
    IMAGE_LINE_RE.test(line) ||
    line.startsWith(">") ||
    line.trimStart().startsWith("|")
  );
}

// ── Lists ───────────────────────────────────────────────────────────────────

function buildListBlock(entries: { indent: number; ordered: boolean; content: string }[]): Block {
  const root: ListItem[] = [];
  const stack: { indent: number; items: ListItem[]; last: ListItem | null }[] = [
    { indent: entries[0]?.indent ?? 0, items: root, last: null },
  ];

  for (const entry of entries) {
    while (stack.length > 1 && entry.indent < stack[stack.length - 1]!.indent) {
      stack.pop();
    }
    let top = stack[stack.length - 1]!;
    if (entry.indent > top.indent && top.last) {
      if (!top.last.children) top.last.children = [];
      stack.push({ indent: entry.indent, items: top.last.children, last: null });
      top = stack[stack.length - 1]!;
    }
    const item: ListItem = { runs: parseInline(entry.content) };
    top.items.push(item);
    top.last = item;
  }

  const ordered = entries[0]?.ordered === true;
  return (ordered ? { type: "list", ordered: true, items: root } : { type: "list", items: root }) as Block;
}

// ── Tables ──────────────────────────────────────────────────────────────────

function splitTableRow(line: string): Any[] {
  let s = line.trim();
  if (s.startsWith("|")) s = s.slice(1);

  const cells: string[] = [];
  let buf = "";
  for (let i = 0; i < s.length; i++) {
    const ch = s[i]!;
    if (ch === "\\" && i + 1 < s.length) {
      // GFM: `\|` is a pipe wherever it stands in a cell, code and links included.
      buf += s[i + 1] === "|" ? "|" : ch + s[i + 1]!;
      i++;
      continue;
    }
    if (ch === "|") {
      cells.push(buf);
      buf = "";
      if (i === s.length - 1) return cells.map(tableCell); // the pipe that ends the row
      continue;
    }
    buf += ch;
  }
  cells.push(buf);

  return cells.map(tableCell);
}

const tableCell = (text: string): Any => ({ blocks: [{ type: "paragraph", runs: parseInline(text.trim()) }] });

/** `| --- | :---: |`, the outer pipes optional. */
function isTableSeparator(line: string): boolean {
  let s = line.trim();
  if (s.startsWith("|")) s = s.slice(1);
  if (s.endsWith("|")) s = s.slice(0, -1);
  return s.split("|").every((cell) => TABLE_SEP_CELL_RE.test(cell.trim()));
}

// ── Inline tokenizer ────────────────────────────────────────────────────────

const PUNCT_RE = /[!-/:-@[-`{-~]/;
const WORD_RE = /[A-Za-z0-9_]/;

/** The words of a link being read: what holds around them, and where the text goes on. */
interface OpenLink {
  resume: number;
  start: number;
  len: number;
  url: string | undefined;
  marks: Marks;
  outer: Marks;
}

interface Marks {
  bold: boolean;
  italic: boolean;
  strike: boolean;
}

const NO_MARKS: Marks = { bold: false, italic: false, strike: false };

/**
 * One line of markdown as runs, in one pass: the partner of a bracket and the end of a code
 * span come from an index of the text (`Partners`), as looking for each from where it opens
 * costs the rest of the text every time. The words of a link are read in place, not by a
 * call for each link in a link.
 */
export function parseInline(text: string): Run[] {
  const runs: Run[] = [];
  const partners = new Partners(text);
  const links: OpenLink[] = [];
  let buf = "";
  let { bold, italic, strike } = NO_MARKS;
  let i = 0;
  // The words being read: those of the link that is open, or the whole text.
  let start = 0;
  let len = text.length;
  let outer = NO_MARKS;
  let url: string | undefined;

  const marks = (): Marks => ({ bold: bold || outer.bold, italic: italic || outer.italic, strike: strike || outer.strike });
  const flush = (): void => {
    if (buf !== "") {
      runs.push(makeRun(buf, marks(), false, url));
      buf = "";
    }
  };

  for (;;) {
    if (i >= len) {
      flush();
      const link = links.pop();
      if (link === undefined) break;
      ({ resume: i, start, len, url, outer } = link);
      ({ bold, italic, strike } = link.marks);
      continue;
    }

    const ch = text[i]!;
    const two = i + 1 < len ? ch + text[i + 1]! : ch;

    // Backslash escape
    if (ch === "\\" && i + 1 < len && PUNCT_RE.test(text[i + 1]!)) {
      buf += text[i + 1]!;
      i += 2;
      continue;
    }

    // Code span (single or multi-backtick fence)
    if (ch === "`") {
      const span = partners.codeSpan(i, len);
      buf += "`".repeat(span.literal);
      i += span.literal;
      if (span.fence > 0) {
        flush();
        let content = text.slice(i + span.fence, span.end);
        if (span.fence > 1) content = content.replace(/^ /, "").replace(/ $/, "");
        runs.push(makeRun(content, marks(), true, url));
        i = span.end + span.fence;
      }
      continue;
    }

    // Bold
    if (two === "**" || two === "__") {
      flush();
      bold = !bold;
      i += 2;
      continue;
    }

    // Strikethrough
    if (two === "~~") {
      flush();
      strike = !strike;
      i += 2;
      continue;
    }

    // Italic via *
    if (ch === "*") {
      flush();
      italic = !italic;
      i++;
      continue;
    }

    // Italic via _ (word-boundary aware so snake_case survives)
    if (ch === "_") {
      const prev = i > start ? text[i - 1]! : " ";
      const next = i + 1 < len ? text[i + 1]! : " ";
      if ((!italic && !WORD_RE.test(prev)) || (italic && !WORD_RE.test(next))) {
        flush();
        italic = !italic;
        i++;
        continue;
      }
      buf += ch;
      i++;
      continue;
    }

    // Link
    if (ch === "[") {
      const match = partners.link(i, len);
      if (match) {
        flush();
        links.push({ resume: match.end, start, len, url, marks: { bold, italic, strike }, outer });
        outer = marks();
        ({ bold, italic, strike } = NO_MARKS);
        url ??= match.url; // of a link in a link, the outer one holds
        start = ++i;
        len = match.labelEnd;
        continue;
      }
      buf += ch;
      i++;
      continue;
    }

    // Inline image: degrade to its alt text (the model has no inline images).
    if (ch === "!" && text[i + 1] === "[" && i + 1 < len) {
      const match = partners.link(i + 1, len);
      if (match) {
        buf += text.slice(i + 2, match.labelEnd).replace(/\\([[\]\\])/g, "$1");
        i = match.end;
        continue;
      }
    }

    buf += ch;
    i++;
  }

  return mergeRuns(runs);
}

/** Where in a line of markdown a link and a code span end, each found once. */
class Partners {
  /** For each "[" the "]" that closes it, and for each "(" after one the ")" that ends the address; 0 for none. */
  private closes: Uint32Array | null = null;
  /** Every run of backticks as [start, length], and the first that may still lie ahead. */
  private ticks: [number, number][] | null = null;
  private tick = 0;

  constructor(private readonly text: string) {}

  link(at: number, limit: number): { labelEnd: number; url: string; end: number } | null {
    const closes = (this.closes ??= this.index());
    const labelEnd = closes[at]!;
    if (labelEnd === 0 || labelEnd >= limit || this.text[labelEnd + 1] !== "(") return null;
    const end = closes[labelEnd + 1]!;
    if (end === 0 || end >= limit) return null;
    return { labelEnd, url: this.text.slice(labelEnd + 2, end), end: end + 1 };
  }

  private index(): Uint32Array {
    const { text } = this;
    const closes = new Uint32Array(text.length);
    const brackets: number[] = [];
    let parens: number[] = [];
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (ch === "\\") i++;
      else if (ch === "[") brackets.push(i);
      else if (ch === "]") {
        const open = brackets.pop();
        if (open !== undefined) closes[open] = i;
        if (text[i + 1] === "(") parens.push(i + 1);
      } else if (ch === ")") {
        for (const open of parens) closes[open] = i;
        parens = [];
      }
    }
    return closes;
  }

  /**
   * What the backticks at `at` are: `literal` of them are text, then a fence of `fence` (0 for
   * none) whose code ends at `end`. The longest fence that something closes, as a search for
   * the whole run, then for one less, and so on, would find.
   */
  codeSpan(at: number, limit: number): { literal: number; fence: number; end: number } {
    const { text } = this;
    let run = 0;
    while (at + run < limit && text[at + run] === "`") run++;
    const ticks = (this.ticks ??= [...text.matchAll(/`+/g)].map((m) => [m.index, m[0].length]));
    while (this.tick < ticks.length && ticks[this.tick]![0] < at + run) this.tick++;
    let best: [number, number] | null = null;
    for (let t = this.tick; t < ticks.length && ticks[t]![0] < limit; t++) {
      const [, length] = ticks[t]!;
      if (best === null || length > best[1]) best = ticks[t]!;
      if (length >= run) break;
    }
    if (best === null) return { literal: run, fence: 0, end: 0 };
    const fence = Math.min(run, best[1]);
    return { literal: run - fence, fence, end: best[0] };
  }
}

function makeRun(text: string, { bold, italic, strike }: Marks, code: boolean, link: string | undefined): Run {
  const run: Run = { text };
  if (bold) run.bold = true;
  if (italic) run.italic = true;
  if (strike) run.strike = true;
  if (code) run.code = true;
  if (link !== undefined) run.link = link;
  return run;
}

/** Keep `language` before `text` for stable JSON output (cosmetic only). */
function reorderCode(block: Any): Block {
  if (block.language === undefined) return block as Block;
  return { type: "code", language: block.language, text: block.text } as Block;
}
