/**
 * Doc → GFM markdown — the Editor bridge. Hand-rolled (no external markdown
 * dependency), mirroring PHP `Markdown\MarkdownBridge::toMarkdown`.
 *
 * Lossy by design where GFM has no syntax: underline / color / highlight
 * decorations, paragraph alignment, image pixel sizes, and page breaks are
 * dropped. Everything else round-trips through `fromMarkdown`.
 */

import { append } from "../util";
import type { Block, Doc, ListItem, Run } from "../schema/types";
import { Revisions } from "../schema/revisions";
import { chartNum, chartSpec } from "../helpers/chart";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

export function toMarkdown(doc: Doc): string {
  const chunks: string[] = [];
  // GFM has no tracked changes: accepted, so deleted text is never live text.
  for (const block of Revisions.accepted(doc.blocks ?? [])) {
    const md = blockToMarkdown(block as Any);
    if (md !== null) chunks.push(md);
  }
  return chunks.join("\n\n") + (chunks.length > 0 ? "\n" : "");
}

function blockToMarkdown(block: Any, inCell = false): string | null {
  switch (block?.type) {
    case "heading":
      return "#".repeat(clamp(block.level)) + " " + inline(block.runs ?? [], inCell);
    case "paragraph":
      return guardLineStart(inline(block.runs ?? [], inCell));
    case "list":
      return listToMarkdown(block.items ?? [], block.ordered === true, 0, inCell).join("\n");
    case "table":
      return tableToMarkdown(block);
    case "code": {
      if (inCell) return codeSpan(oneLine(String(block.text ?? "")), true);
      const lang = typeof block.language === "string" ? block.language : "";
      return "```" + lang + "\n" + String(block.text ?? "") + "\n```";
    }
    case "quote": {
      const inner = (block.blocks ?? [])
        .map((b: Any) => blockToMarkdown(b, inCell))
        .filter((s: string | null): s is string => s !== null)
        .join("\n\n");
      return inner
        .split("\n")
        .map((line: string) => (line === "" ? ">" : "> " + line))
        .join("\n");
    }
    case "image": {
      const alt = typeof block.alt === "string" ? block.alt : "";
      const src = String(block.src ?? "");
      return `![${alt.replace(/([[\]\\])/g, "\\$1")}](${inCell ? cellLink(src) : src})`;
    }
    case "chart":
      return chartToMarkdown(block);
    case "shape": {
      // A text box's words; the shape itself has no GFM equivalent.
      const inner = (Array.isArray(block.blocks) ? block.blocks : []).map((b: Any) => blockToMarkdown(b, inCell)).filter(Boolean);
      return inner.length === 0 ? null : inner.join("\n\n");
    }
    case "hr":
      return "---";
    case "pageBreak":
    case "columnBreak":
    case "toc":
      return null; // no GFM equivalent
    default:
      return null;
  }
}

function listToMarkdown(items: ListItem[], ordered: boolean, depth: number, inCell = false): string[] {
  const indent = (ordered ? "   " : "  ").repeat(depth);
  const lines: string[] = [];
  items.forEach((item, i) => {
    const marker = ordered ? `${i + 1}. ` : "- ";
    lines.push(indent + marker + inline(item.runs ?? [], inCell));
    if (item.children && item.children.length > 0) {
      append(lines, listToMarkdown(item.children, ordered, depth + 1, inCell));
    }
  });
  return lines;
}

function tableToMarkdown(block: Any): string {
  const rows: Any[] = block.rows ?? [];
  if (rows.length === 0) return "";
  const cols = rows.reduce((most: number, r: Any) => Math.max(most, Array.isArray(r?.cells) ? r.cells.length : 0), 1);

  const lineOf = (row: Any): string => {
    const cells: Any[] = Array.isArray(row?.cells) ? row.cells : [];
    const rendered: string[] = [];
    for (let c = 0; c < cols; c++) {
      rendered.push(cellInline(cells[c]));
    }
    return "| " + rendered.join(" | ") + " |";
  };

  const lines: string[] = [];
  lines.push(lineOf(rows[0]));
  lines.push("| " + Array.from({ length: cols }, () => "---").join(" | ") + " |");
  for (let r = 1; r < rows.length; r++) lines.push(lineOf(rows[r]));
  return lines.join("\n");
}

/**
 * A chart as the data it plots: its title in bold, then a table with a column of
 * categories and one column per series. (Read back, a paragraph and a table --
 * not a chart.) Mirrors PHP `ToMarkdown::chart()`.
 */
function chartToMarkdown(block: Any): string | null {
  const spec = chartSpec(block.option);
  if (spec === null) return null;
  const cell = (text: string): Any => ({ blocks: [{ type: "paragraph", runs: [{ text }] }] });

  const rows: Any[] = [{ cells: [cell(spec.categoryTitle), ...spec.series.map((s) => cell(s.name))] }];
  let count = spec.categories.length;
  for (const s of spec.series) count = Math.max(count, s.values.length);
  for (let r = 0; r < count; r++) {
    const label = spec.categories[r] ?? (spec.categories.length === 0 ? String(r + 1) : "");
    rows.push({ cells: [cell(label), ...spec.series.map((s) => cell(r < s.values.length ? chartNum(s.values[r]!) : ""))] });
  }

  const table = tableToMarkdown({ rows });
  return spec.title !== "" ? inline([{ text: spec.title, bold: true }]) + "\n\n" + table : table;
}

function cellInline(cell: Any): string {
  const blocks: Any[] = Array.isArray(cell?.blocks) ? cell.blocks : [];
  const parts: string[] = [];
  for (const b of blocks) {
    if (b?.type === "paragraph" || b?.type === "heading") parts.push(inline(b.runs ?? [], true));
    else {
      const md = blockToMarkdown(b, true);
      if (md !== null) parts.push(md);
    }
  }
  return escapePipes(oneLine(parts.join(" ")));
}

/** Every pipe that would end the cell written `\|`. A backslash and the character after it are a pair, as GFM reads them. */
function escapePipes(markdown: string): string {
  return markdown.replace(/\\[\s\S]|\|/g, (found) => (found === "|" ? "\\|" : found));
}

// ── Inline runs → markdown ──────────────────────────────────────────────────

function inline(runs: Run[], inCell = false): string {
  let out = "";
  for (const run of runs) {
    out += runToMarkdown(run, inCell);
  }
  return out;
}

function runToMarkdown(run: Run, inCell: boolean): string {
  if (typeof run?.text !== "string") return "";
  if (run.text === "") return ""; // a bookmark's point, or a field nobody has filled in
  const text = oneLine(run.text); // markdown has no line break here
  let s = run.code ? codeSpan(text, inCell) : escapeText(text);
  if (run.bold) s = `**${s}**`;
  if (run.italic) s = `*${s}*`;
  if (run.strike) s = `~~${s}~~`;
  if (run.link) s = `[${s}](${inCell ? cellLink(run.link) : run.link})`;
  return s;
}

const oneLine = (text: string): string => text.replace(/\r\n?|\n/g, " ");

/**
 * Text as a code span. In a cell its pipes are written `\|` ({@link escapePipes}), which GFM
 * reads as a pipe in a code span too. After an odd number of backslashes it cannot be: `\\|`
 * is a backslash and the end of the cell. That backslash and pipe stand as plain text
 * between two spans.
 */
function codeSpan(text: string, inCell: boolean): string {
  if (inCell && text.includes("\\|")) {
    const pieces = text.split("|");
    let out = "";
    let span = "";
    pieces.forEach((piece, i) => {
      if (i === pieces.length - 1) span += piece;
      else if (!endsInEscape(piece)) span += piece + "|";
      else {
        span += piece.slice(0, -1);
        out += (span === "" ? "" : codeSpan(span, false)) + "\\\\\\|";
        span = "";
      }
    });
    return out + (span === "" ? "" : codeSpan(span, false));
  }
  if (!text.includes("`")) return "`" + text + "`";
  return "`` " + text + " ``";
}

/** A link's address inside a table: a pipe or a line end in it would end the cell or the row. */
function cellLink(link: string): string {
  const pieces = link.replace(/\r/g, "%0D").replace(/\n/g, "%0A").split("|");
  return pieces.map((piece, i) => (i === pieces.length - 1 ? piece : piece + (endsInEscape(piece) ? "%7C" : "|"))).join("");
}

/** Whether a text ends in an odd number of backslashes. */
function endsInEscape(text: string): boolean {
  let at = text.length;
  while (at > 0 && text[at - 1] === "\\") at--;
  return (text.length - at) % 2 === 1;
}

function escapeText(text: string): string {
  return text.replace(/([\\`*_~[\]])/g, "\\$1");
}

/** Escape a leading character that would re-parse as block syntax. */
function guardLineStart(text: string): string {
  if (/^(#{1,6} |[-*+] |\d+\. |>|(-{3,}|\*{3,}|_{3,})$|\|)/.test(text)) {
    return "\\" + text;
  }
  return text;
}

function clamp(level: Any): number {
  const n = Number.isFinite(Number(level)) ? Math.trunc(Number(level)) : 1;
  return Math.min(6, Math.max(1, n));
}
