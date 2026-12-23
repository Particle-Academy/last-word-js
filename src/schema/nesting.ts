import { isPlainObject } from "../util";
import { unzipSync } from "../zip";
import { DocxWriter } from "../writer/docx-writer";
import { MAX_DEPTH } from "../reader/part-xml";
import { MAX_WALK_DEPTH } from "./run-walk";
import { Schema } from "./schema";
import type { Doc, ValidationError } from "./types";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

/** The levels the writer puts around the blocks of each: `w:sdt/w:sdtContent`, `w:tbl/w:tr/w:tc`, and a paragraph to `w:txbxContent`. */
const LEVELS = { quote: 2, cell: 3, shape: 11 };

/** The level a block of the body or of a footnote is at, and one of a header or footer. */
const BODY_LEVEL = 3;
const BAND_LEVEL = 2;

/** More levels than the writer puts inside any block that holds no blocks. */
const INSIDE_A_BLOCK = 20;

/**
 * The error for a document the writer would nest past the most elements the reader takes
 * (`MAX_DEPTH`), or whose list items nest past what any walk of the model reaches; null for
 * every other. Counted with a stack, so no model is too deep to be judged.
 *
 * `written`: near the limit it is the markup that decides, so the document is written and
 * measured. Only for a document with no other error.
 */
export function nestingError(doc: Any, written: boolean): ValidationError | null {
  const stack: { list: Any[]; level: number; items: number; path: string }[] = [];
  let deepest = { level: 0, path: "/blocks" };
  const push = (list: unknown, level: number, items: number, path: string): void => {
    if (!Array.isArray(list) || list.length === 0) return;
    if (level > deepest.level) deepest = { level, path };
    stack.push({ list, level, items, path });
  };
  const page = (value: Any, path: string): void => {
    if (!isPlainObject(value)) return;
    for (const key of Schema.PAGE_BANDS) if (isPlainObject(value[key])) push(value[key].blocks, BAND_LEVEL, 0, `${path}/${key}`);
  };
  push(doc.blocks, BODY_LEVEL, 0, "/blocks");
  page(doc.page, "/page");
  while (stack.length > 0) {
    const { list, level, items, path } = stack.pop()!;
    if (level > MAX_DEPTH || items > MAX_WALK_DEPTH) return tooDeep(path);
    for (const [i, one] of list.entries()) {
      if (!isPlainObject(one)) continue;
      const at = path === "/blocks" ? `/blocks/${i}` : path; // the top-level block it is in
      if (Array.isArray(one.runs)) {
        for (const run of one.runs) if (isPlainObject(run?.footnote)) push(run.footnote.blocks, BODY_LEVEL, 0, at);
      }
      if (items > 0) {
        push(one.children, level, items + 1, at);
        continue;
      }
      if (one.type === "list") push(one.items, level, 1, at);
      else if (one.type === "quote") push(one.blocks, level + LEVELS.quote, 0, at);
      else if (one.type === "shape") push(one.blocks, level + LEVELS.shape, 0, at);
      else if (one.type === "pageBreak") page(one.page, `${at}/page`);
      else if (one.type === "table" && Array.isArray(one.rows)) {
        for (const row of one.rows) {
          if (Array.isArray(row?.cells)) for (const cell of row.cells) push(cell?.blocks, level + LEVELS.cell, 0, at);
        }
      }
    }
  }
  return written && deepest.level + INSIDE_A_BLOCK > MAX_DEPTH && writtenDepth(doc) > MAX_DEPTH ? tooDeep(deepest.path) : null;
}

function tooDeep(path: string): ValidationError {
  return { path, message: `blocks nest too deeply: written, they would pass the ${MAX_DEPTH} levels of elements a document may have`, code: "nesting_too_deep" };
}

/** How deep the elements of the document's parts nest once written. */
function writtenDepth(doc: Doc): number {
  let most = 0;
  for (const [name, bytes] of Object.entries(unzipSync(new DocxWriter().toBytes(doc)))) {
    if (!name.startsWith("word/") || !name.endsWith(".xml")) continue;
    let depth = 0;
    for (const tag of new TextDecoder().decode(bytes).matchAll(/<(\/?)[A-Za-z][^>]*?(\/?)>/g)) {
      if (tag[1] === "/") depth--;
      else {
        most = Math.max(most, depth + 1);
        if (tag[2] !== "/") depth++;
      }
    }
  }
  return most;
}
