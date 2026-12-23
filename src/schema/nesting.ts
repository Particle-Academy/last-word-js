import { isPlainObject } from "../util";
import { MAX_WALK_DEPTH } from "./run-walk";
import { Schema } from "./schema";
import type { Doc, ValidationError } from "./types";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

/**
 * How deep blocks may nest, so that what is written can be opened again: a part's elements
 * nest at most 257 deep, and a reader refuses the whole file past that.
 *
 * Each block around another adds the levels of its own markup: a quote 2, a table 3, a text
 * box 9. Together they may add `MAX_NESTING`; the rest is for the part around them and the
 * deepest thing inside. A header, a footer and a footnote are parts of their own and start
 * again. A fixed ceiling of the format, so it is not an option.
 */
export const MAX_NESTING = 240;

const ADDS = new Map<unknown, number>([["quote", 2], ["table", 3], ["shape", 9]]);

/** A walk of the model goes through this many levels to enter a footnote. */
const NOTE_LEVELS = 3;

/** The document with every block that nests too deep replaced by what it holds, and where each was, the outermost only. */
export function fitNesting(doc: Any): { doc: Any; paths: string[] } {
  const walk = new Fit();
  let out = doc;
  if (Array.isArray(doc.blocks)) out = put(out, "blocks", walk.blocks(doc.blocks, "/blocks", MAX_NESTING, 0));
  if (isPlainObject(doc.page)) out = put(out, "page", walk.page(doc.page, "/page"));
  return { doc: out, paths: walk.paths };
}

/** One error for each block that nests too deep, the outermost of each only. */
export function nestingErrors(doc: Any): ValidationError[] {
  return fitNesting(doc).paths.map((path) => ({
    path,
    message: `blocks nest too deep here: the quotes (2 each), tables (3) and text boxes (9) around a block may add up to ${MAX_NESTING}`,
    code: "nesting_too_deep",
  }));
}

/** A document just read, nested no deeper than the model may be: what is deeper stays without what is around it, and is counted. */
export function readWithinNesting(doc: Doc): Doc {
  const { doc: out, paths } = fitNesting(doc);
  if (paths.length === 0) return doc;
  return { ...out, unrepresented: [...(out.unrepresented ?? []), { where: "/blocks", kind: "nested-block", count: paths.length }] };
}

/** The object with one key set, or itself when that is what it holds. */
const put = (value: Any, key: string, next: Any): Any => (value[key] === next ? value : { ...value, [key]: next });

/**
 * One walk. What is unchanged stays the object it was. List items and footnotes add no markup
 * to what is around them, so levels of every kind are held to what every walk of a document
 * follows (`MAX_WALK_DEPTH`) as well, and no model is too deep to be judged.
 */
class Fit {
  paths: string[] = [];

  page(page: Any, path: string): Any {
    let out = page;
    for (const key of Schema.PAGE_BANDS) {
      const band = out[key];
      if (isPlainObject(band) && Array.isArray(band.blocks)) out = put(out, key, put(band, "blocks", this.blocks(band.blocks, `${path}/${key}/blocks`, MAX_NESTING, 0)));
    }
    return out;
  }

  /** `room` is the markup these blocks may still add, `level` how much is around them. */
  blocks(blocks: Any[], path: string, room: number, level: number): Any[] {
    const out: Any[] = [];
    let changed = false;
    blocks.forEach((block, i) => {
      if (!isPlainObject(block)) {
        out.push(block);
        return;
      }
      const at = `${path}/${i}`;
      const left = room - (ADDS.get(block.type) ?? 0);
      const next = (left < 0 || level >= MAX_WALK_DEPTH) && inner(block) !== null ? null : this.inside(block, at, left, level + 1);
      changed ||= next !== block;
      if (next !== null) out.push(next);
      else {
        this.paths.push(at);
        // None of these holds blocks, so this goes no deeper.
        for (const one of this.blocks(leaves(block), at, MAX_NESTING, level)) out.push(one);
      }
    });
    return changed ? out : blocks;
  }

  private inside(block: Any, at: string, left: number, level: number): Any {
    switch (block.type) {
      case "quote":
      case "shape":
        return Array.isArray(block.blocks) ? put(block, "blocks", this.blocks(block.blocks, `${at}/blocks`, left, level)) : block;
      case "table": {
        if (!Array.isArray(block.rows)) return block;
        const rows = mapped(block.rows, (row, r) =>
          isPlainObject(row) && Array.isArray(row.cells)
            ? put(row, "cells", mapped(row.cells, (cell, c) => (isPlainObject(cell) && Array.isArray(cell.blocks) ? put(cell, "blocks", this.blocks(cell.blocks, `${at}/rows/${r}/cells/${c}/blocks`, left, level)) : cell)))
            : row,
        );
        return put(block, "rows", rows);
      }
      case "list":
        return Array.isArray(block.items) ? put(block, "items", this.items(block.items, `${at}/items`, level)) : block;
      case "pageBreak":
        return isPlainObject(block.page) ? put(block, "page", this.page(block.page, `${at}/page`)) : block;
      default:
        return this.runs(block, at, level);
    }
  }

  private items(items: Any[], path: string, level: number): Any[] {
    let own = items;
    if (level >= MAX_WALK_DEPTH && items.some((item) => isPlainObject(item) && Array.isArray(item.children))) {
      this.paths.push(path);
      own = flatItems(items);
    }
    return mapped(own, (item, i) => {
      if (!isPlainObject(item)) return item;
      const out = this.runs(item, `${path}/${i}`, level);
      return Array.isArray(item.children) ? put(out, "children", this.items(item.children, `${path}/${i}/children`, level + 1)) : out;
    });
  }

  private runs(owner: Any, at: string, level: number): Any {
    if (!Array.isArray(owner.runs)) return owner;
    const runs = mapped(owner.runs, (run, j) => {
      if (!isPlainObject(run) || !isPlainObject(run.footnote) || !Array.isArray((run.footnote as Any).blocks)) return run;
      const path = `${at}/runs/${j}/footnote`;
      if (level + NOTE_LEVELS > MAX_WALK_DEPTH) {
        this.paths.push(path); // footnotes in footnotes, which nothing can hold
        const { footnote: _footnote, ...rest } = run;
        return rest;
      }
      const note: Any = run.footnote;
      return put(run, "footnote", put(note, "blocks", this.blocks(note.blocks, `${path}/blocks`, MAX_NESTING, level + NOTE_LEVELS)));
    });
    return put(owner, "runs", runs);
  }
}

/** `list.map(fn)`, or the list itself when nothing in it changed. */
function mapped(list: Any[], fn: (one: Any, i: number) => Any): Any[] {
  let changed = false;
  const out = list.map((one, i) => {
    const next = fn(one, i);
    changed ||= next !== one;
    return next;
  });
  return changed ? out : list;
}

/** The block lists in a quote, a text box or a table; null for any other block. */
function inner(block: Any): Any[][] | null {
  if (!isPlainObject(block)) return null;
  const b: Any = block;
  if ((b.type === "quote" || b.type === "shape") && Array.isArray(b.blocks)) return [b.blocks];
  if (b.type !== "table" || !Array.isArray(b.rows)) return null;
  return b.rows.flatMap((row: Any) => (Array.isArray(row?.cells) ? row.cells : []).flatMap((cell: Any) => (Array.isArray(cell?.blocks) ? [cell.blocks] : [])));
}

/** What a block holds that holds no blocks itself, in order, however deep. */
function leaves(block: Any): Any[] {
  const out: Any[] = [];
  const stack: Any[] = [block];
  while (stack.length > 0) {
    const one = stack.pop();
    const lists = inner(one);
    if (lists === null) out.push(one);
    else for (let i = lists.length - 1; i >= 0; i--) for (let k = lists[i]!.length - 1; k >= 0; k--) stack.push(lists[i]![k]);
  }
  return out;
}

/** List items with the items under them beside them instead, in order, however deep. */
function flatItems(items: Any[]): Any[] {
  const out: Any[] = [];
  const stack = [...items].reverse();
  while (stack.length > 0) {
    let item = stack.pop();
    if (isPlainObject(item) && Array.isArray((item as Any).children)) {
      const { children, ...rest } = item as Any;
      item = rest;
      for (let k = children.length - 1; k >= 0; k--) stack.push(children[k]);
    }
    out.push(item);
  }
  return out;
}
