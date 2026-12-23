import { isPlainObject } from "../util";
import { Schema } from "./schema";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

/** Where a run sits: a footnote's or a text box's runs are not body text. */
export type RunWhere = "body" | "footnote" | "band" | "textbox";

/** How deep blocks nest before a walk stops, as PHP's `Portable::MAX_DEPTH`. */
export const MAX_WALK_DEPTH = 64;

type RunFn = (run: Any, path: string, where: RunWhere, ownerPath: string, index: number) => Any;

/** What carries runs. */
export type OwnerKind = "paragraph" | "heading" | "item";
type OwnerFn = (owner: Any, path: string, where: RunWhere, kind: OwnerKind) => Any;

/** What a walk does: `owner` before its runs, and text boxes only where `shapes` says so. */
interface Walk {
  run?: RunFn;
  owner?: OwnerFn;
  shapes: boolean;
}

/**
 * The document with every run replaced by what `fn` returns for it; the input is never
 * modified. Body blocks first (a footnote's runs where its mark is, a break's bands where
 * the break is), then the page's bands. Mirrors PHP `Schema\RunWalk`.
 */
export function mapRuns(doc: Any, fn: RunFn): Any {
  return walk(doc, { run: fn, shapes: true });
}

/**
 * As `mapRuns()`, with every owner of runs -- a paragraph, a heading, a list item -- passed to
 * `owner` before its runs, and no text box walked. Mirrors PHP `Revisions::map()`.
 */
export function mapOwners(doc: Any, owner?: OwnerFn, run?: RunFn): Any {
  return walk(doc, { ...(owner ? { owner } : {}), ...(run ? { run } : {}), shapes: false });
}

function walk(doc: Any, fn: Walk): Any {
  const out: Any = { ...doc };
  if (Array.isArray(out.blocks)) out.blocks = mapBlocks(out.blocks, "/blocks", "body", fn, 0);
  if (isPlainObject(out.page)) out.page = mapPage(out.page, "/page", fn);
  return out;
}

/** Every run, in the order `mapRuns()` meets them. */
export function allRuns(doc: Any): { run: Any; path: string; where: RunWhere }[] {
  const out: { run: Any; path: string; where: RunWhere }[] = [];
  if (!isPlainObject(doc)) return out;
  mapRuns(doc, (run, path, where) => {
    out.push({ run, path, where });
    return run;
  });
  return out;
}

/** A name as Word compares it: ASCII case ignored, nothing else folded. */
export function foldCase(name: string): string {
  return name.replace(/[A-Z]/g, (c) => c.toLowerCase());
}

function mapPage(page: Any, at: string, fn: Walk): Any {
  const out: Any = { ...page };
  for (const kind of Schema.PAGE_BANDS) {
    const band = out[kind];
    if (isPlainObject(band) && Array.isArray(band.blocks)) {
      out[kind] = { ...band, blocks: mapBlocks(band.blocks, `${at}/${kind}/blocks`, "band", fn, 0) };
    }
  }
  return out;
}

function mapBlocks(blocks: Any[], path: string, where: RunWhere, fn: Walk, depth: number): Any[] {
  if (depth > MAX_WALK_DEPTH) return blocks;
  return blocks.map((block, i) => {
    if (!isPlainObject(block)) return block;
    const at = `${path}/${i}`;
    switch (block.type) {
      case "heading":
      case "paragraph":
        return mapOwner(block, at, where, block.type, fn, depth);
      case "list":
        return Array.isArray(block.items) ? { ...block, items: mapItems(block.items, `${at}/items`, where, fn, depth) } : block;
      case "shape":
        // A text box's runs: nothing treats them as body text.
        return fn.shapes && Array.isArray(block.blocks) ? { ...block, blocks: mapBlocks(block.blocks, `${at}/blocks`, where === "body" ? "textbox" : where, fn, depth + 1) } : block;
      case "quote":
        return Array.isArray(block.blocks) ? { ...block, blocks: mapBlocks(block.blocks, `${at}/blocks`, where, fn, depth + 1) } : block;
      case "table":
        if (!Array.isArray(block.rows)) return block;
        return {
          ...block,
          rows: block.rows.map((row: Any, r: number) =>
            isPlainObject(row) && Array.isArray(row.cells)
              ? {
                  ...row,
                  cells: row.cells.map((cell: Any, c: number) =>
                    isPlainObject(cell) && Array.isArray(cell.blocks)
                      ? { ...cell, blocks: mapBlocks(cell.blocks, `${at}/rows/${r}/cells/${c}/blocks`, where, fn, depth + 1) }
                      : cell,
                  ),
                }
              : row,
          ),
        };
      case "pageBreak":
        return isPlainObject(block.page) ? { ...block, page: mapPage(block.page, `${at}/page`, fn) } : block;
      default:
        return block;
    }
  });
}

function mapItems(items: Any[], path: string, where: RunWhere, fn: Walk, depth: number): Any[] {
  if (depth > MAX_WALK_DEPTH) return items;
  return items.map((item, i) => {
    if (!isPlainObject(item)) return item;
    const at = `${path}/${i}`;
    const out = mapOwner(item, at, where, "item", fn, depth);
    return Array.isArray(out.children) ? { ...out, children: mapItems(out.children, `${at}/children`, where, fn, depth + 1) } : out;
  });
}

/** A run-bearing block or list item. */
function mapOwner(input: Any, at: string, where: RunWhere, kind: OwnerKind, fn: Walk, depth: number): Any {
  const owner: Any = fn.owner ? fn.owner(input, at, where, kind) : input;
  if (!Array.isArray(owner.runs)) return owner;
  const runs = owner.runs.map((run: Any, j: number) => {
    if (!isPlainObject(run)) return run;
    const path = `${at}/runs/${j}`;
    const out: Any = fn.run ? fn.run(run, path, where, at, j) : run;
    if (!isPlainObject(out.footnote) || !Array.isArray(out.footnote.blocks)) return out;
    const blocks = mapBlocks(out.footnote.blocks, `${path}/footnote/blocks`, where === "body" ? "footnote" : where, fn, depth + 1);
    return { ...out, footnote: { ...out.footnote, blocks } };
  });
  return { ...owner, runs };
}
