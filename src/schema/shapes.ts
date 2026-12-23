import { append, isNumeric, isPlainObject } from "../util";
import { Anchor, has, isNumber, objectOf, plural, unknownKeys } from "./anchor";
import { MAX_WALK_DEPTH } from "./run-walk";
import type { ValidationError } from "./types";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

type Size = { blocks: number; text: number };

/**
 * Shapes and text boxes: the `shape` block. A DrawingML shape (`wps:wsp`) with a preset
 * geometry, a fill and an outline; with `blocks` it is a text box, and its text is ordinary
 * blocks. Inline by default; with an `anchor`, floating. Mirrors PHP `Schema\Shapes`,
 * messages and codes included.
 *
 * Body only: a header, a footer and a footnote refuse it. A text box holds the body's blocks
 * less chart, pageBreak, toc, columnBreak and another shape, and its runs carry no footnote,
 * bookmark or tracked change. Caps keep one document from asking for unbounded work.
 */
export const Shapes = {
  /** The preset geometries the model names (`a:prstGeom/@prst`); the reader maps any other to `rect` and reports it. */
  GEOMETRIES: [
    "rect", "roundRect", "ellipse", "triangle", "rtTriangle", "diamond",
    "parallelogram", "trapezoid", "pentagon", "hexagon", "octagon", "plus",
    "star5", "heart", "cloud", "can", "cube", "plaque", "snip1Rect", "round1Rect",
    "line", "straightConnector1",
    "rightArrow", "leftArrow", "upArrow", "downArrow", "leftRightArrow", "upDownArrow",
    "chevron", "homePlate",
    "wedgeRectCallout", "wedgeRoundRectCallout", "wedgeEllipseCallout", "cloudCallout",
    "flowChartProcess", "flowChartDecision", "flowChartTerminator", "flowChartDocument",
    "flowChartAlternateProcess", "flowChartInputOutput",
  ] as readonly string[],
  /** Geometries that are a stroke, not an area: one dimension may be 0, and they hold no text. */
  LINES: ["line", "straightConnector1"] as readonly string[],
  /** Arrowheads at either end of an outline. */
  LINE_ENDS: ["none", "triangle", "stealth", "diamond", "oval", "arrow"] as readonly string[],
  OUTLINE_STYLES: ["solid", "dashed", "dotted", "none"] as readonly string[],
  VERTICAL_ALIGNS: ["top", "middle", "bottom"] as readonly string[],
  /** Block types a text box refuses, at any depth. `shape` is refused as `shape_nested`. */
  TEXTBOX_REFUSED_TYPES: ["chart", "pageBreak", "toc", "columnBreak"] as readonly string[],
  /** At most this many shapes in one document. */
  MAX_SHAPES: 1000,
  /** At most this many blocks in one text box, counted at every depth (list items and cells too). */
  MAX_BOX_BLOCKS: 500,
  /** At most this many characters of run and code text in one text box. */
  MAX_BOX_TEXT: 32768,
  /** The largest width or height, in px at 96 dpi: 22 inches. */
  MAX_EXTENT_PX: 2112,
  /** The widest outline, in points. */
  MAX_OUTLINE_WIDTH: 100,
  DEFAULT_OUTLINE_WIDTH: 0.75,
  DEFAULT_OUTLINE_COLOR: "#000000",
  /** What repair and the reader give a shape whose size they cannot use. */
  DEFAULT_WIDTH_PX: 240,
  DEFAULT_HEIGHT_PX: 120,

  isLine: (shape: Any): boolean => Shapes.LINES.includes(shape.geometry ?? "rect"),
  isHex: (value: unknown): value is string => typeof value === "string" && /^#[0-9A-Fa-f]{6}$/.test(value),

  /** Errors for a shape's own keys (not its blocks, which the validator walks). */
  validateOwn(shape: Any, path: string): ValidationError[] {
    const errors: ValidationError[] = [];
    const bad = (key: string, message: string, code = "shape_invalid"): void => void errors.push({ path: `${path}${key}`, message, code });
    const known = Shapes.GEOMETRIES.includes(shape.geometry ?? "rect");
    if (!known) {
      bad("/geometry", "shape geometry must be one of the preset geometries in jsonSchema() (rect, roundRect, ellipse, line, rightArrow, wedgeRectCallout ...)", "shape_geometry_unknown");
    }
    const isLine = known && Shapes.isLine(shape);

    const sizes: number[] = [];
    for (const dim of ["widthPx", "heightPx"]) {
      const value = shape[dim];
      if (value === undefined) bad(`/${dim}`, `shape requires ${dim} (px at 96 dpi)`, "shape_size_invalid");
      else if (!isNumber(value)) bad(`/${dim}`, `shape ${dim} must be a number of px`, "shape_size_invalid");
      else if (value < 0 || value > Shapes.MAX_EXTENT_PX) bad(`/${dim}`, `shape ${dim} must be between 0 and ${Shapes.MAX_EXTENT_PX} px`, "shape_size_invalid");
      else sizes.push(value);
    }
    if (sizes.length === 2) {
      const flat = sizes.filter((v) => v === 0).length;
      if (flat === 2) bad("", "a shape needs a width or a height", "shape_size_invalid");
      else if (flat === 1 && !isLine) bad("", "only a line may be 0 wide or 0 high", "shape_size_invalid");
    }

    if (has(shape, "fill") && !Shapes.isHex(shape.fill)) bad("/fill", "shape fill must be a #RRGGBB hex string; leave it out for no fill");
    if (has(shape, "outline")) append(errors, validateOutline(shape.outline, `${path}/outline`));
    for (const flag of ["flipH", "flipV"]) {
      if (has(shape, flag) && typeof shape[flag] !== "boolean") bad(`/${flag}`, `shape ${flag} must be a boolean`);
    }
    if (has(shape, "alt") && typeof shape.alt !== "string") bad("/alt", "alt must be a string when present");
    if (has(shape, "anchor")) append(errors, Anchor.validate(shape.anchor, `${path}/anchor`));
    const hasBlocks = has(shape, "blocks");
    if (hasBlocks && !Array.isArray(shape.blocks)) bad("/blocks", "a text box's blocks must be a list of blocks");
    else if (hasBlocks && isLine) bad("/blocks", "a line holds no text; use a rect (or another area) for a text box", "shape_text_on_line");
    if (has(shape, "verticalAlign")) {
      if (!Shapes.VERTICAL_ALIGNS.includes(shape.verticalAlign)) bad("/verticalAlign", "verticalAlign must be top, middle or bottom");
      else if (!hasBlocks) bad("/verticalAlign", "verticalAlign places a text box's text; this shape has no blocks");
    }
    return errors;
  },

  /** Errors for what a text box's content may not hold, and how much of it there is. */
  validateContent(blocks: Any[], path: string): ValidationError[] {
    const errors: ValidationError[] = [];
    refuseInBox(blocks, path, errors, 0);
    const size = Shapes.measure(blocks);
    if (size.blocks > Shapes.MAX_BOX_BLOCKS) {
      errors.push(tooLarge(path, `a text box holds at most ${Shapes.MAX_BOX_BLOCKS} blocks, counted at every depth (found ${size.blocks}); continue the text after it`));
    }
    if (size.text > Shapes.MAX_BOX_TEXT) {
      errors.push(tooLarge(path, `a text box holds at most ${Shapes.MAX_BOX_TEXT} characters (found ${size.text}); continue the text after it`));
    }
    return errors;
  },

  /** The block lists inside a block, as [path suffix, blocks]: a quote's, a table's cells', a shape's. */
  children(block: Any): [string, Any[]][] {
    if ((block.type === "quote" || block.type === "shape") && Array.isArray(block.blocks)) return [["blocks", block.blocks]];
    if (block.type !== "table" || !Array.isArray(block.rows)) return [];
    return block.rows.flatMap((row: Any, r: number) =>
      (Array.isArray(row?.cells) ? row.cells : []).flatMap((cell: Any, c: number) =>
        Array.isArray(cell?.blocks) ? [[`rows/${r}/cells/${c}/blocks`, cell.blocks]] : [],
      ),
    );
  },

  /** Blocks at every depth (a list's items and a table's cells count as blocks), and characters of run and code text. */
  measure(blocks: Any[], depth = 0): Size {
    const size: Size = { blocks: 0, text: 0 };
    if (depth > MAX_WALK_DEPTH) return size;
    const add = (more: Size): void => {
      size.blocks += more.blocks;
      size.text += more.text;
    };
    for (const block of blocks) {
      if (!isPlainObject(block)) continue;
      add({ blocks: 1, text: runText(block.runs) + (typeof block.text === "string" ? length(block.text) : 0) });
      add(measureItems(block.items, depth));
      for (const [, inner] of Shapes.children(block)) {
        add(Shapes.measure(inner, depth + 1));
        size.blocks++;
      }
    }
    return size;
  },

  /** Every shape in a list of blocks, at any depth (text boxes included). */
  count(blocks: Any[]): number {
    return shapesIn(blocks, 0).length;
  },

  /**
   * A text box's blocks split where they stop fitting: what stays inside, and what continues
   * after the box. Whole blocks only, in order. Shared by repair and the reader, so a hostile
   * file and a hostile agent end with the same document.
   */
  fit<T>(blocks: T[]): [kept: T[], over: T[]] {
    const used: Size = { blocks: 0, text: 0 };
    for (const [i, block] of blocks.entries()) {
      const size = Shapes.measure([block]);
      used.blocks += size.blocks;
      used.text += size.text;
      if (used.blocks > Shapes.MAX_BOX_BLOCKS || used.text > Shapes.MAX_BOX_TEXT) return [blocks.slice(0, i), blocks.slice(i)];
    }
    return [blocks, []];
  },

  /**
   * Blocks with every shape among them replaced by its own blocks: what a shape becomes where
   * the model cannot hold one. Its text stays in the document.
   */
  flatten(blocks: Any, depth = 0): Any[] {
    if (!Array.isArray(blocks)) return [];
    return blocks.filter(isPlainObject).flatMap((block: Any) => {
      if (block.type !== "shape") return [block];
      return depth <= MAX_WALK_DEPTH ? Shapes.flatten(block.blocks, depth + 1) : [];
    });
  },

  /** describe()'s line: "Shapes: 3 (2 text boxes, 1 floating)", or null for none. */
  describe(blocks: Any[]): string | null {
    const all = shapesIn(blocks, 0);
    if (all.length === 0) return null;
    const boxes = all.filter((shape) => has(shape, "blocks")).length;
    const floating = all.filter((shape) => objectOf(shape.anchor) !== null).length;
    return `Shapes: ${all.length} (${boxes} text box${boxes === 1 ? "" : "es"}, ${floating} floating)`;
  },

  /** A shape's own keys, each one the model cannot use made the nearest it can. `block` is the repairer's own copy. */
  repairKeys(block: Any, path: string, notes: ValidationError[]): void {
    const note = (key: string, message: string): void => void notes.push({ path: `${path}/${key}`, message });
    if (has(block, "geometry") && !Shapes.GEOMETRIES.includes(block.geometry)) {
      delete block.geometry;
      note("geometry", "set the geometry to rect: it must be one of the preset geometries");
    }
    if (Shapes.isLine(block) && has(block, "blocks")) {
      delete block.geometry;
      note("geometry", "made the line a rect: a line holds no text, and this one had blocks");
    }
    const isLine = Shapes.isLine(block);
    for (const [dim, fallback] of [["widthPx", Shapes.DEFAULT_WIDTH_PX], ["heightPx", Shapes.DEFAULT_HEIGHT_PX]] as const) {
      let value = block[dim];
      if (typeof value === "string" && isNumeric(value)) {
        value = Number(value);
        note(dim, `coerced ${dim} to a number`);
      }
      if (!isNumber(value) || value < 0) {
        note(dim, `set ${dim} to ${fallback}: it must be a number of px, 0 or more`);
        value = fallback;
      } else if (value > Shapes.MAX_EXTENT_PX) {
        note(dim, `clamped ${dim} to ${Shapes.MAX_EXTENT_PX}`);
        value = Shapes.MAX_EXTENT_PX;
      } else if (value === 0 && !isLine) {
        note(dim, `set ${dim} to ${fallback}: only a line may be 0 across`);
        value = fallback;
      }
      block[dim] = value;
    }
    if (block.widthPx === 0 && block.heightPx === 0) {
      block.widthPx = Shapes.DEFAULT_WIDTH_PX;
      note("widthPx", `set widthPx to ${Shapes.DEFAULT_WIDTH_PX}: a line needs a length`);
    }
    if (has(block, "fill") && !Shapes.isHex(block.fill)) {
      delete block.fill;
      note("fill", "dropped a fill that is not #RRGGBB: no fill");
    }
    if (has(block, "outline")) repairOutline(block, note);
    for (const flag of ["flipH", "flipV"]) {
      if (has(block, flag) && typeof block[flag] !== "boolean") {
        delete block[flag];
        note(flag, `dropped a ${flag} that is not a boolean`);
      }
    }
    if (has(block, "alt") && typeof block.alt !== "string") {
      if (typeof block.alt === "number" || typeof block.alt === "boolean") {
        block.alt = typeof block.alt === "number" ? String(block.alt) : block.alt ? "1" : ""; // PHP's (string) cast
        note("alt", "coerced alt to a string");
      } else {
        delete block.alt;
        note("alt", "dropped an alt that is not a string");
      }
    }
    if (has(block, "verticalAlign") && (!Shapes.VERTICAL_ALIGNS.includes(block.verticalAlign) || !has(block, "blocks"))) {
      delete block.verticalAlign;
      note("verticalAlign", "dropped verticalAlign: it is top, middle or bottom, on a text box");
    }
    if (has(block, "anchor")) {
      const anchor = Anchor.repair(block.anchor, `${path}/anchor`, notes);
      if (anchor === null) delete block.anchor;
      else block.anchor = anchor;
    }
  },
};

const OUTLINE_KEYS = ["color", "width", "style", "headEnd", "tailEnd"];

/** Whether an outline key's value is one the model takes. An over-wide width is repair's to clamp. */
function outlineOk(key: string, value: Any): boolean {
  if (key === "color") return Shapes.isHex(value);
  if (key === "width") return isNumber(value) && value > 0;
  return (key === "style" ? Shapes.OUTLINE_STYLES : Shapes.LINE_ENDS).includes(value);
}

function validateOutline(value: Any, path: string): ValidationError[] {
  const outline = objectOf(value);
  const bad = (at: string, message: string): ValidationError => ({ path: at, message, code: "shape_invalid" });
  if (outline === null) return [bad(path, "shape outline must be an object ({color?, width?, style?, headEnd?, tailEnd?})")];
  const errors: ValidationError[] = [];
  const unknown = unknownKeys(outline, OUTLINE_KEYS);
  if (unknown > 0) errors.push(bad(path, `shape outline takes color, width, style, headEnd and tailEnd only (${unknown} other key${plural(unknown)})`));
  const ends = `must be one of: ${Shapes.LINE_ENDS.join(", ")}`;
  const messages: Record<string, string> = {
    color: "outline color must be a #RRGGBB hex string",
    width: `outline width must be a number of points above 0 and at most ${Shapes.MAX_OUTLINE_WIDTH}`,
    style: "outline style must be solid, dashed, dotted or none",
    headEnd: `outline headEnd ${ends}`,
    tailEnd: `outline tailEnd ${ends}`,
  };
  for (const key of OUTLINE_KEYS) {
    if (!has(outline, key)) continue;
    if (!outlineOk(key, outline[key]) || (key === "width" && outline.width > Shapes.MAX_OUTLINE_WIDTH)) errors.push(bad(`${path}/${key}`, messages[key]!));
  }
  return errors;
}

function repairOutline(block: Any, note: (key: string, message: string) => void): void {
  const outline = objectOf(block.outline);
  if (outline === null) {
    delete block.outline;
    note("outline", "dropped an outline that is not an object: the default outline");
    return;
  }
  const fixed: Record<string, unknown> = {};
  for (const [key, value] of Object.entries(outline)) {
    if (!OUTLINE_KEYS.includes(key) || value === undefined) continue; // counted below, never named
    if (outlineOk(key, value)) fixed[key] = key === "width" ? Math.min(value, Shapes.MAX_OUTLINE_WIDTH) : value;
    else note(`outline/${key}`, `dropped an invalid outline ${key}`);
  }
  const unknown = unknownKeys(outline, OUTLINE_KEYS);
  if (unknown > 0) note("outline", `dropped ${unknown} unknown outline key${plural(unknown)}`);
  block.outline = fixed;
}

function refuseInBox(blocks: Any[], path: string, errors: ValidationError[], depth: number): void {
  if (depth > MAX_WALK_DEPTH) return;
  blocks.forEach((block, i) => {
    if (!isPlainObject(block)) return;
    const at = `${path}/${i}`;
    if (Shapes.TEXTBOX_REFUSED_TYPES.includes(block.type)) {
      errors.push(refused(`${at}/type`, `a text box cannot hold a ${block.type} block`));
      return;
    }
    refuseInOwner(block, at, errors);
    refuseInItems(block.items, `${at}/items`, errors, depth);
    for (const [inside, children] of Shapes.children(block)) refuseInBox(children, `${at}/${inside}`, errors, depth + 1);
  });
}

function refuseInItems(items: Any, path: string, errors: ValidationError[], depth: number): void {
  if (!Array.isArray(items) || depth > MAX_WALK_DEPTH) return;
  items.forEach((item, i) => {
    if (!isPlainObject(item)) return;
    refuseInOwner(item, `${path}/${i}`, errors);
    refuseInItems(item.children, `${path}/${i}/children`, errors, depth + 1);
  });
}

/** What a block or list item in a text box, and its runs, cannot carry. */
function refuseInOwner(owner: Any, path: string, errors: ValidationError[]): void {
  if (has(owner, "revision")) errors.push(refused(`${path}/revision`, "a text box carries no tracked changes; accept them first"));
  if (!Array.isArray(owner.runs)) return;
  owner.runs.forEach((run: Any, j: number) => {
    if (!isPlainObject(run)) return;
    for (const [key, what] of [["footnote", "a footnote"], ["bookmark", "a bookmark"], ["revision", "a tracked change"]] as const) {
      if (has(run, key)) errors.push(refused(`${path}/runs/${j}/${key}`, `a text box cannot hold ${what}; put it in the body text`));
    }
  });
}

function measureItems(items: Any, depth: number): Size {
  const size: Size = { blocks: 0, text: 0 };
  if (!Array.isArray(items) || depth > MAX_WALK_DEPTH) return size;
  for (const item of items) {
    if (!isPlainObject(item)) continue;
    const inner = measureItems(item.children, depth + 1);
    size.blocks += 1 + inner.blocks;
    size.text += runText(item.runs) + inner.text;
  }
  return size;
}

function shapesIn(blocks: Any[], depth: number): Any[] {
  if (depth > MAX_WALK_DEPTH) return [];
  return blocks.filter(isPlainObject).flatMap((block: Any) => {
    const inside = Shapes.children(block).flatMap(([, children]) => shapesIn(children, depth + 1));
    return block.type === "shape" ? [block, ...inside] : inside;
  });
}

/** Characters as PHP's `mb_strlen` counts them: code points. */
function length(text: string): number {
  let n = 0;
  for (const _ of text) n++;
  return n;
}

function runText(runs: Any): number {
  return Array.isArray(runs) ? runs.reduce((n: number, run) => n + (typeof run?.text === "string" ? length(run.text) : 0), 0) : 0;
}

function refused(path: string, message: string): ValidationError {
  return { path, message, code: "shape_content_refused" };
}

function tooLarge(path: string, message: string): ValidationError {
  return { path, message, code: "shape_content_too_large" };
}
