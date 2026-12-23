import { isPlainObject, phpRound } from "../util";
import { Schema, type Stretch } from "./schema";
import type { ValidationError } from "./types";
import { columnCount, columnsFit, isFiniteNumber, textTwips, textWidth } from "./columns";
import { SUPPORTED_CHART_TYPES, pointValue } from "../helpers/chart";
import { allRuns, foldCase, type RunWhere } from "./run-walk";
import { Comments } from "./comments";
import { Revisions } from "./revisions";
import { Shapes } from "./shapes";
import { IMAGE_PREFIX, NamedImages } from "../writer/named-images";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

function err(path: string, message: string): ValidationError {
  return { path, message };
}

const HEX = /^#[0-9a-fA-F]{6}$/;
const BORDER_STYLES = ["single", "double", "dashed", "dotted", "none"];
const BOX_EDGES = ["top", "right", "bottom", "left"];
const TABLE_EDGES = [...BOX_EDGES, "insideH", "insideV"];

function isNum(v: Any): boolean {
  return typeof v === "number" && Number.isFinite(v);
}

/** A finite number, or absent. */
function checkNumber(value: Any, path: string, label: string, positive = false): ValidationError[] {
  if (value === undefined) return [];
  if (!isNum(value) || (positive && value <= 0)) {
    return [err(path, `${label} must be a ${positive ? "positive " : ""}number of points.`)];
  }
  return [];
}

function checkBoolean(value: Any, path: string, label: string): ValidationError[] {
  return value === undefined || typeof value === "boolean" ? [] : [err(path, `${label} must be a boolean.`)];
}

function checkHex(value: Any, path: string, label: string): ValidationError[] {
  return value === undefined || (typeof value === "string" && HEX.test(value))
    ? []
    : [err(path, `${label} must be a #RRGGBB hex string.`)];
}

function checkEnum(value: Any, path: string, label: string, allowed: string[]): ValidationError[] {
  return value === undefined || (typeof value === "string" && allowed.includes(value))
    ? []
    : [err(path, `${label} must be one of ${allowed.join(", ")}.`)];
}

/** `{ top?, right?, bottom?, left? }` of points. */
function checkBoxSides(value: Any, path: string, label: string): ValidationError[] {
  if (value === undefined) return [];
  if (!isPlainObject(value)) return [err(path, `${label} must be an object of sides in points.`)];
  const errors: ValidationError[] = [];
  for (const side of BOX_EDGES) {
    errors.push(...checkNumber(value[side], `${path}/${side}`, `\`${side}\``));
  }
  return errors;
}

function checkBorders(value: Any, path: string, label: string, edges: string[]): ValidationError[] {
  if (value === undefined) return [];
  if (!isPlainObject(value)) return [err(path, `${label} must be an object keyed by edge.`)];
  const errors: ValidationError[] = [];
  for (const edge of edges) {
    const border = value[edge];
    if (border === undefined) continue;
    const edgePath = `${path}/${edge}`;
    if (!isPlainObject(border)) {
      errors.push(err(edgePath, "A border must be an object (`{ style?, width?, color? }`)."));
      continue;
    }
    errors.push(...checkEnum(border.style, `${edgePath}/style`, "Border `style`", BORDER_STYLES));
    errors.push(...checkNumber(border.width, `${edgePath}/width`, "Border `width`", true));
    errors.push(...checkHex(border.color, `${edgePath}/color`, "Border `color`"));
  }
  return errors;
}

/**
 * The properties every paragraph-shaped block accepts.
 *
 * Shared by `paragraph`, `heading` and list items, because a heading is a
 * paragraph — before this, a section label that needed spacing had to be a bold
 * paragraph impersonating one.
 */
function checkParagraphProps(block: Any, path: string): ValidationError[] {
  return [
    ...checkNumber(block.spaceBefore, `${path}/spaceBefore`, "`spaceBefore`"),
    ...checkNumber(block.spaceAfter, `${path}/spaceAfter`, "`spaceAfter`"),
    ...checkNumber(block.lineHeight, `${path}/lineHeight`, "`lineHeight` (a multiple of single spacing)", true),
    ...checkNumber(block.indentLeft, `${path}/indentLeft`, "`indentLeft`"),
    ...checkNumber(block.indentRight, `${path}/indentRight`, "`indentRight`"),
    ...checkBoolean(block.keepNext, `${path}/keepNext`, "`keepNext`"),
    ...checkHex(block.shading, `${path}/shading`, "`shading`"),
    ...checkBorders(block.borders, `${path}/borders`, "`borders`", BOX_EDGES),
  ];
}

/**
 * A chart block. Everything `chartSpec()` needs to draw is checked here, so a
 * valid chart is always a drawable one. Mirrors PHP `Validator::validateChart()`
 * (null counts as absent, as `isset` does there).
 */
export function validateChart(block: Any, path: string): ValidationError[] {
  const errors: ValidationError[] = [];
  const present = (v: unknown): boolean => v !== undefined && v !== null;

  for (const dim of ["widthPx", "heightPx"] as const) {
    if (present(block[dim]) && (!isNum(block[dim]) || block[dim] <= 0)) {
      errors.push(err(`${path}/${dim}`, `Chart \`${dim}\` must be a positive number of px.`));
    }
  }
  if (present(block.width) && (!isNum(block.width) || block.width <= 0 || block.width > 100)) {
    errors.push(err(`${path}/width`, "Chart `width` must be a percentage of the text column, above 0 and at most 100."));
  }
  if (present(block.numberFormat) && (typeof block.numberFormat !== "string" || block.numberFormat === "")) {
    errors.push(err(`${path}/numberFormat`, 'Chart `numberFormat` must be an Excel number format string, e.g. "#,##0" or "0.0%".'));
  }
  if (present(block.alt) && typeof block.alt !== "string") {
    errors.push(err(`${path}/alt`, "Chart `alt` must be a string."));
  }

  const option = block.option;
  if (!isPlainObject(option)) {
    errors.push(
      err(
        `${path}/option`,
        'Chart must have an `option` object: an Apache ECharts option, e.g. {"xAxis": {"type": "category", "data": ["Q1", "Q2"]}, "yAxis": {"type": "value"}, "series": [{"type": "bar", "name": "Revenue", "data": [120, 135]}]}.',
      ),
    );
    return errors;
  }
  const optPath = `${path}/option`;

  let series: Any = (option as Any).series;
  if (isPlainObject(series)) series = [series];
  if (!Array.isArray(series) || series.length === 0) {
    errors.push(err(`${optPath}/series`, "Chart option must have `series`: a list of {type, name, data} objects."));
    return errors;
  }

  const supported = SUPPORTED_CHART_TYPES.join(", ");
  let kind: string | null = null;
  series.forEach((one: Any, i: number) => {
    const serPath = `${optPath}/series/${i}`;
    if (!isPlainObject(one)) {
      errors.push(err(serPath, "A series must be an object ({type, name, data})."));
      return;
    }
    const type = one.type ?? "bar";
    if (typeof type !== "string" || !(SUPPORTED_CHART_TYPES as readonly string[]).includes(type)) {
      errors.push(err(`${serPath}/type`, `Series \`type\` must be one of ${supported} (a document chart cannot draw ${typeof type === "string" ? `"${type}"` : "that"}).`));
      return;
    }
    if (kind === null) kind = type;
    else if (type !== kind) {
      errors.push(err(`${serPath}/type`, `Every series in a chart must be the same type: this one is "${type}", the first is "${kind}".`));
    }
    if (present(one.name) && typeof one.name !== "string" && !isNum(one.name)) {
      errors.push(err(`${serPath}/name`, "Series `name` must be a string."));
    }
    errors.push(...checkHexPresent(isPlainObject(one.itemStyle) ? one.itemStyle.color : undefined, `${serPath}/itemStyle/color`, "Series colour"));

    const data = one.data;
    if (!Array.isArray(data)) {
      const hint = one.values !== undefined ? ' (ECharts calls it "data", not "values")' : "";
      errors.push(err(`${serPath}/data`, `Series must have a \`data\` list of numbers${hint}.`));
      return;
    }
    data.forEach((point: Any, p: number) => {
      if (pointValue(point) === null) {
        errors.push(
          err(`${serPath}/data/${p}`, type === "pie" ? 'A pie point must be {"name": string, "value": number}.' : 'A point must be a number, or {"value": number}.'),
        );
        return;
      }
      if (isPlainObject(point)) {
        errors.push(...checkHexPresent(isPlainObject(point.itemStyle) ? point.itemStyle.color : undefined, `${serPath}/data/${p}/itemStyle/color`, "Point colour"));
      }
    });
  });
  if (kind === "pie" && series.length > 1) {
    errors.push(err(`${optPath}/series`, "A pie chart takes exactly one series."));
  }

  for (const key of ["xAxis", "yAxis"] as const) {
    let axis: Any = (option as Any)[key];
    if (!present(axis)) continue;
    if (Array.isArray(axis) && axis.length > 0) axis = axis[0];
    if (!isPlainObject(axis)) {
      errors.push(err(`${optPath}/${key}`, `\`${key}\` must be an object ({type, data, name}).`));
      continue;
    }
    if (present(axis.type)) errors.push(...checkEnum(axis.type, `${optPath}/${key}/type`, `\`${key}.type\``, ["category", "value"]));
    if (present(axis.data) && !Array.isArray(axis.data)) {
      errors.push(err(`${optPath}/${key}/data`, `\`${key}.data\` must be a list of category labels.`));
    }
    if (present(axis.name) && typeof axis.name !== "string") {
      errors.push(err(`${optPath}/${key}/name`, `\`${key}.name\` (the axis title) must be a string.`));
    }
  }

  const color = (option as Any).color;
  if (present(color)) {
    if (!Array.isArray(color)) {
      errors.push(err(`${optPath}/color`, "`option.color` must be a list of #RRGGBB colours."));
    } else {
      color.forEach((c: Any, i: number) => errors.push(...checkHexPresent(c, `${optPath}/color/${i}`, "Palette colour")));
    }
  }

  return errors;
}

/** A #RRGGBB colour, or absent (null counts as absent). */
function checkHexPresent(value: Any, path: string, label: string): ValidationError[] {
  return value === null ? [] : checkHex(value, path, label);
}

/** How deep the footnote refusal walk goes, as PHP's `Portable::MAX_DEPTH`. */
const MAX_DEPTH = 64;

/** A `{blocks}` band's image limits: PHP `TemplateSection::MEDIA_LIMIT` and `MEDIA_TOTAL_LIMIT`. */
const BAND_MEDIA_LIMIT = 16777216;
const BAND_MEDIA_TOTAL_LIMIT = 33554432;

function decodeBase64(payload: string): Uint8Array {
  if (typeof Buffer !== "undefined") {
    const buf = Buffer.from(payload, "base64");
    return new Uint8Array(buf.buffer, buf.byteOffset, buf.byteLength);
  }
  // eslint-disable-next-line no-undef
  const bin = atob(payload);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out;
}

/** True when a run carries a `footnote` key (any value), as PHP's `array_key_exists`. */
export function hasFootnote(run: Any): boolean {
  return isPlainObject(run) && Object.prototype.hasOwnProperty.call(run, "footnote") && (run as Any).footnote !== undefined;
}

function tooWide(count: number, width: number): string {
  return `${count} columns and their gaps do not fit a text width of ${phpRound(width * 100) / 100}pt with every column at least ${Schema.MIN_COLUMN_WIDTH}pt`;
}

/** A page key a continuous break cannot change. */
export function needsNewPage(key: string): boolean {
  return (Schema.PAGE_BREAK_NEAR_MISS_KEYS as readonly string[]).includes(key) && !(Schema.CONTINUOUS_KEYS as readonly string[]).includes(key);
}

/** Liberal schema validator. Mirrors PHP `Schema\Validator`. */
export class Validator {
  /**
   * Where the blocks being validated live. A footnote run is refused inside a
   * footnote -- Word has none inside another -- in a header or footer (see the band
   * check in `validate()`), and in a text box (see `Shapes.validateContent()`).
   */
  private context: RunWhere = "body";

  /** The page each break's stretch sees, by the break's index. */
  private views = new Map<number, Any>();

  /** A top-level block's index => how many columns its stretch has: where a columnBreak can go. */
  private columnsAt = new Map<number, number>();

  /** Band image bytes so far, across the document's page and every break's: the limit is the document's. */
  private bandMedia = 0;

  /**
   * `imageNames`: the images the host registered (CC-fancy-0039). An image `src` of
   * `image:<name>` is valid for exactly these, and refused with the code
   * `image_unknown` for any other name -- including when there are none.
   */
  constructor(private readonly imageNames: readonly string[] = []) {}

  validate(doc: Any): ValidationError[] {
    this.context = "body";
    this.bandMedia = 0;
    this.columnsAt = new Map();
    const errors: ValidationError[] = [];
    if (!isPlainObject(doc)) {
      return [err("/", "Doc must be a JSON object with a `blocks` array.")];
    }

    this.views = new Map(Schema.stretches(doc).flatMap((s) => (s.break === null ? [] : [[s.break, s.doc.page as Any] as const])));

    if (doc.sections !== undefined) {
      errors.push(err("/sections", "there is no sections key; use pageBreak.page"));
    }

    if (doc.title !== undefined && typeof doc.title !== "string") {
      errors.push(err("/title", "Doc title must be a string."));
    }

    // `meta` (PHP 0.16.0): an object whose `author` is text. The title is the
    // top-level `title`, not `meta.title` -- one slot for dc:title, so the two
    // cannot disagree; repair moves a `meta.title` there. An empty JSON array
    // is PHP's empty object too.
    if (doc.meta !== undefined) {
      const meta = doc.meta;
      if (!isPlainObject(meta) && !(Array.isArray(meta) && meta.length === 0)) {
        errors.push(err("/meta", "Doc `meta` must be an object ({author?})."));
      } else if (isPlainObject(meta)) {
        if ("author" in meta && typeof (meta as Any).author !== "string") {
          errors.push(err("/meta/author", "Doc `meta.author` must be text (docProps/core.xml dc:creator)."));
        }
        if ("title" in meta) {
          errors.push(err("/meta/title", 'The document title is the top-level "title", not meta.title.'));
        }
      }
    }

    if (doc.defaultFont !== undefined && typeof doc.defaultFont !== "string") {
      errors.push(err("/defaultFont", "Doc `defaultFont` must be a font family name."));
    }
    errors.push(...checkNumber(doc.defaultSize, "/defaultSize", "Doc `defaultSize`", true));

    if (doc.page !== undefined) {
      if (!isPlainObject(doc.page)) {
        errors.push(err("/page", "Doc `page` must be an object (`{ size?, orientation?, margins? }`)."));
      } else {
        errors.push(...this.validatePage(doc.page, doc.page, "/page"));
      }
    }

    if (!("blocks" in doc)) {
      errors.push(err("/blocks", "Doc must have a `blocks` array."));
    } else if (!Array.isArray(doc.blocks)) {
      errors.push(err("/blocks", "Doc blocks must be a JSON array."));
    } else {
      errors.push(...Comments.validate(doc));
      let i = 0;
      for (const stretch of Schema.stretches(doc)) {
        if (stretch.break !== null) {
          i = stretch.break + 1;
          errors.push(...this.validateInheritedColumns(stretch, doc));
        }
        const count = columnCount((stretch.doc.page as Any)?.columns);
        for (const _ of stretch.blocks) this.columnsAt.set(i++, count);
      }
      doc.blocks.forEach((block: Any, n: number) => {
        errors.push(...this.validateBlock(block, `/blocks/${n}`));
      });
      this.validateBookmarks(doc, errors);
      const shapes = Shapes.count(doc.blocks);
      if (shapes > Shapes.MAX_SHAPES) {
        errors.push({ ...err("/blocks", `a document holds at most ${Shapes.MAX_SHAPES} shapes and text boxes (found ${shapes})`), code: "shape_count_exceeded" });
      }
      errors.push(...Revisions.validate(doc));
    }

    return errors;
  }

  /**
   * What only the whole document can say: every body bookmark unique, ignoring case; at most
   * `MAX_BOOKMARKS` of them and `MAX_TOCS` toc blocks; and every internal link naming one
   * that exists. Mirrors PHP `validateBookmarks()`, messages included.
   */
  private validateBookmarks(doc: Any, errors: ValidationError[]): void {
    if (doc.blocks.filter((b: Any) => b?.type === "toc").length > Schema.MAX_TOCS) {
      errors.push(err("/blocks", `a document holds at most ${Schema.MAX_TOCS} toc blocks`));
    }
    const runs = allRuns(doc);
    const seen = new Map<string, { name: string; path: string }>();
    for (const { run, path, where } of runs) {
      const name = run.bookmark;
      if (where !== "body" || hasFootnote(run) || !Schema.isBookmarkName(name) || name.startsWith(Schema.BOOKMARK_RESERVED_PREFIX)) continue;
      const first = seen.get(foldCase(name));
      if (first === undefined) seen.set(foldCase(name), { name, path });
      else errors.push(err(`${path}/bookmark`, `bookmark "${name}" is already used at ${first.path} (names are compared ignoring case, as Word does)`));
    }
    if (seen.size > Schema.MAX_BOOKMARKS) {
      errors.push(err("/blocks", `a document holds at most ${Schema.MAX_BOOKMARKS} bookmarks (found ${seen.size})`));
    }
    for (const { run, path } of runs) {
      if (typeof run.link !== "string" || !run.link.startsWith("#")) continue;
      const target = run.link.slice(1);
      if (!Schema.isBookmarkName(target)) {
        errors.push(err(`${path}/link`, 'an internal link is "#" and a bookmark name: a letter, then letters, digits or _, at most 40 characters'));
      } else if (!seen.has(foldCase(target))) {
        const known = [...seen.values()].slice(0, 10).map((b) => b.name);
        const list = known.length === 0 ? "none" : known.join(", ") + (seen.size > 10 ? ", ..." : "");
        const message = `no bookmark named "${target}" in the document (bookmarks: ${list}); put "bookmark": "${target}" on the run to jump to`;
        errors.push({ ...err(`${path}/link`, message), code: "bookmark_unknown" });
      }
    }
  }

  /** A table of contents: `levels` 1-6 when present, at the top level of the body only. */
  private validateToc(block: Any, path: string): ValidationError[] {
    const errors: ValidationError[] = [];
    if ("levels" in block && (!Number.isInteger(block.levels) || block.levels < 1 || block.levels > Schema.MAX_HEADING_LEVEL)) {
      errors.push(err(`${path}/levels`, `toc levels must be an integer from 1 to ${Schema.MAX_HEADING_LEVEL}`));
    }
    if (this.context === "body" && !/^\/blocks\/\d+$/.test(path)) {
      errors.push(err(`${path}/type`, "a toc goes at the top level of the body, not in a quote or a table cell"));
    }
    return errors;
  }

  /** A run's `bookmark`: a name, not reserved, on a run of body text. Uniqueness is the document's. */
  private validateBookmark(run: Any, path: string): ValidationError[] {
    const bad = (message: string): ValidationError[] => [err(`${path}/bookmark`, message)];
    if (this.context === "textbox") return []; // refused with the text box's content
    if (hasFootnote(run)) return bad("a footnote mark cannot carry a bookmark; put it on the run before it");
    if (this.context === "band") return bad("a bookmark goes in the body, not in a header or footer");
    if (this.context === "footnote") return bad("a bookmark goes in the body, not in a footnote");
    if (!Schema.isBookmarkName(run.bookmark)) return bad("a bookmark name is a letter, then letters, digits or _, at most 40 characters");
    return run.bookmark.startsWith(Schema.BOOKMARK_RESERVED_PREFIX) ? bad(`bookmark names starting ${Schema.BOOKMARK_RESERVED_PREFIX} are reserved`) : [];
  }

  /** A run's `field`: exactly one field token, on a run of body text or a footnote. */
  private validateField(run: Any, path: string): ValidationError[] {
    const bad = (message: string): ValidationError[] => [err(`${path}/field`, message)];
    if (hasFootnote(run)) return bad("a footnote mark cannot carry a field; put it on a run of its own");
    if (this.context === "band") return bad('in a header or footer write the token in the text ("Page {page}"); field is for body text');
    if (Schema.isFieldToken(run.field)) return [];
    return bad("field must be exactly one field token: {page}, {pages}, {section}, {sectionpages}, {author}, {title}, {filename}, {date}, {time}, {date:FORMAT} or {time:FORMAT}");
  }

  /**
   * A page's `columns`: a closed object, a whole `count`, a gap of 0 or more, `widths` (one
   * per column) and `spaces` (with widths, instead of space, one per gap), all of it inside
   * the text width of the page it is on. `view` null checks the shape alone. Codes and
   * messages are PHP's (`Validator::validateColumns()`).
   */
  private validateColumns(columns: Any, view: Any, path: string): ValidationError[] {
    const errors: ValidationError[] = [];
    const bad = (where: string, message: string, code: string): ValidationError[] => {
      errors.push({ ...err(where, message), code });
      return errors;
    };
    if (!isPlainObject(columns) || Object.keys(columns).length === 0) {
      return bad(path, "columns must be an object ({count, space?, separator?, widths?, spaces?})", "columns_invalid");
    }
    const c = columns as Any;
    const unknown = Object.keys(c).filter((k) => !(Schema.COLUMNS_KEYS as readonly string[]).includes(k)).length;
    if (unknown > 0) {
      // The keys are the document's own strings: counted, never echoed.
      return bad(path, `columns takes only count, space, separator, widths and spaces (${unknown} other key${unknown === 1 ? "" : "s"})`, "columns_invalid");
    }
    const { count } = c;
    if (!Number.isInteger(count) || count < 1) {
      return bad(`${path}/count`, `columns count must be a whole number from 1 to ${Schema.MAX_COLUMNS}`, "columns_invalid");
    }
    if (count > Schema.MAX_COLUMNS) return bad(`${path}/count`, `columns count is at most ${Schema.MAX_COLUMNS}, as in Word`, "columns_count_exceeded");
    if (count === 1) return Object.keys(c).length > 1 ? bad(path, 'one column takes no other key: {"count": 1}', "columns_invalid") : errors;

    const gap = (v: Any): boolean => isFiniteNumber(v) && v >= 0;
    if ("separator" in c && typeof c.separator !== "boolean") bad(`${path}/separator`, "columns separator must be true or false", "columns_invalid");
    if ("space" in c && !gap(c.space)) bad(`${path}/space`, "columns space is the points between columns: a number, 0 or more", "columns_space_invalid");
    const widths = c.widths ?? null;
    if ("spaces" in c) {
      if (widths === null) bad(`${path}/spaces`, "columns spaces go with widths; for equal columns use space", "columns_invalid");
      else if ("space" in c) bad(`${path}/spaces`, "columns takes space or spaces, not both", "columns_invalid");
      else if (!Array.isArray(c.spaces) || c.spaces.length !== count - 1) {
        bad(`${path}/spaces`, `columns spaces must list ${count - 1} gaps, one after each column but the last`, "columns_space_invalid");
      } else {
        const k = c.spaces.findIndex((v: Any) => !gap(v));
        if (k >= 0) bad(`${path}/spaces/${k}`, "a column gap is a number of points, 0 or more", "columns_space_invalid");
      }
    }
    if (widths !== null) {
      if (!Array.isArray(widths) || widths.length !== count) {
        bad(`${path}/widths`, `columns widths must list ${count} widths, one per column`, "columns_width_invalid");
      } else {
        const k = widths.findIndex((w: Any) => !isFiniteNumber(w) || w < Schema.MIN_COLUMN_WIDTH);
        if (k >= 0) bad(`${path}/widths/${k}`, `a column width is a number of points, at least ${Schema.MIN_COLUMN_WIDTH}`, "columns_width_invalid");
      }
    }
    if (view !== null && errors.length === 0 && !columnsFit(c, textTwips(view))) bad(path, tooWide(count, textWidth(view)), "columns_too_wide");
    return errors;
  }

  /** Columns a stretch takes from before its break are checked against ITS page, which may be narrower. */
  private validateInheritedColumns(stretch: Stretch, doc: Any): ValidationError[] {
    const own = doc.blocks[stretch.break!].page;
    const columns = (stretch.doc.page as Any)?.columns;
    if ((isPlainObject(own) && "columns" in own) || !isPlainObject(columns)) return [];
    if (this.validateColumns(columns, null, "x").length > 0) return []; // its own page reports what is wrong with it
    if (columnsFit(columns, textTwips(stretch.doc))) return [];
    const message = `the columns this break carries on from before it: ${tooWide(columnCount(columns), textWidth(stretch.doc))}; set columns on this break`;
    return [{ path: `/blocks/${stretch.break}/page/columns`, message, code: "columns_too_wide" }];
  }

  /** A column break: top level of the body only, in a stretch that has columns. */
  private validateColumnBreak(path: string): ValidationError[] {
    const m = this.context === "body" ? /^\/blocks\/(\d+)$/.exec(path) : null;
    if (m === null) {
      return [{ ...err(`${path}/type`, "a columnBreak goes at the top level of the body, not in a quote or a table cell"), code: "column_break_nested" }];
    }
    if ((this.columnsAt.get(Number(m[1])) ?? 1) > 1) return [];
    const message = 'a columnBreak needs columns: this stretch has one; set page.columns ({"count": 2}) or remove the break';
    return [{ ...err(`${path}/type`, message), code: "column_break_outside_columns" }];
  }

  /**
   * `page.background` and `page.border`, checked against the page as that stretch sees it
   * (`view`), which is what a frame has to fit. Messages are PHP's.
   */
  private validatePageDecoration(page: Any, view: Any, at: string): ValidationError[] {
    const errors: ValidationError[] = [];
    const hexOf = (value: Any, path: string, label: string): void => {
      if (value !== undefined && value !== null && (typeof value !== "string" || !HEX.test(value))) errors.push(err(path, `${label} must be a #RRGGBB hex string`));
    };
    const number = (value: Any, path: string, label: string, positive: boolean): void => {
      if (value === undefined || value === null) return;
      if (!isNum(value)) errors.push(err(path, `${label} must be a number of points`));
      else if (positive && value <= 0) errors.push(err(path, `${label} must be greater than zero`));
      else if (!positive && value < 0) errors.push(err(path, `${label} must not be negative`));
      else if (Math.abs(value) > 10000) errors.push(err(path, `${label} is out of range`));
    };
    hexOf(page.background, `${at}/background`, "page background");
    const border = page.border;
    if (border === undefined || border === null) return errors;
    if (!isPlainObject(border) && !(Array.isArray(border) && border.length === 0)) {
      return [...errors, err(`${at}/border`, "page border must be an object ({style?, width?, color?, inset?})")];
    }
    const before = errors.length;
    const b = border as Any;
    if (b.style !== undefined && b.style !== null && !BORDER_STYLES.includes(b.style)) {
      errors.push(err(`${at}/border/style`, `page border style must be one of: ${BORDER_STYLES.join(", ")}`));
    }
    number(b.width, `${at}/border/width`, "page border width", true);
    hexOf(b.color, `${at}/border/color`, "page border color");
    number(b.inset, `${at}/border/inset`, "page border inset", false);
    const frame = Schema.pageFrame({ page: view });
    if (errors.length === before && frame !== null && 2 * (frame.inset + frame.width) >= Math.min(...Schema.pageSize({ page: view }))) {
      errors.push(err(`${at}/border`, "page border inset + width must leave room inside the frame on both axes"));
    }
    return errors;
  }

  /** A page object, wherever it sits: the document's or a break's. `view` is that stretch's whole page. */
  private validatePage(page: Any, view: Any, at: string): ValidationError[] {
    const errors: ValidationError[] = [];
    errors.push(...checkEnum(page.size, `${at}/size`, "Page `size`", ["letter", "legal", "a4"]));
    errors.push(...checkEnum(page.orientation, `${at}/orientation`, "Page `orientation`", ["portrait", "landscape"]));
    errors.push(...checkBoxSides(page.margins, `${at}/margins`, "Page `margins`"));
    const margins = page.margins;
    for (const distance of ["header", "footer"] as const) {
      const value = isPlainObject(margins) ? (margins as Any)[distance] : undefined;
      if (value !== undefined && value !== null && (!isNum(value) || value < 0)) {
        errors.push(
          err(
            `${at}/margins/${distance}`,
            `Page margins \`${distance}\` is the distance from the page edge to the ${distance}: a number of points, 0 or more (36 by default).`,
          ),
        );
      }
    }
    for (const kind of Schema.PAGE_BANDS) {
      const band = page[kind];
      if (band === undefined || band === null) continue;
      if (!isPlainObject(band)) {
        errors.push(err(`${at}/${kind}`, `Page \`${kind}\` must be an object (\`{ left?, center?, right?, size?, color? }\`).`));
        continue;
      }
      if (Object.prototype.hasOwnProperty.call(band, "blocks")) {
        errors.push(...this.validateBlocksBand(band as Any, kind, at));
        continue;
      }
      for (const slot of ["left", "center", "right"]) {
        if ((band as Any)[slot] !== undefined && typeof (band as Any)[slot] !== "string") {
          errors.push(err(`${at}/${kind}/${slot}`, `Page \`${kind}.${slot}\` must be text.`));
        }
      }
      const size = (band as Any).size;
      if (size !== undefined && !(typeof size === "number" && size > 0)) {
        errors.push(err(`${at}/${kind}/size`, `Page \`${kind}.size\` must be a positive number of points.`));
      }
      const color = (band as Any).color;
      if (color !== undefined && !(typeof color === "string" && /^#[0-9A-Fa-f]{6}$/.test(color))) {
        errors.push(err(`${at}/${kind}/color`, `Page \`${kind}.color\` must be #RRGGBB.`));
      }
    }
    errors.push(...this.validatePageDecoration(page, view, at));
    if (at === "/page" && "start" in page) {
      const message = "start says how a break's stretch begins: put it on a pageBreak's page, not the document's";
      errors.push({ ...err("/page/start", message), code: "section_start_invalid" });
    }
    if ("columns" in page) errors.push(...this.validateColumns(page.columns, { page: view }, `${at}/columns`));
    return errors;
  }

  /**
   * A `{blocks}` header or footer (PHP 0.14.0, last-word#6): the body's blocks less
   * `Schema.BAND_REFUSED_TYPES` at any depth, never mixed with the one-line slots,
   * no footnote, and its images checked the way PHP checks a band's media -- PNG or
   * JPEG matching the declared type by their leading bytes, at most 16 MiB each and
   * 32 MiB across the header and footer. Mirrors PHP `Validator::validateBlocksBand()`.
   */
  private validateBlocksBand(band: Any, kind: string, at: string): ValidationError[] {
    const errors: ValidationError[] = [];
    const mixed = ["left", "center", "right", "size", "color"].filter((k) => Object.prototype.hasOwnProperty.call(band, k));
    if (mixed.length > 0) {
      errors.push(
        err(`${at}/${kind}`, `Page \`${kind}\` is either { left, center, right, size, color } or { blocks }, never both (found blocks with ${mixed.join(", ")}).`),
      );
    }
    const blocks = band.blocks;
    if (!Array.isArray(blocks)) {
      errors.push(err(`${at}/${kind}/blocks`, `Page \`${kind}.blocks\` must be a list of block objects.`));
      return errors;
    }
    const path = `${at}/${kind}/blocks`;
    const outer = this.context;
    this.context = "band";
    try {
      blocks.forEach((block: Any, i: number) => {
        if (isPlainObject(block) && (Schema.BAND_REFUSED_TYPES as readonly string[]).includes((block as Any).type)) {
          return; // refused below; its own rules are beside the point
        }
        errors.push(...this.validateBlock(block, `${path}/${i}`));
      });
    } finally {
      this.context = outer;
    }
    this.validateBandContent(blocks, path, errors);
    return errors;
  }

  private validateBandContent(blocks: Any[], path: string, errors: ValidationError[], depth = 0): void {
    if (depth > MAX_DEPTH) return;
    blocks.forEach((block: Any, i: number) => {
      if (!isPlainObject(block)) return;
      const at = `${path}/${i}`;
      const b = block as Any;
      if ((Schema.BAND_REFUSED_TYPES as readonly string[]).includes(b.type)) {
        errors.push(err(`${at}/type`, `A header or footer cannot hold a ${b.type} block.`));
        return;
      }
      const m = b.type === "image" && typeof b.src === "string" ? /^data:image\/(png|jpe?g);base64,([\s\S]*)$/.exec(b.src) : null;
      if (m !== null) {
        const payload = m[2]!.replace(/\s+/g, "");
        const valid = payload.length % 4 === 0 && /^[A-Za-z0-9+/]*={0,2}$/.test(payload);
        const bytes = valid ? decodeBase64(payload) : null;
        const png = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a];
        const jpeg = [0xff, 0xd8, 0xff];
        const sig = m[1] === "png" ? png : jpeg;
        if (bytes === null || bytes.length < sig.length || !sig.every((v, k) => bytes[k] === v)) {
          errors.push(err(`${at}/src`, "A header or footer image must be PNG or JPEG bytes matching its data URL type."));
        } else if (bytes.length > BAND_MEDIA_LIMIT) {
          errors.push(err(`${at}/src`, `A header or footer image is over ${BAND_MEDIA_LIMIT} bytes.`));
        } else if ((this.bandMedia += bytes.length) > BAND_MEDIA_TOTAL_LIMIT) {
          errors.push(err(`${at}/src`, `Header and footer images together are over ${BAND_MEDIA_TOTAL_LIMIT} bytes.`));
        }
      }
      if (b.type === "quote" && Array.isArray(b.blocks)) this.validateBandContent(b.blocks, `${at}/blocks`, errors, depth + 1);
      if (b.type === "table" && Array.isArray(b.rows)) {
        b.rows.forEach((row: Any, r: number) => {
          const cells = isPlainObject(row) && Array.isArray((row as Any).cells) ? (row as Any).cells : [];
          cells.forEach((cell: Any, c: number) => {
            if (isPlainObject(cell) && Array.isArray((cell as Any).blocks)) {
              this.validateBandContent((cell as Any).blocks, `${at}/rows/${r}/cells/${c}/blocks`, errors, depth + 1);
            }
          });
        });
      }
    });
  }

  /**
   * A page break, and what it may carry. A page key sitting on the break itself is a
   * near-miss: ignored, the agent would think it had turned the page. `page` is a page
   * object, on a top-level break, with no background: Word has one page colour per
   * document. The messages are PHP's, byte for byte (unlike the rest of this file,
   * which has its own sentence case), so all three engines say the same thing.
   */
  private validatePageBreak(block: Any, path: string): ValidationError[] {
    const errors: ValidationError[] = [];
    for (const key of Schema.PAGE_BREAK_NEAR_MISS_KEYS) {
      if (block[key] !== undefined) {
        errors.push(err(`${path}/${key}`, `a pageBreak has no ${key} key; use pageBreak.page`));
      }
    }
    const page = block.page;
    if (page === undefined || page === null) return errors;
    if (!Schema.isPageObject(page)) {
      errors.push(err(`${path}/page`, "page on a break must be an object of page settings, {} for a new stretch with nothing changed"));
      return errors;
    }
    if (!/^\/blocks\/\d+$/.test(path)) {
      errors.push(err(`${path}/page`, "page settings go on a top-level page break; a break nested in a quote or a table cell cannot change the page"));
      return errors;
    }
    if (!isPlainObject(page)) return errors;
    if ((page as Any).background !== undefined) {
      errors.push(err(`${path}/page/background`, "a document has one page colour: set background on the top-level page, not on a break"));
    }
    const { background: _refused, ...rest } = page as Any;
    if ("start" in rest) {
      if (!(Schema.SECTION_STARTS as readonly Any[]).includes(rest.start)) {
        const message = 'start is "nextPage" (a new page, the default) or "continuous" (the same page, to change columns there)';
        errors.push({ ...err(`${path}/page/start`, message), code: "section_start_invalid" });
      } else if (rest.start === "continuous") {
        // Named only when they are page keys: anything else is the document's own string.
        const other = Object.keys(rest).filter(needsNewPage);
        if (other.length > 0) {
          const message = `a continuous break changes only columns; ${other.join(", ")} need a new page: drop start, or move them to a break of their own`;
          errors.push({ ...err(`${path}/page`, message), code: "section_continuous_invalid" });
        }
      }
    }
    errors.push(...this.validatePage(rest, this.views.get(Number(path.slice("/blocks/".length))) ?? rest, `${path}/page`));
    return errors;
  }

  validateBlock(block: Any, path: string): ValidationError[] {
    const errors: ValidationError[] = [];
    if (!isPlainObject(block)) {
      return [err(path, "Each block must be a JSON object with a `type` field.")];
    }
    if (typeof block.type !== "string") {
      return [err(`${path}/type`, "Block must have a string `type` field.")];
    }
    if (!(Schema.BLOCK_TYPES as readonly string[]).includes(block.type)) {
      return [err(`${path}/type`, `Unknown block type \`${block.type}\`.`)];
    }

    switch (block.type) {
      case "heading":
        if (!Number.isInteger(block.level) || block.level < 1 || block.level > Schema.MAX_HEADING_LEVEL) {
          errors.push(err(`${path}/level`, `Heading level must be an integer between 1 and ${Schema.MAX_HEADING_LEVEL}.`));
        }
        errors.push(...this.validateRuns(block.runs, `${path}/runs`));
        errors.push(...this.validateAlign(block, path));
        errors.push(...checkParagraphProps(block, path));
        break;

      case "paragraph":
        errors.push(...this.validateRuns(block.runs, `${path}/runs`));
        errors.push(...this.validateAlign(block, path));
        errors.push(...checkParagraphProps(block, path));
        break;

      case "list":
        if (block.ordered !== undefined && typeof block.ordered !== "boolean") {
          errors.push(err(`${path}/ordered`, "List `ordered` must be a boolean."));
        }
        if (!Array.isArray(block.items)) {
          errors.push(err(`${path}/items`, "List must have an `items` array."));
        } else {
          block.items.forEach((item: Any, i: number) => {
            errors.push(...this.validateListItem(item, `${path}/items/${i}`));
          });
        }
        break;

      case "table":
        errors.push(...checkEnum(block.align, `${path}/align`, "Table `align`", ["left", "center", "right"]));
        errors.push(...checkBorders(block.borders, `${path}/borders`, "Table `borders`", TABLE_EDGES));
        errors.push(...checkBoxSides(block.cellPadding, `${path}/cellPadding`, "Table `cellPadding`"));
        if (block.width !== undefined && (!isNum(block.width) || block.width <= 0 || block.width > 100)) {
          errors.push(err(`${path}/width`, "Table `width` must be a percentage of the text column, above 0 and at most 100."));
        }
        if (block.widths !== undefined) {
          if (!Array.isArray(block.widths) || block.widths.length === 0) {
            errors.push(err(`${path}/widths`, "Table `widths` must be a non-empty array of relative column weights."));
          } else {
            block.widths.forEach((w: Any, i: number) => {
              if (!isNum(w) || w < 0) {
                errors.push(err(`${path}/widths/${i}`, "A column weight must be a non-negative number."));
              }
            });
          }
        }
        if (!Array.isArray(block.rows)) {
          errors.push(err(`${path}/rows`, "Table must have a `rows` array."));
        } else {
          block.rows.forEach((row: Any, r: number) => {
            const rowPath = `${path}/rows/${r}`;
            if (!isPlainObject(row)) {
              errors.push(err(rowPath, "Each table row must be a JSON object with a `cells` array."));
              return;
            }
            if (row.header !== undefined && typeof row.header !== "boolean") {
              errors.push(err(`${rowPath}/header`, "Row `header` must be a boolean."));
            }
            if (!Array.isArray(row.cells)) {
              errors.push(err(`${rowPath}/cells`, "Table row must have a `cells` array."));
              return;
            }
            row.cells.forEach((cell: Any, c: number) => {
              const cellPath = `${rowPath}/cells/${c}`;
              if (!isPlainObject(cell)) {
                errors.push(err(cellPath, "Each table cell must be a JSON object with a `blocks` array."));
                return;
              }
              errors.push(...checkHex(cell.shading, `${cellPath}/shading`, "Cell `shading`"));
              errors.push(...checkBorders(cell.borders, `${cellPath}/borders`, "Cell `borders`", BOX_EDGES));
              errors.push(...checkBoxSides(cell.padding, `${cellPath}/padding`, "Cell `padding`"));
              errors.push(...checkEnum(cell.valign, `${cellPath}/valign`, "Cell `valign`", ["top", "center", "bottom"]));
              for (const span of ["colSpan", "rowSpan"] as const) {
                if (cell[span] !== undefined && (!Number.isInteger(cell[span]) || cell[span] < 1)) {
                  errors.push(err(`${cellPath}/${span}`, `Cell \`${span}\` must be an integer of 1 or more.`));
                } else if (span === "colSpan" && cell.colSpan > Schema.MAX_COL_SPAN) {
                  errors.push(err(`${cellPath}/colSpan`, `Cell \`colSpan\` must be at most ${Schema.MAX_COL_SPAN}.`));
                }
              }
              if (!Array.isArray(cell.blocks)) {
                errors.push(err(`${cellPath}/blocks`, "Table cell must have a `blocks` array."));
                return;
              }
              cell.blocks.forEach((b: Any, i: number) => {
                errors.push(...this.validateBlock(b, `${cellPath}/blocks/${i}`));
              });
            });
          });
        }
        break;

      case "code":
        if (typeof block.text !== "string") {
          errors.push(err(`${path}/text`, "Code block must have a string `text` field."));
        }
        if (block.language !== undefined && typeof block.language !== "string") {
          errors.push(err(`${path}/language`, "Code block `language` must be a string."));
        }
        break;

      case "quote":
        if (!Array.isArray(block.blocks)) {
          errors.push(err(`${path}/blocks`, "Quote must have a `blocks` array."));
        } else {
          block.blocks.forEach((b: Any, i: number) => {
            errors.push(...this.validateBlock(b, `${path}/blocks/${i}`));
          });
        }
        break;

      case "image":
        if (typeof block.src !== "string" || block.src === "") {
          errors.push(err(`${path}/src`, "Image must have a `src` data URL string."));
        } else if (block.src.startsWith(IMAGE_PREFIX)) {
          // A registered image, by name (CC-fancy-0039); resolved at write time.
          const name = block.src.slice(IMAGE_PREFIX.length);
          if (!this.imageNames.includes(name)) {
            errors.push(NamedImages.unknownError(`${path}/src`, name, [...this.imageNames]));
          }
        } else if (!block.src.startsWith("data:image/")) {
          errors.push(err(`${path}/src`, "Image `src` must be a data:image/png or data:image/jpeg data URL."));
        }
        for (const key of ["widthPx", "heightPx"] as const) {
          if (block[key] !== undefined && (typeof block[key] !== "number" || !(block[key] > 0))) {
            errors.push(err(`${path}/${key}`, `Image \`${key}\` must be a positive number.`));
          }
        }
        if (block.alt !== undefined && typeof block.alt !== "string") {
          errors.push(err(`${path}/alt`, "Image `alt` must be a string."));
        }
        break;

      case "chart":
        errors.push(...validateChart(block, path));
        break;

      case "pageBreak":
        errors.push(...this.validatePageBreak(block, path));
        break;

      case "columnBreak":
        errors.push(...this.validateColumnBreak(path));
        break;

      case "toc":
        errors.push(...this.validateToc(block, path));
        break;

      case "shape":
        errors.push(...this.validateShape(block, path));
        break;

      case "hr":
        break;
    }

    return errors;
  }

  /**
   * A shape or text box: its own keys, then its blocks under the body's rules less what a
   * text box refuses. In a header, footer or footnote it is refused by type there.
   */
  private validateShape(block: Any, path: string): ValidationError[] {
    if (this.context === "band" || this.context === "footnote") return [];
    if (this.context === "textbox") {
      return [{ ...err(path, "a text box cannot hold another shape or text box; put it beside this one"), code: "shape_nested" }];
    }
    const errors = Shapes.validateOwn(block, path);
    if (!Array.isArray(block.blocks)) return errors;
    this.context = "textbox";
    try {
      block.blocks.forEach((child: Any, i: number) => {
        if (Shapes.TEXTBOX_REFUSED_TYPES.includes(child?.type)) return; // refused below
        errors.push(...this.validateBlock(child, `${path}/blocks/${i}`));
      });
    } finally {
      this.context = "body";
    }
    return [...errors, ...Shapes.validateContent(block.blocks, `${path}/blocks`)];
  }

  private validateAlign(block: Any, path: string): ValidationError[] {
    return block.align === undefined || (Schema.ALIGNMENTS as readonly string[]).includes(block.align)
      ? []
      : [err(`${path}/align`, "Align must be left, center, right, or justify.")];
  }

  private validateRuns(runs: Any, path: string): ValidationError[] {
    const errors: ValidationError[] = [];
    if (!Array.isArray(runs)) {
      return [err(path, "Must be an array of runs (`{ text, bold?, italic?, … }`).")];
    }
    runs.forEach((run: Any, i: number) => {
      errors.push(...this.validateRun(run, `${path}/${i}`));
    });
    return errors;
  }

  private validateRun(run: Any, path: string): ValidationError[] {
    const errors: ValidationError[] = [];
    if (!isPlainObject(run)) {
      return [err(path, "Each run must be a JSON object with a `text` field.")];
    }
    const isNote = hasFootnote(run);
    if (typeof run.text !== "string") {
      errors.push(
        err(`${path}/text`, isNote ? 'A footnote run requires `"text": ""` (Word numbers the mark).' : "Run must have a string `text` field."),
      );
    }
    if (run.bookmark !== undefined) errors.push(...this.validateBookmark(run, path));
    if (run.field !== undefined) errors.push(...this.validateField(run, path));
    if (isNote) errors.push(...this.validateFootnote(run, path));
    for (const flag of ["bold", "italic", "underline", "strike", "code", "smallCaps"] as const) {
      if (run[flag] !== undefined && typeof run[flag] !== "boolean") {
        errors.push(err(`${path}/${flag}`, `Run \`${flag}\` must be a boolean.`));
      }
    }
    if (run.link !== undefined && typeof run.link !== "string") {
      errors.push(err(`${path}/link`, "Run `link` must be a URL string."));
    }
    if (run.font !== undefined && typeof run.font !== "string") {
      errors.push(err(`${path}/font`, "Run `font` must be a font family name."));
    }
    errors.push(...checkNumber(run.size, `${path}/size`, "Run `size`", true));
    errors.push(...checkNumber(run.letterSpacing, `${path}/letterSpacing`, "Run `letterSpacing`"));
    for (const key of ["color", "highlight"] as const) {
      if (run[key] !== undefined && (typeof run[key] !== "string" || !/^#[0-9a-fA-F]{6}$/.test(run[key]))) {
        errors.push(err(`${path}/${key}`, `Run \`${key}\` must be a #RRGGBB hex string.`));
      }
    }
    return errors;
  }

  /**
   * A footnote run: `{"text": "", "footnote": {"blocks": [...]}}`, its blocks
   * the body's rules less `Schema.FOOTNOTE_REFUSED_TYPES` at any depth. Mirrors
   * PHP `Validator::validateFootnote()`.
   */
  private validateFootnote(run: Any, runPath: string): ValidationError[] {
    const at = `${runPath}/footnote`;
    if (this.context === "textbox") return []; // refused with the text box's content
    if (this.context === "band") {
      return [err(at, "A header or footer cannot hold a footnote.")];
    }
    if (this.context === "footnote") {
      return [err(at, "A footnote cannot hold a footnote.")];
    }
    const errors: ValidationError[] = [];
    if (typeof run.text === "string" && run.text !== "") {
      errors.push(err(`${runPath}/text`, 'A footnote run\'s text must be "": Word numbers the mark. Put the text it follows in the run before it.'));
    }
    const note = run.footnote;
    // An empty JSON array is PHP's empty object too: both are "no blocks", below.
    if (!isPlainObject(note) && !(Array.isArray(note) && note.length === 0)) {
      errors.push(err(at, 'Footnote must be an object: {"blocks": [{"type": "paragraph", "runs": [{"text": "..."}]}]}.'));
      return errors;
    }
    const blocks = (note as Any).blocks;
    if (!Array.isArray(blocks) || blocks.length === 0) {
      errors.push(
        err(`${at}/blocks`, 'Footnote requires `blocks`: a non-empty list of blocks, e.g. [{"type": "paragraph", "runs": [{"text": "Source: ..."}]}].'),
      );
      return errors;
    }

    const outer = this.context;
    this.context = "footnote";
    try {
      blocks.forEach((block: Any, i: number) => {
        if (isPlainObject(block) && (Schema.FOOTNOTE_REFUSED_TYPES as readonly string[]).includes((block as Any).type)) {
          return; // refused below
        }
        errors.push(...this.validateBlock(block, `${at}/blocks/${i}`));
      });
    } finally {
      this.context = outer;
    }
    this.refuseInFootnote(blocks, `${at}/blocks`, errors);
    return errors;
  }

  private refuseInFootnote(blocks: Any[], path: string, errors: ValidationError[], depth = 0): void {
    if (depth > MAX_DEPTH) return;
    blocks.forEach((block: Any, i: number) => {
      if (!isPlainObject(block)) return;
      const at = `${path}/${i}`;
      const type = (block as Any).type;
      if ((Schema.FOOTNOTE_REFUSED_TYPES as readonly string[]).includes(type)) {
        errors.push(err(`${at}/type`, `A footnote cannot hold a ${type} block.`));
        return;
      }
      if (type === "quote" && Array.isArray((block as Any).blocks)) {
        this.refuseInFootnote((block as Any).blocks, `${at}/blocks`, errors, depth + 1);
      }
      if (type === "table" && Array.isArray((block as Any).rows)) {
        (block as Any).rows.forEach((row: Any, r: number) => {
          const cells = isPlainObject(row) && Array.isArray((row as Any).cells) ? (row as Any).cells : [];
          cells.forEach((cell: Any, c: number) => {
            if (isPlainObject(cell) && Array.isArray((cell as Any).blocks)) {
              this.refuseInFootnote((cell as Any).blocks, `${at}/rows/${r}/cells/${c}/blocks`, errors, depth + 1);
            }
          });
        });
      }
    });
  }

  private validateListItem(item: Any, path: string): ValidationError[] {
    const errors: ValidationError[] = [];
    if (!isPlainObject(item)) {
      return [err(path, "Each list item must be a JSON object with a `runs` array.")];
    }
    errors.push(...this.validateRuns(item.runs, `${path}/runs`));
    errors.push(...checkParagraphProps(item, path));
    if (item.children !== undefined) {
      if (!Array.isArray(item.children)) {
        errors.push(err(`${path}/children`, "List item `children` must be an array of list items."));
      } else {
        item.children.forEach((child: Any, i: number) => {
          errors.push(...this.validateListItem(child, `${path}/children/${i}`));
        });
      }
    }
    return errors;
  }
}
