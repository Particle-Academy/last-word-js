import { append, asText, clone, isNumeric, isPlainObject, phpRound, phpTruthy } from "../util";
import { Schema } from "./schema";
import type { ValidationError } from "./types";
import { Validator, hasFootnote, needsNewPage, validateChart } from "./validator";
import { columnCount, fitColumns, isFiniteNumber, textTwips, textWidth } from "./columns";
import { allRuns, foldCase, mapRuns, type RunWhere } from "./run-walk";
import { plural } from "./anchor";
import { Comments } from "./comments";
import { Revisions } from "./revisions";
import { Shapes } from "./shapes";
import { Styles } from "./styles";
import { fitNesting } from "./nesting";
import { chartLabel } from "../helpers/chart";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

/** What a shape becomes, by where it cannot stay. */
const SHAPE_REFUSED: Record<RunWhere, string> = {
  textbox: "inside a text box with its text: text boxes do not nest",
  band: "with its text: a header or footer cannot hold a shape",
  footnote: "with its text: a footnote cannot hold a shape",
  body: `with its text: a document holds at most ${Shapes.MAX_SHAPES} shapes`,
};

/** The block types each place that is not the body refuses, and the note a drop leaves. */
const REFUSED_IN: Record<Exclude<RunWhere, "body">, { types: readonly string[]; message: (type: string) => string }> = {
  band: { types: Schema.BAND_REFUSED_TYPES, message: (type) => `dropped a ${type} block: a header or footer cannot hold one` },
  footnote: { types: Schema.FOOTNOTE_REFUSED_TYPES, message: (type) => `Dropped a ${type} block: a footnote cannot hold one.` },
  textbox: { types: Shapes.TEXTBOX_REFUSED_TYPES, message: (type) => `dropped a ${type} block: a text box cannot hold one` },
};

/** A block's or item's runs, or the `text` an agent typed on it instead. */
function runsOf(owner: Any): Any {
  return !Array.isArray(owner.runs) && typeof owner.text === "string" ? owner.text : owner.runs;
}

/** A scalar as PHP's `(string)` cast gives it (true "1", false ""); null for anything else. */
function scalarText(value: unknown): string | null {
  if (typeof value === "string") return value;
  if (typeof value === "number") return Number.isFinite(value) ? String(value) : null;
  if (typeof value === "boolean") return value ? "1" : "";
  return null;
}

/** `{chartType, title, categories, series: [{name, values, color}]}` as the chart block it stands for. */
function chartFromShorthand(block: Any): Record<string, unknown> {
  const chartType = typeof block.chartType === "string" ? block.chartType.toLowerCase() : "column";
  const type = chartType === "line" ? "line" : chartType === "pie" ? "pie" : "bar";
  const categories: Any[] = Array.isArray(block.categories) ? block.categories : [];

  const series: Record<string, unknown>[] = [];
  for (const one of block.series as Any[]) {
    if (!isPlainObject(one)) continue;
    const o = one as Any;
    const out: Record<string, unknown> = { type };
    if (o.name !== undefined) out.name = o.name;
    const values: Any[] = Array.isArray(o.values) ? o.values : Array.isArray(o.data) ? o.data : [];
    out.data = type === "pie" ? values.map((value, i) => ({ name: chartLabel(categories[i]) ?? `Slice ${i + 1}`, value })) : values;
    if (typeof o.color === "string") out.itemStyle = { color: o.color };
    series.push(out);
  }

  const option: Record<string, unknown> = {};
  if (typeof block.title === "string" && block.title !== "") option.title = { text: block.title };
  if (type !== "pie") {
    const category = { type: "category", data: categories };
    const value = { type: "value" };
    if (chartType === "bar") {
      option.xAxis = value;
      option.yAxis = category;
    } else {
      option.xAxis = category;
      option.yAxis = value;
    }
  }
  option.series = series;

  const out: Record<string, unknown> = { type: "chart", option };
  for (const key of ["widthPx", "heightPx", "width", "numberFormat", "alt"]) {
    if (key in block) out[key] = block[key];
  }
  return out;
}

/**
 * Heuristic doc repair. Mirrors PHP `Schema\Repairer`. Never mutates input.
 *
 * Heuristics:
 *  - missing / non-array `blocks` → `[]`
 *  - bare strings in `blocks` → paragraphs; `runs: "text"` → `[{ text }]`;
 *    string entries inside a runs array → `{ text }`
 *  - heading levels clamped to 1..6 (non-numeric → 1)
 *  - unknown block types dropped, with the error retained in `notes`
 *  - list items given as strings → `{ runs: [{ text }] }`
 */
export class Repairer {
  /** Errors describing content the last `repair()` call had to drop. */
  notes: ValidationError[] = [];

  /** Where a block or run is being repaired, and so whether it may stay. */
  private context: RunWhere = "body";

  /** Shapes kept so far: past `Shapes.MAX_SHAPES` a shape becomes its text. */
  private shapes = 0;

  /** The blocks of footnotes met in the text box being repaired: they follow it. */
  private boxSpill: Record<string, unknown>[] = [];

  repair(docInput: Any): Record<string, unknown> {
    this.notes = [];
    this.context = "body";
    this.shapes = 0;
    this.boxSpill = [];
    // First: every other repair walks the document, which may be of any depth until now.
    const doc: Any = isPlainObject(docInput) ? clone(this.withinNesting(docInput)) : {};

    if (doc.title !== undefined && typeof doc.title !== "string") {
      doc.title = asText(doc.title);
    }
    let out: Any = doc;
    if ("meta" in doc) out = this.repairMeta(doc);
    if (out.styles !== undefined) {
      const styles = Styles.repair(out.styles, this.notes);
      if (styles === null) delete out.styles;
      else out.styles = styles;
    }
    out.blocks = this.repairBlocks(out.blocks ?? [], "/blocks");
    out = Comments.repair(out, this.notes);
    out = Revisions.repair(out, this.notes);

    // A `{blocks}` header or footer (PHP 0.14.0, last-word#6)
    // is repaired in the band's context, so a footnote in it is dropped with a
    // note, as PHP does: a header or footer cannot hold one. Every band key,
    // first and even included (PHP 0.16.0).
    if (isPlainObject(out.page)) {
      if ("start" in out.page) {
        delete (out.page as Any).start;
        this.notes.push({ path: "/page/start", message: "removed start from the document page: it says how a break's stretch begins" });
      }
      out.page = this.repairPage(out.page, "/page");
    }
    this.repairColumnsFit(out);

    return this.repairBookmarks(out);
  }

  /** The document with every block nested too deep replaced by what it holds: the text stays, the quote, table or text box around it goes. */
  private withinNesting(doc: Any): Any {
    const { doc: out, paths } = fitNesting(doc);
    for (const path of paths) this.notes.push({ path, message: "replaced blocks nested too deep to write with what they hold" });
    return out;
  }

  /**
   * The document-wide half of bookmarks and internal links, once every run is repaired: a toc
   * past `MAX_TOCS` goes; a bookmark whose name is taken, or past `MAX_BOOKMARKS`, loses its
   * name; an internal link to no bookmark loses its link and keeps its text. Mirrors PHP.
   */
  private repairBookmarks(doc: Any): Any {
    const note = (path: string, message: string): void => void this.notes.push({ path, message });
    let tocs = 0;
    doc.blocks = (doc.blocks as Any[]).filter((block, i) => {
      if (block?.type !== "toc" || ++tocs <= Schema.MAX_TOCS) return true;
      note(`/blocks/${i}`, `dropped a toc: a document holds at most ${Schema.MAX_TOCS}`);
      return false;
    });
    if (!allRuns(doc).some(({ run }) => run.bookmark !== undefined || (typeof run.link === "string" && run.link.startsWith("#")))) return doc;

    const seen = new Map<string, string>();
    const named = mapRuns(doc, (run, path, where) => {
      if (where !== "body" || !Schema.isBookmarkName(run.bookmark)) return run;
      const { bookmark, ...rest } = run;
      const taken = seen.get(foldCase(bookmark));
      if (taken !== undefined) note(`${path}/bookmark`, `dropped bookmark "${bookmark}": the name is already used at ${taken}`);
      else if (seen.size >= Schema.MAX_BOOKMARKS) note(`${path}/bookmark`, `dropped a bookmark: a document holds at most ${Schema.MAX_BOOKMARKS}`);
      else {
        seen.set(foldCase(bookmark), path);
        return run;
      }
      return rest;
    });
    return mapRuns(named, (run, path) => {
      if (typeof run.link !== "string" || !run.link.startsWith("#") || seen.has(foldCase(run.link.slice(1)))) return run;
      const { link, ...rest } = run;
      note(`${path}/link`, `dropped the link to "${link}": no bookmark of that name; the text stays`);
      return rest;
    });
  }

  /** A table of contents: `levels` coerced and clamped to 1-6; one nested in a quote or a cell is dropped. */
  private repairToc(block: Any, path: string): Record<string, unknown> | null {
    if (this.context === "body" && !/^\/blocks\/\d+$/.test(path)) {
      this.notes.push({ path, message: "dropped a toc: it goes at the top level of the body, not in a quote or a table cell" });
      return null;
    }
    if (!("levels" in block)) return { type: "toc" };
    const n = isNumeric(block.levels) ? Number(block.levels) : NaN;
    if (!Number.isInteger(n)) {
      this.notes.push({ path: `${path}/levels`, message: "dropped toc levels that are not a whole number" });
      return { type: "toc" };
    }
    const levels = Math.max(1, Math.min(Schema.MAX_HEADING_LEVEL, n));
    if (levels !== block.levels) this.notes.push({ path: `${path}/levels`, message: `set toc levels ${block.levels} to ${levels}` });
    return { type: "toc", levels };
  }

  /** A run's `bookmark` and `field`, where the context and the grammar allow them. */
  private repairRunMarks(run: Any, path: string): void {
    if (run.bookmark !== undefined) {
      const name = run.bookmark;
      let why: string | null = null;
      if (this.context === "band") why = "dropped a bookmark: a header or footer cannot hold one";
      else if (this.context === "footnote") why = "dropped a bookmark: a footnote cannot hold one";
      else if (this.context === "textbox") why = "dropped a bookmark: a text box cannot hold one";
      else if (!Schema.isBookmarkName(name) || name.startsWith(Schema.BOOKMARK_RESERVED_PREFIX)) {
        why = "dropped a bookmark whose name is not a letter, then letters, digits or _, at most 40 characters (or is reserved)";
      }
      if (why !== null) {
        delete run.bookmark;
        this.notes.push({ path: `${path}/bookmark`, message: why });
      }
    }
    if (run.field !== undefined) {
      const at = `${path}/field`;
      if (!Schema.isFieldToken(run.field)) {
        delete run.field;
        this.notes.push({ path: at, message: "dropped a field that is not exactly one field token; the text stays" });
      } else if (this.context === "band") {
        run.text = run.field;
        delete run.field;
        this.notes.push({ path: at, message: "moved the field into the text as its token: a header or footer takes the token in its text" });
      }
    }
  }

  /** A page object, wherever it sits: its decoration, its columns' shape, and the blocks of its bands. */
  private repairPage(input: Any, at: string): Any {
    const page = this.repairPageDecoration(input, at);
    if ("columns" in page) {
      const columns = this.repairColumnsShape(page.columns, `${at}/columns`);
      if (columns === null) delete page.columns;
      else page.columns = columns;
    }
    for (const kind of Schema.PAGE_BANDS) {
      const band = page[kind];
      if (!isPlainObject(band) || !Array.isArray((band as Any).blocks)) continue;
      const outer = this.context;
      this.context = "band";
      try {
        const path = `${at}/${kind}/blocks`;
        page[kind] = { ...band, blocks: this.dropRefused(this.repairBlocks((band as Any).blocks, path), path) };
      } finally {
        this.context = outer;
      }
    }
    return page;
  }

  /**
   * A `columns` value's shape: not an object, or no usable count, and it goes; a count past
   * `MAX_COLUMNS` is clamped; bad gaps and widths go, so the columns are equal. Whether it
   * FITS is `repairColumnsFit()`'s, once every page is known. Null is no columns. Notes and
   * results are PHP's (`Repairer::repairColumnsShape()`).
   */
  private repairColumnsShape(columns: Any, path: string): Any | null {
    const note = (where: string, message: string): void => void this.notes.push({ path: where, message });
    if (!isPlainObject(columns) || Object.keys(columns).length === 0) {
      note(path, "removed columns that are not an object: one column");
      return null;
    }
    const c = columns as Any;
    let count = typeof c.count === "string" && /^\s*\d+\s*$/.test(c.count) ? Number(c.count) : c.count;
    if (!Number.isInteger(count) || count < 1) {
      note(path, "removed columns with no whole count of 1 or more: one column");
      return null;
    }
    if (count > Schema.MAX_COLUMNS) {
      note(`${path}/count`, `set columns count ${count} to ${Schema.MAX_COLUMNS}, the most Word allows`);
      count = Schema.MAX_COLUMNS;
    }
    const unknown = Object.keys(c).filter((k) => !(Schema.COLUMNS_KEYS as readonly string[]).includes(k)).length;
    if (unknown > 0) {
      // The keys are the document's own strings: counted, never echoed.
      note(path, `dropped ${unknown} key${unknown === 1 ? "" : "s"} columns does not take (count, space, separator, widths, spaces)`);
    }
    if (count === 1) {
      if (Object.keys(c).length > 1) note(path, 'one column takes no other key: kept {"count": 1}');
      return { count: 1 };
    }
    const out: Any = { count };
    const gap = (v: Any): boolean => isFiniteNumber(v) && v >= 0;
    if ("space" in c) {
      if (gap(c.space)) out.space = c.space;
      else if (isFiniteNumber(c.space)) {
        out.space = 0;
        note(`${path}/space`, "set a negative column gap to 0");
      } else note(`${path}/space`, `dropped a column gap that is not a number: ${Schema.COLUMN_SPACE_DEFAULT}pt`);
    }
    if ("separator" in c) {
      if (typeof c.separator !== "boolean") note(`${path}/separator`, "coerced the column separator to true or false");
      if (phpTruthy(c.separator)) out.separator = true;
    }
    if (c.widths !== undefined && c.widths !== null) {
      if (Array.isArray(c.widths) && c.widths.length === count && c.widths.every((w: Any) => isFiniteNumber(w) && w >= Schema.MIN_COLUMN_WIDTH)) out.widths = c.widths;
      else note(`${path}/widths`, `dropped column widths that are not one number of at least ${Schema.MIN_COLUMN_WIDTH}pt per column: equal columns`);
    }
    if ("spaces" in c) {
      if (out.widths !== undefined && !("space" in c) && Array.isArray(c.spaces) && c.spaces.length === count - 1 && c.spaces.every(gap)) out.spaces = c.spaces;
      else note(`${path}/spaces`, "dropped column gaps that are not one number of 0 or more per gap, with widths and without space");
    }
    // In the agent's own order: a repair changes values, not the layout of the JSON.
    return { ...Object.fromEntries(Object.keys(c).filter((k) => k in out).map((k) => [k, out[k]])), ...out };
  }

  /**
   * What only the whole document can say about columns: each stretch's columns fit ITS text
   * width, inherited ones included, and a column break sits in a stretch that has columns.
   * Columns that do not fit become the nearest that do; nothing else moves, so no text is
   * lost. Mirrors PHP `repairColumnsFit()`.
   */
  private repairColumnsFit(doc: Any): void {
    const counts = new Map<number, number>();
    let carried = isPlainObject(doc.page) ? doc.page.columns : undefined;
    let i = 0;
    for (const stretch of Schema.stretches(doc)) {
      const at = stretch.break;
      if (at !== null) i = at + 1;
      const holder = at === null ? doc : doc.blocks[at];
      const own = holder.page;
      let columns = isPlainObject(own) && "columns" in own ? own.columns : carried;
      if (isPlainObject(columns)) {
        const fitted = fitColumns(columns, textTwips(stretch.doc));
        if (fitted !== columns) {
          this.notes.push({
            path: at === null ? "/page/columns" : `/blocks/${at}/page/columns`,
            message: `set columns to ${JSON.stringify(fitted)}: as given they do not fit the text width of ${phpRound(textWidth(stretch.doc) * 100) / 100}pt`,
          });
          holder.page = { ...(isPlainObject(own) ? own : {}), columns: fitted };
          columns = fitted;
        }
      }
      carried = columns;
      for (const _ of stretch.blocks) counts.set(i++, columnCount(columns));
    }
    doc.blocks = (doc.blocks as Any[]).filter((block, n) => {
      const keep = block?.type !== "columnBreak" || (counts.get(n) ?? 1) > 1;
      if (!keep) this.notes.push({ path: `/blocks/${n}`, message: "dropped a columnBreak: its stretch has one column" });
      return keep;
    });
  }

  /** A page colour or frame that would not validate goes, with the reason: guessing one is not repair. */
  private repairPageDecoration(input: Any, at: string): Any {
    const page: Any = { ...input };
    for (const key of ["background", "border"]) {
      if (!(key in page)) continue;
      const probe: Any = { [key]: page[key] };
      for (const k of ["size", "orientation"]) if (page[k] !== undefined) probe[k] = page[k];
      const bad = new Validator().validate({ page: probe, blocks: [] }).find((e) => e.path.startsWith(`/page/${key}`));
      if (bad !== undefined) {
        delete page[key];
        this.notes.push({ path: `${at}/${key}`, message: `removed an invalid page ${key}: ${bad.message}` });
      }
    }
    return page;
  }

  /**
   * A page break. `page` stays, and page keys typed on the break itself move into it,
   * each with a note: stripped, an orientation change would be silently undone and
   * still report success. A background goes, also with a note. As PHP's
   * `repairPageBreak()`, in its words; anything else on the break is kept, as this
   * engine always has.
   */
  private repairPageBreak(block: Any, path: string): Any {
    const out: Any = { ...block };
    let page = out.page;
    const moved: Any = {};
    for (const key of Schema.PAGE_BREAK_NEAR_MISS_KEYS) {
      if (out[key] === undefined) continue;
      if (isPlainObject(page) && (page as Any)[key] !== undefined) {
        this.notes.push({ path: `${path}/${key}`, message: `dropped ${key} from the break: its page already says what it is` });
      } else {
        moved[key] = out[key];
        this.notes.push({ path: `${path}/${key}`, message: `moved ${key} into the break's "page": a break's page settings go there` });
      }
      delete out[key];
    }
    if (Object.keys(moved).length > 0) page = isPlainObject(page) ? { ...(page as Any), ...moved } : moved;
    if (page === undefined || page === null) {
      delete out.page;
      return out;
    }
    if (!Schema.isPageObject(page)) {
      delete out.page;
      this.notes.push({ path: `${path}/page`, message: "removed: page on a break must be an object of page settings, {} for a new stretch with nothing changed" });
      return out;
    }
    if (!/^\/blocks\/\d+$/.test(path)) {
      delete out.page;
      this.notes.push({ path: `${path}/page`, message: "removed: page settings go on a top-level page break; a break nested in a quote or a table cell cannot change the page" });
      return out;
    }
    if (isPlainObject(page) && (page as Any).background !== undefined) {
      page = { ...(page as Any) };
      delete page.background;
      this.notes.push({ path: `${path}/page/background`, message: "removed background from the break: a document has one page colour" });
    }
    if (isPlainObject(page) && "start" in page) {
      const { start, ...rest } = page as Any;
      if (!(Schema.SECTION_STARTS as readonly Any[]).includes(start)) {
        page = rest;
        this.notes.push({ path: `${path}/page/start`, message: "removed a start that is not nextPage or continuous: the break starts a new page" });
      } else if (start === "continuous" && Object.keys(rest).some(needsNewPage)) {
        page = rest;
        this.notes.push({ path: `${path}/page/start`, message: "removed start continuous: the break changes more than columns, so it starts a new page and keeps every change" });
      }
    }
    out.page = isPlainObject(page) ? this.repairPage(page, `${path}/page`) : page;
    return out;
  }

  /**
   * `meta` (PHP 0.16.0): `meta.title` moves to the top-level `title` when there
   * is none (and is dropped when there is: the top-level one is the title); a
   * non-text author is coerced when it is a scalar and dropped otherwise; a
   * `meta` that is not an object is dropped, each with a note. Mirrors PHP
   * `Repairer::repairMeta()`, the title placed first as PHP places it.
   */
  private repairMeta(doc: Any): Any {
    const meta = doc.meta;
    if (Array.isArray(meta) && meta.length === 0) {
      doc.meta = {}; // PHP's empty object
      return doc;
    }
    if (!isPlainObject(meta)) {
      delete doc.meta;
      this.notes.push({ path: "/meta", message: "Dropped a meta that is not an object." });
      return doc;
    }
    const m: Any = { ...meta };
    let out: Any = doc;
    if ("title" in m) {
      if (!("title" in doc) && typeof m.title === "string") {
        out = { title: m.title, ...doc };
        this.notes.push({ path: "/meta/title", message: "Moved meta.title to the document title." });
      } else {
        this.notes.push({ path: "/meta/title", message: 'Dropped meta.title: the document title is the top-level "title".' });
      }
      delete m.title;
    }
    if ("author" in m && typeof m.author !== "string") {
      if (["number", "boolean", "bigint"].includes(typeof m.author)) {
        // PHP's (string) cast: true is "1", false is "".
        m.author = typeof m.author === "boolean" ? (m.author ? "1" : "") : String(m.author);
        this.notes.push({ path: "/meta/author", message: "Coerced a non-text author to text." });
      } else {
        delete m.author;
        this.notes.push({ path: "/meta/author", message: "Dropped a non-text author." });
      }
    }
    out.meta = m;
    return out;
  }

  private repairBlocks(blocks: Any, path: string): Record<string, unknown>[] {
    if (!Array.isArray(blocks)) return [];
    const out: Record<string, unknown>[] = [];
    blocks.forEach((block: Any, i: number) => {
      if (isPlainObject(block) && block.type === "shape") {
        append(out, this.repairShape(block, `${path}/${i}`));
        return;
      }
      const repaired = this.repairBlock(block, `${path}/${i}`);
      if (repaired !== null) out.push(repaired);
    });
    return out;
  }

  private repairBlock(block: Any, path: string): Record<string, unknown> | null {
    // A bare string block coerces to a paragraph.
    if (typeof block === "string") {
      return { type: "paragraph", runs: [{ text: block }] };
    }
    if (!isPlainObject(block)) {
      this.notes.push({ path, message: "Dropped non-object block during repair." });
      return null;
    }
    if (typeof block.type !== "string" || !(Schema.BLOCK_TYPES as readonly string[]).includes(block.type)) {
      // Common LLM slip: `{ type: "text", text: "…" }` → paragraph.
      if (typeof block.text === "string") {
        return { type: "paragraph", runs: [{ text: block.text }] };
      }
      this.notes.push({
        path: `${path}/type`,
        message: `Dropped block with unknown type \`${asText(block.type)}\` during repair.`,
      });
      return null;
    }

    switch (block.type) {
      case "heading": {
        let level = isNumeric(block.level) ? Math.trunc(Number(block.level)) : 1;
        if (level < 1) level = 1;
        if (level > Schema.MAX_HEADING_LEVEL) level = Schema.MAX_HEADING_LEVEL;
        block.level = level;
        block.runs = this.repairRuns(runsOf(block), `${path}/runs`);
        break;
      }
      case "paragraph":
        block.runs = this.repairRuns(runsOf(block), `${path}/runs`);
        if (block.align !== undefined && !(Schema.ALIGNMENTS as readonly string[]).includes(block.align)) {
          delete block.align;
        }
        break;

      case "list":
        if (block.ordered !== undefined) block.ordered = Boolean(block.ordered);
        block.items = this.repairListItems(block.items, `${path}/items`);
        break;

      case "table":
        block.rows = this.repairRows(block.rows, path);
        break;

      case "code":
        block.text = asText(block.text);
        if (block.language !== undefined && typeof block.language !== "string") delete block.language;
        break;

      case "quote":
        block.blocks = this.repairBlocks(block.blocks ?? [], `${path}/blocks`);
        break;

      case "image":
        // A named image (`image:<name>`, CC-fancy-0039) is kept: whether the name is
        // registered is for validation to say, with `image_unknown`, rather than for
        // repair to settle by dropping the image the model asked for. Mirrors PHP.
        if (typeof block.src !== "string" || (!block.src.startsWith("data:image/") && !block.src.startsWith("image:"))) {
          this.notes.push({ path: `${path}/src`, message: "Dropped image without a usable data URL during repair." });
          return null;
        }
        for (const key of ["widthPx", "heightPx"] as const) {
          if (block[key] !== undefined && (!isNumeric(block[key]) || Number(block[key]) <= 0)) {
            delete block[key];
          } else if (block[key] !== undefined) {
            block[key] = Number(block[key]);
          }
        }
        if (block.alt !== undefined && typeof block.alt !== "string") delete block.alt;
        break;

      case "chart":
        return this.repairChart(block, path);

      case "pageBreak":
        return this.repairPageBreak(block, path);

      case "columnBreak":
        if (this.context !== "body" || !/^\/blocks\/\d+$/.test(path)) {
          this.notes.push({ path, message: "dropped a columnBreak: it goes at the top level of the body, not in a quote or a table cell" });
          return null;
        }
        return { type: "columnBreak" };

      case "toc":
        return this.repairToc(block, path);

      case "hr":
        break;
    }

    return block;
  }

  /**
   * A shape or text box, and what follows it: its keys, then its blocks in the text box's
   * context. Where the model holds no shape (a header, a footnote, another text box, past the
   * cap) it becomes its blocks, and what a box is too small for follows it. Mirrors PHP
   * `Repairer::repairShape()`.
   */
  private repairShape(block: Any, path: string): Record<string, unknown>[] {
    const note = (at: string, message: string): void => void this.notes.push({ path: at, message });
    const inside = `${path}/blocks`;
    if (typeof block.blocks === "string") {
      block.blocks = block.blocks === "" ? [] : [{ type: "paragraph", runs: [{ text: block.blocks }] }];
      note(inside, "coerced a text box's text to a paragraph block");
    } else if (isPlainObject(block.blocks)) {
      block.blocks = Object.keys(block.blocks).length === 0 ? [] : [block.blocks];
      if (block.blocks.length > 0) note(inside, "coerced a single block to a list of blocks");
    } else if (block.blocks !== undefined && !Array.isArray(block.blocks)) {
      delete block.blocks;
      note(inside, "dropped text box blocks that are not a list");
    }

    if (this.context !== "body" || this.shapes >= Shapes.MAX_SHAPES) {
      note(path, `replaced a shape ${SHAPE_REFUSED[this.context]}`);
      return this.repairBlocks(Shapes.flatten(block.blocks), path);
    }
    this.shapes++;
    Shapes.repairKeys(block, path, this.notes);
    if (block.blocks === undefined) return [block];

    this.context = "textbox";
    this.boxSpill = [];
    let inner: Record<string, unknown>[];
    try {
      inner = this.dropRefused(this.repairBlocks(block.blocks, inside), inside);
    } finally {
      this.context = "body";
    }
    if (Revisions.present({ blocks: inner })) {
      inner = Revisions.accepted(inner);
      note(inside, "accepted the tracked changes in a text box: it carries none");
    }
    const [kept, over] = Shapes.fit(inner);
    if (over.length > 0) {
      note(inside, `moved ${over.length} block${plural(over.length)} after the text box: it holds at most ${Shapes.MAX_BOX_BLOCKS} blocks and ${Shapes.MAX_BOX_TEXT} characters`);
    }
    block.blocks = kept;
    return [block, ...over, ...this.boxSpill];
  }

  /**
   * A chart block. Repairs the SHORTHAND an agent reaches for --
   * `{chartType, title, categories, series: [{name, values, color}]}`, where
   * `chartType` takes Word's words (column, bar = horizontal, line, pie) -- into
   * the ECharts option it stands for, and `series[].values` into `data`. A chart
   * that still cannot be drawn is dropped, with the reason kept. Mirrors PHP
   * `Repairer::repairChart()`.
   */
  private repairChart(input: Any, path: string): Record<string, unknown> | null {
    let block: Any = input;
    if (!isPlainObject(block.option) && Array.isArray(block.series)) {
      block = chartFromShorthand(block);
      this.notes.push({ path: `${path}/option`, message: "Converted the chart shorthand (chartType / categories / series[].values) to an ECharts option." });
    }

    const option = block.option;
    if (isPlainObject(option) && Array.isArray((option as Any).series)) {
      (option as Any).series = (option as Any).series.map((series: Any, i: number) => {
        if (isPlainObject(series) && (series as Any).data === undefined && Array.isArray((series as Any).values)) {
          const { values, ...rest } = series as Any;
          this.notes.push({ path: `${path}/option/series/${i}/data`, message: 'Renamed series "values" to "data", as ECharts names it.' });
          return { ...rest, data: values };
        }
        return series;
      });
    }

    for (const key of ["widthPx", "heightPx"] as const) {
      if (block[key] !== undefined && block[key] !== null && !(typeof block[key] === "number" && Number.isFinite(block[key]) && block[key] > 0)) {
        delete block[key];
      }
    }
    if (block.width !== undefined && block.width !== null && !(typeof block.width === "number" && block.width > 0 && block.width <= 100)) {
      delete block.width;
    }
    if (block.numberFormat !== undefined && block.numberFormat !== null && !(typeof block.numberFormat === "string" && block.numberFormat !== "")) {
      delete block.numberFormat;
    }
    if (block.alt !== undefined && block.alt !== null && typeof block.alt !== "string") delete block.alt;

    if (validateChart(block, path).length > 0) {
      this.notes.push({ path, message: "Dropped a chart that cannot be drawn (see Agent.validate() for why)." });
      return null;
    }
    return block;
  }

  private repairRuns(runs: Any, path: string): Record<string, unknown>[] {
    // A bare string coerces to a single run.
    if (typeof runs === "string") return [{ text: runs }];
    if (!Array.isArray(runs)) return [];
    const out: Record<string, unknown>[] = [];
    for (const [i, run] of runs.entries()) {
      if (typeof run === "string") {
        out.push({ text: run });
        continue;
      }
      if (!isPlainObject(run)) continue;
      if (hasFootnote(run)) {
        append(out, this.repairFootnoteRun(run, `${path}/${i}`));
        continue;
      }
      run.text = asText(run.text);
      for (const flag of ["bold", "italic", "underline", "strike", "code"] as const) {
        if (run[flag] !== undefined && typeof run[flag] !== "boolean") run[flag] = Boolean(run[flag]);
      }
      if (run.link !== undefined && typeof run.link !== "string") delete run.link;
      for (const key of ["color", "highlight"] as const) {
        if (run[key] !== undefined && (typeof run[key] !== "string" || !/^#[0-9a-fA-F]{6}$/.test(run[key]))) {
          delete run[key];
        }
      }
      this.repairRunMarks(run, `${path}/${i}`);
      out.push(run);
    }
    return out;
  }

  /**
   * A footnote run, repaired into what it should have been: text the agent
   * typed on the mark moves to a run of its own before it (losing nothing), a
   * missing `text` becomes "", a bare string or a bare list of blocks is
   * wrapped, and a footnote where Word cannot hold one (a header or footer,
   * another footnote) is dropped with a note. Mirrors PHP
   * `Repairer::repairFootnoteRun()`.
   */
  private repairFootnoteRun(input: Any, path: string): Record<string, unknown>[] {
    const { footnote, ...run } = input as Any;
    let note: Any = footnote;
    for (const key of ["bookmark", "field"]) {
      if (run[key] === undefined) continue;
      delete run[key];
      this.notes.push({ path: `${path}/${key}`, message: `dropped ${key} from a footnote mark` });
    }
    const out: Record<string, unknown>[] = [];
    const typed = scalarText(run.text);
    if (typed !== null && typed !== "") {
      run.text = typed;
      out.push(run);
      this.notes.push({ path: `${path}/text`, message: "Moved text typed on a footnote mark into a run of its own before it." });
    }

    if (this.context === "textbox") {
      // A text box holds no footnote: its text follows the box instead.
      this.context = "body";
      try {
        for (const moved of this.repairFootnoteRun({ text: "", footnote: note }, path)) {
          append(this.boxSpill, (moved.footnote as Any).blocks);
          this.notes.push({ path: `${path}/footnote`, message: "moved a footnote's text after the text box: a text box cannot hold a footnote" });
        }
      } finally {
        this.context = "textbox";
      }
      return out;
    }
    if (this.context !== "body") {
      this.notes.push({
        path: `${path}/footnote`,
        message: this.context === "band" ? "Dropped a footnote: a header or footer cannot hold one." : "Dropped a footnote inside a footnote.",
      });
      return out;
    }

    if (typeof note === "string" && note !== "") {
      note = { blocks: [{ type: "paragraph", runs: [{ text: note }] }] };
      this.notes.push({ path: `${path}/footnote`, message: "Coerced a string footnote to {blocks: [paragraph]}." });
    } else if (Array.isArray(note) && note.length > 0) {
      note = { blocks: note };
      this.notes.push({ path: `${path}/footnote`, message: "Coerced a list of blocks to {blocks}." });
    }
    let blocks: Any = isPlainObject(note) ? (note as Any).blocks : null;
    if (typeof blocks === "string" && blocks !== "") {
      blocks = [{ type: "paragraph", runs: [{ text: blocks }] }];
    }
    if (!Array.isArray(blocks)) {
      this.notes.push({ path: `${path}/footnote`, message: "Dropped a footnote without blocks." });
      return out;
    }

    const at = `${path}/footnote/blocks`;
    this.context = "footnote";
    try {
      blocks = this.dropRefused(this.repairBlocks(blocks, at), at);
    } finally {
      this.context = "body";
    }
    if (blocks.length === 0) {
      this.notes.push({ path: `${path}/footnote`, message: "Dropped a footnote with no blocks left." });
      return out;
    }
    if (!Object.prototype.hasOwnProperty.call(run, "text")) {
      this.notes.push({ path: `${path}/text`, message: 'Defaulted a footnote run\'s text to "".' });
    }
    out.push({ text: "", footnote: { blocks } });
    return out;
  }

  /** A footnote's, a band's or a text box's blocks without what it cannot hold, at any depth, each drop noted. */
  private dropRefused(blocks: Record<string, unknown>[], path: string): Record<string, unknown>[] {
    const out: Record<string, unknown>[] = [];
    blocks.forEach((block: Any, i: number) => {
      const at = `${path}/${i}`;
      const type = block?.type;
      const { types, message } = REFUSED_IN[this.context as keyof typeof REFUSED_IN];
      if (types.includes(type)) {
        this.notes.push({ path: at, message: message(type) });
        return;
      }
      if (type === "quote" && Array.isArray(block.blocks)) {
        block.blocks = this.dropRefused(block.blocks, `${at}/blocks`);
      }
      if (type === "table" && Array.isArray(block.rows)) {
        block.rows.forEach((row: Any, r: number) => {
          (Array.isArray(row?.cells) ? row.cells : []).forEach((cell: Any, c: number) => {
            if (Array.isArray(cell?.blocks)) {
              cell.blocks = this.dropRefused(cell.blocks, `${at}/rows/${r}/cells/${c}/blocks`);
            }
          });
        });
      }
      out.push(block);
    });
    return out;
  }

  private repairListItems(items: Any, path: string): Record<string, unknown>[] {
    if (!Array.isArray(items)) return [];
    const out: Record<string, unknown>[] = [];
    for (const [i, item] of items.entries()) {
      if (typeof item === "string") {
        out.push({ runs: [{ text: item }] });
        continue;
      }
      if (!isPlainObject(item)) continue;
      item.runs = this.repairRuns(runsOf(item), `${path}/${i}/runs`);
      if (item.children !== undefined) {
        const children = this.repairListItems(item.children, `${path}/${i}/children`);
        if (children.length > 0) item.children = children;
        else delete item.children;
      }
      out.push(item);
    }
    return out;
  }

  private repairRows(rows: Any, path: string): Record<string, unknown>[] {
    if (!Array.isArray(rows)) return [];
    const out: Record<string, unknown>[] = [];
    rows.forEach((row: Any, r: number) => {
      if (!isPlainObject(row)) return;
      if (row.header !== undefined) row.header = Boolean(row.header);
      const cells = Array.isArray(row.cells) ? row.cells : [];
      row.cells = cells
        .filter((cell: Any) => isPlainObject(cell) || typeof cell === "string")
        .map((cell: Any, c: number) => {
          if (typeof cell === "string") {
            return { blocks: [{ type: "paragraph", runs: [{ text: cell }] }] };
          }
          cell.blocks = this.repairBlocks(cell.blocks ?? [], `${path}/rows/${r}/cells/${c}/blocks`);
          if (Number.isInteger(cell.colSpan) && cell.colSpan > Schema.MAX_COL_SPAN) {
            this.notes.push({
              path: `${path}/rows/${r}/cells/${c}/colSpan`,
              message: `Clamped colSpan ${cell.colSpan} to ${Schema.MAX_COL_SPAN}.`,
            });
            cell.colSpan = Schema.MAX_COL_SPAN;
          }
          return cell;
        });
      out.push(row);
    });
    return out;
  }
}
