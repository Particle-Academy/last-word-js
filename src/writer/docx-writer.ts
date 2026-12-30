/**
 * DocxWriter — Doc JSON model → .docx bytes (OOXML / WordprocessingML).
 * Deterministic: no timestamps, fixed zip entry order, rel ids assigned in
 * traversal order. Mirrors PHP `Writer\DocxWriter`.
 */

import { Xml } from "../helpers/xml";
import { Shapes } from "../schema/shapes";
import { Styles, type StyleKey, type StyleProperty, type StyleValues } from "../schema/styles";
import { CommentsPart, RAW, type Marked } from "./comments-part";
import { MoveRanges, REVISION_TAGS, continuesOuter, continuesDeletion, revisionParts, revisionSpan } from "./revision-spans";
import { Revisions } from "../schema/revisions";
import { innerTwips, shapeDrawing } from "./shape-xml";
import { DocxTemplate } from "./docx-template";
import { TEMPLATE_MEDIA, type TemplatePage, type TemplatePart, type TemplateSection } from "./template-section";
import { base64Encode, parseDataUrl, sniffImageSize, type ImageSize } from "../helpers/image-size";
import { ByText } from "../helpers/by-text";
import type { Block, Doc, FieldToken, ListItem, Run } from "../schema/types";
import { Schema, type Stretch } from "../schema/schema";
import { allRuns, foldCase } from "../schema/run-walk";
import { zipSync, type ZipFile } from "../zip";
import { columnCount, columnGeometry, columnTextTwips } from "../schema/columns";
import { isPlainObject, phpTrim } from "../util";
import { DEFAULT_ASPECT, chartSpec, chartTitle } from "../helpers/chart";
import { chartRelsXml, chartXml, workbookParts } from "./chart-part";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

/** EMUs per pixel at 96 dpi. */
export const EMU_PER_PX = 9525;
/** Content width cap: 6.5in at 96 dpi. */
export const MAX_WIDTH_PX = 624;

const NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS_WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const NS_PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture";
const REL_STYLES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles";
const REL_NUMBERING = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering";
const REL_THEME = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme";
const REL_HYPERLINK = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
const REL_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
const REL_CHART = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";
const NS_C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
/** EMU per twip: the text column is measured in twips, a drawing in EMU. */
const EMU_PER_TWIP = 635;
/**
 * A chart's drawing id is offset from the images' so the two can never collide;
 * Word treats a repeated wp:docPr id as a damaged document. Shared with PHP.
 */
const CHART_DOCPR_BASE = 10000;

/** Shapes and text boxes number theirs above the charts' (at most `Shapes.MAX_SHAPES`). */
const SHAPE_DOCPR_BASE = 20000;
const REL_DOCUMENT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
const REL_CORE = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";
const REL_SETTINGS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings";
const REL_FOOTNOTES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes";
const REL_COMMENTS_EXTENDED = "http://schemas.microsoft.com/office/2011/relationships/commentsExtended";

/** The mark that opens a footnote's own text: Word's FootnoteReference-styled w:footnoteRef. Shared with PHP. */
const FOOTNOTE_MARK = `<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>`;

/** A run carrying a `footnote` key, as PHP's `array_key_exists('footnote', $run)`. */
function isFootnoteRun(run: unknown): boolean {
  return isPlainObject(run) && Object.prototype.hasOwnProperty.call(run, "footnote") && (run as Any).footnote !== undefined;
}
/** header / footer relationship types are `${REL_BASE}/header` and `${REL_BASE}/footer`. */
const REL_BASE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

const NUM_ID_BULLET = 1;
const NUM_ID_DECIMAL = 2;
const MAX_ILVL = 5;

/** How far a list's number or bullet hangs out from its text, in twips. */
export const LIST_HANGING = 360;
/** The furthest Word indents, in twips. */
export const MAX_INDENT = 31680;

/** The style each entry of `styles` stands for. */
const STYLE_IDS: Record<StyleKey, string> = {
  title: "Title",
  heading1: "Heading1",
  heading2: "Heading2",
  heading3: "Heading3",
  heading4: "Heading4",
  heading5: "Heading5",
  heading6: "Heading6",
  paragraph: "Normal",
  list: "ListParagraph",
  quote: "Quote",
  codeBlock: "CodeBlock",
  inlineCode: "InlineCode",
  footnote: "FootnoteText",
};

/** The attributes of a `w:spacing`, by the property each holds. */
const SPACING = { spaceBefore: "before", spaceAfter: "after", lineHeight: "line" } as const;
type Spacing = keyof typeof SPACING;
const SPACINGS = Object.keys(SPACING) as Spacing[];

/** A `w:spacing` with these properties of `styles`, in the file's units; "" for none. */
function spacingXml(units: Partial<Record<Spacing, number>>): string {
  let out = "";
  for (const property of SPACINGS) {
    if (units[property] !== undefined) out += ` w:${SPACING[property]}="${units[property]}"${property === "lineHeight" ? ` w:lineRule="auto"` : ""}`;
  }
  return out === "" ? "" : `<w:spacing${out}/>`;
}

/** Shaded fill for header cells. Shared with the PHP and Python engines. */
const HEADER_FILL = "E7E7E7";

/** Page sizes in twips (1/1440in), portrait. */
export const PAGE_SIZES: Record<string, [number, number]> = {
  letter: [12240, 15840],
  legal: [12240, 20160],
  a4: [11906, 16838],
};

/**
 * Cell margins every table gets unless it says otherwise, in POINTS —
 * 3 / 5.4 / 3 / 5.4, which is 60 / 108 / 60 / 108 twips. 108 is the value Word
 * itself uses for default side margins, which is why it reads as an odd number
 * rather than a round one.
 */
const DEFAULT_CELL_MARGINS_PT = { top: 3, left: 5.4, bottom: 3, right: 5.4 };

/** The border every table edge gets unless it says otherwise. */
const DEFAULT_BORDER = { style: "single", width: 0.5, color: undefined } as const;

const TABLE_EDGES = ["top", "left", "bottom", "right", "insideH", "insideV"] as const;
const BOX_EDGES = ["top", "left", "bottom", "right"] as const;

/** SDT tag prefixes used to round-trip block metadata that OOXML has no slot for. */
export const SDT_TAG_CODE = "lastword:code";
export const SDT_TAG_QUOTE = "lastword:quote";
/** Wraps a `{blocks}` header or footer's content (PHP `DocxWriter::SDT_TAG_BAND`, last-word#6). */
export const SDT_TAG_BAND = "lastword:band";

interface MediaFile {
  name: string; // e.g. image1.png
  bytes: Uint8Array;
  ext: string;
  /** Its size in pixels by its own header, measured once. */
  size: ImageSize | null;
}

interface Rel {
  id: string;
  type: string;
  target: string;
  external: boolean;
}

interface RenderCtx {
  /** pStyle applied to plain paragraphs (used inside quote SDTs). */
  paragraphStyle?: string;
}

function normalizeHex(hex: string): string {
  return hex.replace(/^#/, "").toUpperCase();
}

// ── Units and property fragments ────────────────────────────────────────────
//
// WordprocessingML measures four different things in four different units, and
// getting one wrong produces a document that opens fine and is the wrong size.
// They are collected here, once, so the three engines can be compared line for
// line:
//
//   points → TWENTIETHS of a point (twips)  spacing, indents, margins
//   points → HALF-points                    font size
//   points → EIGHTHS of a point             border width
//   percent → FIFTIETHS of a percent        table width
//
// Suite: fancy-conformance `last-word/docx-constructs`.

const isNum = (v: unknown): v is number => typeof v === "number" && Number.isFinite(v);

/** A whole number of units, held to what a 32-bit field takes, so none is written as `Infinity` or `1e+21`. */
const whole = (v: number): number => Math.max(-2147483647, Math.min(2147483647, Math.round(v)));

/** Points → twips. */
function twips(pt: unknown): number | null {
  return isNum(pt) ? whole(pt * 20) : null;
}

/** Points → half-points (w:sz on a run). */
function halfPoints(pt: unknown): number | null {
  return isNum(pt) && pt > 0 ? whole(pt * 2) : null;
}

/** #RRGGBB → RRGGBB, upper-cased. Anything else is null. */
function hex(value: unknown): string | null {
  return typeof value === "string" && /^#[0-9a-fA-F]{6}$/.test(value) ? normalizeHex(value) : null;
}

/** A running header / footer, normalised. */
interface Band {
  left: string;
  center: string;
  right: string;
  size: number;
  color: string;
}

/** A band spec, normalised; null when it asks for nothing. Mirrors PHP DocxWriter::band(). */
function band(spec: unknown): Band | null {
  if (!isPlainObject(spec) && !Array.isArray(spec)) return null;
  const s = spec as Any;
  const slot = (k: string): string => (typeof s[k] === "string" ? s[k] : "");
  const left = slot("left");
  const center = slot("center");
  const right = slot("right");
  if (left === "" && center === "" && right === "") return null;
  const size = isNum(s.size) && s.size > 0 ? s.size : 9;
  return { left, center, right, size, color: hex(s.color) ?? "6B7280" };
}

/** A band slot key's Word reference type and the part number it is written as. */
const BAND_SLOTS = [
  ["default", 1],
  ["first", 2],
  ["even", 3],
] as const;

/**
 * The number the first part of a later stretch takes: past the first stretch's slots,
 * as PHP's is past a template's (`DocxWriter::LATER_PART_NUMBER`).
 */
const LATER_PART_NUMBER = 5;

/** Whether a text anywhere in a value holds `needle`; the bytes of an image are no text. */
function mentions(value: unknown, needle: string): boolean {
  const stack: unknown[] = [value];
  while (stack.length > 0) {
    const one: Any = stack.pop();
    if (typeof one === "string" && one.includes(needle)) return true;
    if (typeof one !== "object" || one === null) continue;
    for (const key of Object.keys(one)) if (key !== "src" || one.type !== "image") stack.push(one[key]);
  }
  return false;
}

/** One kind's band parts by reference type: the relationship id of each. */
type Slots = Partial<Record<BandType, string>>;

/** A section break's dedicated paragraph takes as little of the page it ends as Word allows. */
const SECTION_PARAGRAPH = `<w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/></w:rPr>`;

type BandKind = "header" | "footer";
type BandType = (typeof BAND_SLOTS)[number][0];

const capitalise = (s: string): string => s.charAt(0).toUpperCase() + s.slice(1);

/** `<w:shd>` — the one spelling used for runs, paragraphs and cells alike. */
function shadingXml(color: unknown): string {
  const fill = hex(color);
  return fill === null ? "" : `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`;
}

/**
 * One border edge.
 *
 * `style: none` becomes `w:val="nil"` with no width and no colour, because nil
 * is the only way to REMOVE a border — a zero width is not it, and a white one
 * only hides it against a white page.
 */
function borderEdgeXml(tag: string, border: Any): string {
  const style = typeof border?.style === "string" ? border.style : "single";
  if (style === "none") return `<w:${tag} w:val="nil"/>`;
  const width = isNum(border?.width) ? border.width : 0.5;
  const sz = Math.max(2, Math.min(96, Math.round(width * 8)));
  const color = hex(border?.color) ?? "auto";
  return `<w:${tag} w:val="${Xml.attr(style)}" w:sz="${sz}" w:space="0" w:color="${color}"/>`;
}

/**
 * A border container (`w:pBdr`, `w:tblBorders`, `w:tcBorders`) in the edge
 * order its CT_ type declares. Absent edges are omitted, so a partial
 * `borders` stays partial.
 */
function bordersXml(wrapper: string, borders: Any, edges: readonly string[]): string {
  let inner = "";
  for (const edge of edges) {
    const spec = borders?.[edge];
    if (spec && typeof spec === "object") inner += borderEdgeXml(edge, spec);
  }
  return inner === "" ? "" : `<w:${wrapper}>${inner}</w:${wrapper}>`;
}

/**
 * A margin container (`w:tblCellMar`, `w:tcMar`). Sides are twips and a side
 * that was not given is not emitted.
 */
function marginsXml(wrapper: string, sides: Any): string {
  let inner = "";
  for (const side of BOX_EDGES) {
    const t = twips(sides?.[side]);
    if (t !== null) inner += `<w:${side} w:w="${t}" w:type="dxa"/>`;
  }
  return inner === "" ? "" : `<w:${wrapper}>${inner}</w:${wrapper}>`;
}

interface PageGeometry {
  w: number;
  h: number;
  top: number;
  right: number;
  bottom: number;
  left: number;
  orientation: "portrait" | "landscape";
  /** The header / footer distances (`w:pgMar` header / footer), in twips. */
  header: number;
  footer: number;
  /** From a template only: the model has no field for it. */
  gutter: number;
}

/**
 * Page size, margins and the header / footer distances, in twips. `base` is a template's
 * page (templateParts `page`): what the document does not set comes from it. Mirrors PHP
 * `pageGeometry()`.
 */
export function pageGeometry(page: Any, base: TemplatePage | null = null): PageGeometry {
  let w: number;
  let h: number;
  let baseLandscape = false;
  if (typeof page?.size === "string" || base === null || base.w === null || base.h === null) {
    const size = typeof page?.size === "string" ? page.size.toLowerCase() : "letter";
    [w, h] = (Object.prototype.hasOwnProperty.call(PAGE_SIZES, size) ? PAGE_SIZES[size] : undefined) ?? PAGE_SIZES.letter!;
  } else {
    // The template's own shape, held portrait so orientation applies to it as to a named size.
    [w, h] = [Math.min(base.w, base.h), Math.max(base.w, base.h)];
    baseLandscape = base.landscape || base.w > base.h;
  }

  const orientation =
    page?.orientation === "landscape" || page?.orientation === "portrait" ? page.orientation : baseLandscape ? "landscape" : "portrait";
  // Swapping the axes without w:orient gives a page that is the right shape
  // and prints portrait. Both are required.
  if (orientation === "landscape") [w, h] = [h, w];

  const side = (k: "top" | "right" | "bottom" | "left"): number => twips(page?.margins?.[k]) ?? base?.[k] ?? 1440;
  // The header / footer distances are `margins.header` / `margins.footer`
  // (Word keeps them on w:pgMar too). Unsigned in OOXML (ST_TwipsMeasure): an
  // unvalidated negative is 0. Mirrors PHP `pageGeometry()`.
  const distance = (k: "header" | "footer"): number => {
    const own = twips(page?.margins?.[k]);
    return own !== null ? Math.max(0, own) : (base?.[k] ?? 720);
  };

  return {
    w,
    h,
    top: side("top"),
    right: side("right"),
    bottom: side("bottom"),
    left: side("left"),
    orientation,
    header: distance("header"),
    footer: distance("footer"),
    gutter: base?.gutter ?? 0,
  };
}

/** Word's largest page-border `w:space`, in points (ECMA-376 17.6.10). */
const PAGE_BORDER_MAX_SPACE = 31;

/**
 * `page.border` as `w:pgBorders`. An inset Word can measure from the page edge (up to 31
 * points) is; a deeper one is measured from the text, as the margin less the inset and
 * width. A double is two rules of a third each with a third between, Word's double at
 * w:sz = width / 3. Mirrors PHP `pageBordersXml()`.
 */
function pageBordersXml(doc: unknown, page: PageGeometry): string {
  const frame = Schema.pageFrame(doc);
  if (frame === null) return "";
  const rule = frame.style === "double" ? frame.width / 3 : frame.width;
  const sz = Math.max(2, Math.min(96, Math.round(rule * 8)));
  const fromPage = frame.inset <= PAGE_BORDER_MAX_SPACE;
  let edges = "";
  for (const edge of BOX_EDGES) {
    const raw = fromPage ? frame.inset : page[edge] / 20 - frame.inset - frame.width;
    const space = Math.max(0, Math.min(PAGE_BORDER_MAX_SPACE, Math.round(raw)));
    edges += `<w:${edge} w:val="${frame.style}" w:sz="${sz}" w:space="${space}" w:color="${normalizeHex(frame.color)}"/>`;
  }
  return `<w:pgBorders w:offsetFrom="${fromPage ? "page" : "text"}">${edges}</w:pgBorders>`;
}

/**
 * A stretch's `w:cols` and the width, in twips, its blocks lay out against (the narrowest
 * column). Nothing for one column, so a document without columns writes the bytes it always
 * did. Widths that do not fit the page actually written (a template's, which validation
 * never saw) are scaled down to fit it. Mirrors PHP `columnsXml()`.
 */
function columnsXml(columns: unknown, width: number): [string, number] {
  const count = columnCount(columns);
  if (!isPlainObject(columns) || count === 1) return ["", width];
  const c = columns as Any;
  const tw = (pt: number): number => Math.max(0, Math.round(pt * 20));
  const sep = c.separator === true ? ` w:sep="1"` : "";
  const open = `<w:cols w:num="${count}"${sep} w:space="${tw(isNum(c.space) ? c.space : Schema.COLUMN_SPACE_DEFAULT)}"`;
  if (!Array.isArray(c.widths) || c.widths.length !== count) return [`${open}/>`, columnTextTwips(c, width)];
  const g = columnGeometry(c, width / 20);
  let widths = g.widths.map(tw);
  let gaps = g.spaces.map(tw);
  const total = [...widths, ...gaps].reduce((a, b) => a + b, 0);
  if (total > width && total > 0) {
    const f = width / total;
    widths = widths.map((w) => Math.max(1, Math.floor(w * f)));
    gaps = gaps.map((w) => Math.floor(w * f));
  }
  const cols = widths.map((w, i) => `<w:col w:w="${w}"${gaps[i] !== undefined ? ` w:space="${gaps[i]}"` : ""}/>`).join("");
  return [`${open} w:equalWidth="0">${cols}</w:cols>`, Math.max(1, Math.min(...widths))];
}

/** A toc block's levels: its own when valid, else the default. */
function tocLevelsOf(block: Any): number {
  const { levels } = block;
  return Number.isInteger(levels) && levels >= 1 && levels <= Schema.MAX_HEADING_LEVEL ? levels : Schema.TOC_LEVELS_DEFAULT;
}

/** An object's entries under the given keys. */
function pick(value: unknown, keys: readonly string[]): Record<string, unknown> {
  return isPlainObject(value) ? Object.fromEntries(Object.entries(value).filter(([key]) => keys.includes(key))) : {};
}

/** Runs as the plain text a toc entry shows for a heading. A footnote mark is nothing. */
function plainRunText(runs: unknown): string {
  const text = (Array.isArray(runs) ? runs : [])
    .filter((run: Any) => isPlainObject(run) && !Revisions.isGone(run) && !isFootnoteRun(run as Run) && typeof run.text === "string")
    .map((run: Any) => run.text as string);
  return text.join("").replace(/\r\n|[\n\t]/g, " ");
}

interface Slot {
  cell: Any;
  span: number;
  vMerge: "restart" | "continue" | null;
  shading: unknown;
}

/**
 * Lay a table's authored rows onto a grid, resolving both merge directions.
 *
 * The author writes cells HTML-style: a `rowSpan` cell appears ONCE, and the
 * rows it covers list only their own remaining cells. OOXML has no such
 * shorthand — every row must carry a cell for every grid column, and a row that
 * is short is a malformed table Word repairs by shifting everything left. So
 * the covered rows get a synthesised `w:vMerge` continuation here.
 */
export function layoutRows(rows: Any[]): { laid: Slot[][]; colCount: number } {
  const pending = new Map<number, { rows: number; span: number; shading: unknown }>();
  const laid: Slot[][] = [];
  let colCount = 1;

  for (const row of rows) {
    const authored: Any[] = Array.isArray(row?.cells) ? row.cells.filter((c: Any) => c && typeof c === "object") : [];
    const line: Slot[] = [];
    let col = 0;
    let next = 0;

    for (;;) {
      const held = pending.get(col);
      if (held && held.rows > 0) {
        // A continuation carries the origin's shading and nothing else:
        // without the fill the merged block renders striped, and with the
        // origin's borders it would draw a rule straight through its own
        // middle.
        line.push({ cell: { blocks: [] }, span: held.span, vMerge: "continue", shading: held.shading });
        held.rows--;
        col += held.span;
        continue;
      }

      if (next < authored.length) {
        const cell = authored[next++];
        const span = Math.max(1, Math.min(Schema.MAX_COL_SPAN, Math.trunc(Number(cell.colSpan) || 1)));
        const rowSpan = Math.max(1, Math.trunc(Number(cell.rowSpan) || 1));
        line.push({ cell, span, vMerge: rowSpan > 1 ? "restart" : null, shading: cell.shading ?? null });
        if (rowSpan > 1) pending.set(col, { rows: rowSpan - 1, span, shading: cell.shading ?? null });
        col += span;
        continue;
      }

      // Nothing authored left — but a merge started further right still owes
      // this row a continuation.
      let ahead: number | null = null;
      for (const [at, held2] of pending) {
        if (at > col && held2.rows > 0 && (ahead === null || at < ahead)) ahead = at;
      }
      if (ahead === null) break;
      col = ahead;
    }

    colCount = Math.max(colCount, col);
    laid.push(line);
  }

  return { laid, colCount };
}

/** Header cells bold their runs, except one that says `bold: false` — the shape PHP and Python have always used. */
function boldRuns(blocks: Any[]): Any[] {
  return blocks.map((block: Any) =>
    block && (block.type === "paragraph" || block.type === "heading")
      ? { ...block, runs: (block.runs ?? []).map((r: Any) => (r && typeof r === "object" && r.bold !== false ? { ...r, bold: true } : r)) }
      : block,
  );
}

/**
 * Split a width into `count` columns by relative weight, giving any rounding
 * remainder to the LAST column so the grid sums to the content width exactly.
 * Three engines rounding independently is how one language ends up with a
 * table a twip narrower than the other two.
 */
export function splitColumns(total: number, count: number, weights?: number[] | null): number[] {
  if (count < 1) return [];
  let w = weights && weights.length === count ? weights : new Array<number>(count).fill(1);
  let sum = w.reduce((a, b) => a + b, 0);
  if (!(sum > 0)) {
    w = new Array<number>(count).fill(1);
    sum = count;
  }

  const out: number[] = [];
  let used = 0;
  for (let i = 0; i < count - 1; i++) {
    const width = Math.round(total * (w[i]! / sum));
    out.push(width);
    used += width;
  }
  out.push(total - used);
  return out;
}

export class DocxWriter {
  private rels: Rel[] = [];
  /** Each external link target of the part being written => its one relationship. */
  private hyperlinkIds = new ByText<string>();
  /** Each distinct picture once, however many drawings show it; how many pictures were drawn; and each one's file, by its `src` and by its bytes. */
  private media: MediaFile[] = [];
  private pictures = 0;
  private mediaOf = new ByText<MediaFile>();
  private drawingId = 0;
  private drawingIdOffset = 0;
  /** Chart parts queued for the archive, in chart order (chart N is index N-1). */
  private charts: { xml: string; rels: string; workbook: [string, string][] }[] = [];
  /** Twips between the page margins; set from `page` before any block renders. */
  private contentWidth = 9360;

  /**
   * The document's own running headers and footers, as finished parts, in
   * write order: `name` is `{kind}{n}`, numbered by SLOT -- 1 the default
   * (`page.header`), 2 the first page (`page.firstHeader`), 3 even pages
   * (`page.evenHeader`) -- written as `word/{name}.xml` with relationship id
   * `rId{Kind}{n}`. Empty when none were asked for, and then nothing about the
   * package changes. Mirrors PHP `DocxWriter::$bands` (0.16.0).
   */
  private bands: { name: string; kind: BandKind; xml: string }[] = [];

  /** The cached result a SECTION field gets: the number of the stretch the part is written for. */
  private fieldSection = "1";

  /** Where a band was set and the text width it was drawn at => its part: one part per width, not per stretch. */
  private bandPartAt = new Map<string, string>();
  /** Whether a band holds a `{section}` token, by the band: sections that inherit one share the object. */
  private numbered = new WeakMap<object, boolean>();

  /** The empty part a kind's later stretches share. */
  private blankPart: Partial<Record<BandKind, string>> = {};

  /** The next part number for a later stretch. */
  private nextPart: Record<BandKind, number> = { header: LATER_PART_NUMBER, footer: LATER_PART_NUMBER };

  /** `w:evenAndOddHeaders` (settings): the document has an even-page band of its own. */
  private evenAndOdd = false;

  /** The page colour (RRGGBB), which Word shows only with `w:displayBackgroundShape` in settings. */
  private background: string | null = null;

  /** The cached result an AUTHOR field gets: `meta.author`, or "". */
  private fieldAuthor = "";

  /** The cached result a TITLE field gets: the document `title`, or "". */
  private fieldTitle = "";

  /**
   * The document's footnotes: `w:footnote` content (without the wrapper),
   * numbered 1, 2, 3 in document order as their runs render (footnote N is
   * index N-1). The separator (-1) and continuation separator (0) Word requires
   * are written around them. Empty without a footnote, and then nothing about
   * the package changes.
   */
  private footnotes: string[] = [];

  /** The document's review comments: their parts, and the markers round what they are about. */
  private comments = new CommentsPart({});

  /** Tracked changes: every `w:id` is numbered from 1 in the order written, whatever the model's ids are. */
  private revisionId = 0;
  private moveRanges = new MoveRanges({});

  /**
   * word/footnotes.xml's OWN relationships (its links and images), written as
   * `word/_rels/footnotes.xml.rels`, with the hyperlink ids they dedupe on.
   */
  private footnoteRels: Rel[] = [];
  private footnoteHyperlinkIds = new ByText<string>();

  /** True while a footnote's blocks render: a footnote run inside one renders as nothing. */
  private inFootnote = false;

  /**
   * True while a `{blocks}` band renders (PHP 0.14.0, last-word#6): field tokens in
   * run text are live fields, a footnote run is nothing, and a chart or page break
   * is skipped (validation refuses both there).
   */
  private inBand = false;

  /** True while a text box's blocks render: no bookmark, footnote or shape inside one. */
  private inTextBox = false;

  /** Shapes written so far: a shape's number, and its stacking order when it floats. */
  private shapeCount = 0;

  /** A `{blocks}` band's OWN relationships, part name => rels, written as `word/_rels/{name}.xml.rels`. */
  private bandRels = new Map<string, Rel[]>();

  /** The last `w:bookmarkStart` id written. */
  private bookmarkId = 0;

  /** The document's bookmarks by folded name: Word resolves an anchor ignoring case, LibreOffice does not. */
  private bookmarkNames = new Map<string, string>();

  /** Each toc's levels, in order, and the deepest: the headings a `_Toc` bookmark is written for. */
  private tocBlocks: number[] = [];
  private tocLevels = 0;
  private tocHeadings: { level: number; text: string; name: string }[] = [];

  /** The kinds the first stretch takes from the template's section: their parts and media are carried. */
  private templateKinds: BandKind[] = [];

  /** The next relationship id of the part being written. Every one in its list is numbered, from 1: the bands' own (rIdHeader1 / rIdFooter1) are named, and kept apart. */
  private nextRelId(): string {
    return `rId${this.rels.length + 1}`;
  }

  /**
   * One paragraph: left, TAB, centre, TAB, right, against a centre tab stop at
   * half the content width and a right one at its edge.
   */
  private bandXml(kind: BandKind, spec: Band): string {
    const rPr = `<w:rPr><w:color w:val="${spec.color}"/><w:sz w:val="${halfPoints(spec.size)}"/></w:rPr>`;
    const tag = kind === "header" ? "w:hdr" : "w:ftr";
    return (
      Xml.declaration() +
      `<${tag} xmlns:w="${NS_W}" xmlns:r="${NS_R}">` +
      `<w:p><w:pPr><w:tabs>` +
      `<w:tab w:val="center" w:pos="${Math.trunc(this.contentWidth / 2)}"/>` +
      `<w:tab w:val="right" w:pos="${this.contentWidth}"/>` +
      `</w:tabs><w:spacing w:before="0" w:after="0"/></w:pPr>` +
      this.bandRuns(spec.left, rPr) +
      `<w:r>${rPr}<w:tab/></w:r>` +
      this.bandRuns(spec.center, rPr) +
      `<w:r>${rPr}<w:tab/></w:r>` +
      this.bandRuns(spec.right, rPr) +
      `</w:p>` +
      `</${tag}>`
    );
  }

  /**
   * Text with its field tokens (`Schema.FIELD_TOKEN`) as live fields: `{page}`
   * PAGE, `{pages}` NUMPAGES, `{date:yyyy-MM-dd}` DATE with its picture, and the
   * rest. Anything else is literal text. COMPLEX fields, so every piece carries
   * the band's formatting (see PHP `DocxWriter::bandRuns()`).
   */
  private bandRuns(text: string, rPr: string): string {
    let out = "";
    for (const piece of Schema.splitFieldTokens(text)) {
      out +=
        typeof piece === "string"
          ? `<w:r>${rPr}<w:t xml:space="preserve">${Xml.text(piece)}</w:t></w:r>`
          : this.fieldRuns(piece.name, piece.instruction, `<w:r>${rPr}`);
    }
    return out;
  }

  /**
   * One field token as a complex field, every piece opened with `open` (`<w:r>`
   * and the run's properties): begin, the instruction between single spaces
   * (` DATE \@ "yyyy-MM-dd" `), separate, the cached result, end.
   *
   * The cached result is the value when the writer knows it and nothing when
   * it does not -- never a guess, and never the clock, which would make the same
   * document write different bytes: `1` for PAGE, NUMPAGES and SECTIONPAGES, the
   * section's number for SECTION; the author and the title for AUTHOR and TITLE (empty without
   * one); and no result run at all for DATE, TIME and FILENAME. Mirrors PHP
   * `DocxWriter::fieldRuns()`. A body field run passes its own text as `cached`, and that
   * is written instead.
   */
  private fieldRuns(name: string, instruction: string, open: string, cached: string | null = null): string {
    const result =
      cached !== null
        ? cached
        : name === "page" || name === "pages" || name === "sectionpages"
        ? "1"
        : name === "section"
          ? this.fieldSection
          : name === "author"
          ? this.fieldAuthor
          : name === "title"
            ? this.fieldTitle
            : "";
    const preserve = result !== phpTrim(result) ? ` xml:space="preserve"` : "";
    return (
      `${open}<w:fldChar w:fldCharType="begin"/></w:r>` +
      `${open}<w:instrText xml:space="preserve"> ${Xml.text(instruction)} </w:instrText></w:r>` +
      `${open}<w:fldChar w:fldCharType="separate"/></w:r>` +
      (result !== "" ? `${open}<w:t${preserve}>${Xml.text(result)}</w:t></w:r>` : "") +
      `${open}<w:fldChar w:fldCharType="end"/></w:r>`
    );
  }

  /**
   * An empty header or footer part: a first or even page with no band, when the
   * document's own default band would otherwise show there. Byte-identical to
   * PHP's `blankBandXml()` (no `r` namespace: it has nothing to reference).
   */
  private static blankBandXml(kind: BandKind): string {
    const tag = kind === "header" ? "w:hdr" : "w:ftr";
    return Xml.declaration() + `<${tag} xmlns:w="${NS_W}"><w:p/></${tag}>`;
  }

  /**
   * A `{blocks}` header or footer (PHP 0.14.0, last-word#6), through the body's own
   * block renderer, as a complete part. Mirrors PHP `DocxWriter::blocksBandXml()`.
   *
   * Rendered with the part's OWN relationships swapped in, so an image or a link
   * registers in `word/_rels/{name}.xml.rels` and its rId is scoped to this part.
   * Media share the document's counter and so its `image{n}` names, and drawing ids
   * share the document's: nothing in the package repeats a media name or a
   * `wp:docPr` id. Wrapped in a content control tagged `lastword:band`, so a blocks
   * band reads back as blocks even when it is one plain paragraph.
   */
  private blocksBandXml(name: string, kind: BandKind, blocks: Block[]): string {
    const [rels, hyperlinkIds] = [this.rels, this.hyperlinkIds];
    [this.rels, this.hyperlinkIds] = [[], new ByText()];
    this.inBand = true;
    let content: string;
    try {
      content = this.renderBlocks(blocks, {});
    } finally {
      this.bandRels.set(name, this.rels);
      this.inBand = false;
      [this.rels, this.hyperlinkIds] = [rels, hyperlinkIds];
    }
    // A block container must end in a paragraph, as a table cell must.
    if (!content.endsWith("</w:p>") && !content.endsWith("<w:p/>")) content += "<w:p/>";
    const tag = kind === "header" ? "w:hdr" : "w:ftr";
    return (
      Xml.declaration() +
      `<${tag} xmlns:w="${NS_W}" xmlns:r="${NS_R}" xmlns:wp="${NS_WP}" xmlns:a="${NS_A}" xmlns:pic="${NS_PIC}">` +
      `<w:sdt><w:sdtPr><w:tag w:val="${SDT_TAG_BAND}"/></w:sdtPr><w:sdtContent>` +
      content +
      `</w:sdtContent></w:sdt>` +
      `</${tag}>`
    );
  }

  /**
   * word/document.xml: every stretch's body first, then the bands, so media, drawing and
   * footnote numbers run body first, then each section's `w:sectPr` around the bodies.
   * Mirrors PHP `buildDocumentXml()`.
   */
  private documentXml(doc: Doc): string {
    const section = this.template?.section() ?? null;
    const stretches = Schema.stretches(doc);
    // Table grids are laid out against the section's content width, so it has
    // to be known before any block renders. Carrying 9360 as a literal silently
    // gives a document with narrowed margins a table that does not match its page.
    const geometry = stretches.map((stretch) => pageGeometry(stretch.doc.page, section?.page ?? null));
    const columns = stretches.map((stretch, k) => {
      const page = geometry[k]!;
      return columnsXml((stretch.doc.page as Any)?.columns, page.w - page.left - page.right);
    });
    const bodies = stretches.map((stretch, k) => {
      // In columns, a block is laid out against the narrowest column it may land in.
      this.contentWidth = columns[k]![1];
      return this.renderBlocks(stretch.blocks as Block[], {});
    }).map((xml) => (this.tocBlocks.length === 0 ? xml : xml.replace(/<lastword:toc n="(\d+)"\/>/g, (_, n: string) => this.tocXml(this.tocBlocks[Number(n)]!))));

    this.bands = [];
    this.templateKinds = [];
    this.bandPartAt = new Map();
    this.blankPart = {};
    this.nextPart = { header: LATER_PART_NUMBER, footer: LATER_PART_NUMBER };
    // Every stretch's own parts before any w:sectPr: a later stretch's even band turns
    // even-and-odd on for the whole document.
    const bands = stretches.map((stretch, k) => {
      const page = geometry[k]!;
      this.contentWidth = page.w - page.left - page.right;
      this.fieldSection = String(k + 1);
      const own = this.stretchBands(stretch, k, section);
      if (k === 0) this.templateKinds = own.kinds;
      return own;
    });

    // On when the document has a first (even) band of its own, or a carried template part
    // needs it. A section has its own w:titlePg; even-and-odd is the document's.
    const carries = (k: number, type: BandType): boolean =>
      bands[k]!.kinds.some((kind) => section!.references(kind).some((r) => r.type === type));
    const has = (k: number, type: BandType): boolean => bands[k]!.own.header[type] !== undefined || bands[k]!.own.footer[type] !== undefined;
    const titlePg = bands.map((_, k) => (k === 0 && section?.titlePg === true && carries(k, "first")) || has(k, "first"));
    this.evenAndOdd = bands.some((_, k) => (section?.evenAndOdd === true && carries(k, "even")) || has(k, "even"));

    const seen: Record<BandKind, Set<BandType>> = { header: new Set(), footer: new Set() };
    const last = stretches.length - 1;
    let body = "";
    stretches.forEach((stretch, k) => {
      const page = geometry[k]!;
      const references = this.sectionReferences(k, bands[k]!, titlePg[k]!, seen, section);
      const continuous = k > 0 && (stretch.doc.page as Any)?.start === "continuous";
      const sectPr = this.sectPr(page, references + (continuous ? `<w:type w:val="continuous"/>` : ""), titlePg[k]!, pageBordersXml(stretch.doc, page) + columns[k]![0]);
      if (k < last) {
        body += `${bodies[k]}<w:p><w:pPr>${SECTION_PARAGRAPH}${sectPr}</w:pPr></w:p>`;
      } else {
        // A last section with nothing in it still needs a paragraph to be a page.
        body += (k > 0 && bodies[k] === "" ? "<w:p/>" : bodies[k]) + sectPr;
      }
    });

    this.background = hex(isPlainObject(doc.page) ? (doc.page as Any).background : null);
    return (
      Xml.declaration() +
      `<w:document xmlns:w="${NS_W}" xmlns:r="${NS_R}" xmlns:wp="${NS_WP}" xmlns:a="${NS_A}" xmlns:pic="${NS_PIC}">` +
      (this.background !== null ? `<w:background w:color="${this.background}"/>` : "") +
      `<w:body>${body}</w:body></w:document>`
    );
  }

  /**
   * One stretch's own parts, kind -> reference type -> rId, in slot order, header before
   * footer, and the kinds it takes from the template's section. An empty first or even
   * band (`{"blocks": []}`, or a band with no text) blanks that page when the kind has a
   * default band, and is nothing otherwise.
   *
   * Precedence (last-word#5): a kind the document gives a band of its own is the
   * document's, ALL of it. A kind it leaves unset is the template's, when asked for.
   * Under templateFirstPageOnly the template's part gives way only to a `firstHeader` of
   * the document's own. A later stretch keeps the template's kind only while nothing has
   * named that band, even an empty one. Mirrors PHP `stretchBands()`.
   */
  private stretchBands(stretch: Stretch, k: number, section: TemplateSection | null): { own: Record<BandKind, Slots>; kinds: BandKind[] } {
    const pageSpec: Any = isPlainObject(stretch.doc.page) ? stretch.doc.page : {};
    const own: Record<BandKind, Slots> = { header: {}, footer: {} };
    const kinds: BandKind[] = [];
    for (const kind of ["header", "footer"] as const) {
      for (const [type, n] of BAND_SLOTS) {
        const key = type === "default" ? kind : `${type}${capitalise(kind)}`;
        const name = this.bandPart(k, kind, n, type, pageSpec[key], stretch.origins[key] ?? key, own[kind].default !== undefined);
        if (name !== null) own[kind][type] = `rId${capitalise(name)}`;
      }
      if (section === null || !section.has(kind)) continue;
      const none = Object.keys(own[kind]).length === 0;
      if (k === 0) {
        if (section.firstPageOnly ? own[kind].first === undefined : none) kinds.push(kind);
      } else if (!section.firstPageOnly && this.templateKinds.includes(kind) && none && (pageSpec[kind] ?? null) === null) {
        kinds.push(kind);
      }
    }
    return { own, kinds };
  }

  /**
   * The part a stretch's band slot is written to, or null when it asks for nothing. The
   * first stretch's are numbered by slot, as a document of one stretch has always had
   * them. A later stretch shares a part only with a stretch whose band was set in the
   * same place and whose text is the same width, because the part holds tab stops at that
   * width. A band with a `{section}` token shares with nothing: its cached result is its
   * number. Mirrors PHP `bandPart()`.
   */
  private bandPart(k: number, kind: BandKind, n: number, type: BandType, raw: unknown, origin: string, hasDefault: boolean): string | null {
    const at = `${origin}|${this.contentWidth}${this.showsSection(raw) ? `|${k}` : ""}`;
    if (k > 0) {
      const known = this.bandPartAt.get(at);
      if (known !== undefined) return known;
    }
    const name = `${kind}${k === 0 ? n : this.nextPart[kind]}`;
    const rawBlocks = isPlainObject(raw) && Object.prototype.hasOwnProperty.call(raw, "blocks") ? (raw as Any).blocks : undefined;
    let xml: string | null;
    if (rawBlocks !== undefined) {
      // The blocks form (last-word#6); asking for nothing, never the one-line form.
      xml = Array.isArray(rawBlocks) && rawBlocks.length > 0 ? this.blocksBandXml(name, kind, rawBlocks as Block[]) : null;
    } else {
      const spec = band(raw);
      xml = spec !== null ? this.bandXml(kind, spec) : null;
    }
    if (xml === null) {
      if (type === "default" || !(isPlainObject(raw) || Array.isArray(raw)) || !hasDefault) return null;
      if (k > 0) return this.blankPartFor(kind);
      xml = DocxWriter.blankBandXml(kind);
    }
    if (k > 0) this.nextPart[kind]++;
    this.bands.push({ name, kind, xml });
    this.bandPartAt.set(at, name);
    return name;
  }

  /** Whether any text in a band has the `{section}` token. */
  private showsSection(band: unknown): boolean {
    if (typeof band !== "object" || band === null) return false;
    let shows = this.numbered.get(band);
    if (shows === undefined) this.numbered.set(band, (shows = mentions(band, "{section}")));
    return shows;
  }

  /** The part a later stretch points at when it shows no band of this kind. */
  private blankPartFor(kind: BandKind): string {
    let name = this.blankPart[kind];
    if (name === undefined) {
      name = `${kind}${this.nextPart[kind]++}`;
      this.bands.push({ name, kind, xml: DocxWriter.blankBandXml(kind) });
      this.blankPart[kind] = name;
    }
    return name;
  }

  /**
   * One w:sectPr's references. With a switch on, a kind with no part for those pages
   * references its default there, so a footer is never lost from page one by adding a
   * first-page header. A template's own kind keeps its own references, in its own order,
   * and is filled only when the switch is not the template's. In a later section Word
   * inherits any reference it leaves out from the section before, so a band that stretch
   * does not show has to be blanked out loud. Mirrors PHP `sectionReferences()`.
   */
  private sectionReferences(
    k: number,
    bands: { own: Record<BandKind, Slots>; kinds: BandKind[] },
    titlePg: boolean,
    seen: Record<BandKind, Set<BandType>>,
    section: TemplateSection | null,
  ): string {
    const active: Record<BandType, boolean> = { default: true, first: titlePg, even: this.evenAndOdd };
    let references = "";
    for (const kind of ["header", "footer"] as const) {
      const write = (type: BandType, rId: string): void => {
        references += `<w:${kind}Reference w:type="${type}" r:id="${rId}"/>`;
      };
      const blank = (slots: Slots): BandType[] => {
        const types = BAND_SLOTS.map(([type]) => type).filter((t) => k > 0 && active[t] && slots[t] === undefined && seen[kind].has(t));
        for (const type of types) slots[type] = `rId${capitalise(this.blankPartFor(kind))}`;
        return types;
      };
      const theirs = section !== null && bands.kinds.includes(kind) ? section.references(kind) : [];
      const slots: Slots = {};
      if (theirs.length > 0 && !section!.firstPageOnly) {
        for (const { type, rId } of theirs) {
          if (k > 0 && type === "first") continue; // never inherited, a template's included
          write(type, rId);
          slots[type] = rId;
        }
        for (const [type, set] of [["first", k === 0 && section!.titlePg], ["even", section!.evenAndOdd]] as const) {
          if (active[type] && !set && slots[type] === undefined && slots.default !== undefined) {
            slots[type] = slots.default;
            write(type, slots.default);
          }
        }
        for (const type of blank(slots)) write(type, slots[type]!);
      } else {
        Object.assign(slots, bands.own[kind]);
        for (const { type, rId } of theirs) slots[type] ??= rId;
        if (titlePg && slots.first === undefined && slots.default !== undefined) slots.first = slots.default;
        if (this.evenAndOdd && slots.even === undefined && slots.default !== undefined) slots.even = slots.default;
        blank(slots);
        for (const [type] of BAND_SLOTS) if (slots[type] !== undefined) write(type, slots[type]!);
      }
      for (const type of Object.keys(slots) as BandType[]) seen[kind].add(type);
    }
    return references;
  }

  /** settings.xml is written only when something needs it: even/odd headers, or footnotes. */
  private hasSettings(): boolean {
    return this.background !== null || this.evenAndOdd || this.footnotes.length > 0 || this.tocBlocks.length > 0;
  }

  /**
   * @param template a house template whose styles + theme this document renders
   *   onto (last-word#3). Undefined is the built-in look, byte-for-byte as before.
   */
  constructor(private readonly template?: DocxTemplate) {}

  /** Every size and space the document is written with, what of those its `styles` say, and its default size in half-points. */
  private look: Record<StyleKey, StyleValues> = Styles.effective({}) as Record<StyleKey, StyleValues>;
  private given: Partial<Record<StyleKey, StyleValues>> = {};
  private defaultHalfPoints = 0;

  toBytes(doc: Doc): Uint8Array {
    this.rels = [
      { id: "rId1", type: REL_STYLES, target: "styles.xml", external: false },
      { id: "rId2", type: REL_NUMBERING, target: "numbering.xml", external: false },
    ];
    if (this.template?.hasTheme() === true) {
      // The theme travels WITH the styles. A style naming a theme colour or font
      // ("accent1", "majorHAnsi") resolves against whatever theme is in the
      // package, so styles without their theme give the template's structure in
      // the default's colours.
      this.rels.push({ id: "rId3", type: REL_THEME, target: "theme/theme1.xml", external: false });
    }
    this.hyperlinkIds = new ByText();
    this.media = [];
    this.pictures = 0;
    this.mediaOf = new ByText();
    // Drawing ids are unique across the package, the template's letterhead parts
    // included, so ours start above the largest it uses.
    this.drawingId = 0;
    this.drawingIdOffset = this.template?.section()?.maxDrawingId ?? 0;
    this.charts = [];
    this.footnotes = [];
    this.comments = new CommentsPart(doc);
    this.useStyles(doc);
    this.revisionId = 0;
    this.moveRanges = new MoveRanges(doc);
    this.footnoteRels = [];
    this.footnoteHyperlinkIds = new ByText();
    this.inFootnote = false;
    this.inBand = false;
    this.inTextBox = false;
    this.shapeCount = 0;
    this.bandRels = new Map();
    this.bookmarkId = 0;
    this.bookmarkNames = new Map();
    for (const { run, where } of allRuns(doc)) {
      if (where !== "body" || !Schema.isBookmarkName(run.bookmark) || this.bookmarkNames.has(foldCase(run.bookmark))) continue;
      this.bookmarkNames.set(foldCase(run.bookmark), run.bookmark);
    }
    this.tocBlocks = [];
    this.tocHeadings = [];
    this.tocLevels = Math.max(0, ...(doc.blocks as Any[]).filter((b) => b?.type === "toc").map(tocLevelsOf));

    // meta.author (PHP 0.16.0) is dc:creator, beside the title in the core
    // part; a document with neither writes no core part, as before. Both are
    // also what AUTHOR / TITLE fields in a band show until Word updates them.
    const meta = (doc as Any).meta;
    const author = isPlainObject(meta) && typeof (meta as Any).author === "string" && (meta as Any).author !== "" ? ((meta as Any).author as string) : null;
    const hasTitle = doc.title !== undefined;
    const hasCore = hasTitle || author !== null;
    this.fieldAuthor = author ?? "";
    this.fieldTitle = typeof doc.title === "string" ? doc.title : "";

    const documentXml = this.documentXml(doc);

    const files: ZipFile[] = [
      { name: "[Content_Types].xml", data: encode(this.contentTypesXml(hasCore)) },
      { name: "_rels/.rels", data: encode(this.packageRelsXml(hasCore)) },
    ];
    if (hasCore) {
      files.push({ name: "docProps/core.xml", data: encode(this.coreXml(hasTitle ? String(doc.title) : null, author)) });
    }
    files.push(
      { name: "word/document.xml", data: encode(documentXml) },
      { name: "word/styles.xml", data: encode(this.stylesXml(doc)) },
      { name: "word/numbering.xml", data: encode(this.numberingXml()) },
    );
    if (this.hasSettings()) {
      files.push({ name: "word/settings.xml", data: encode(this.settingsXml()) });
    }
    if (this.template?.hasTheme() === true) {
      files.push({ name: "word/theme/theme1.xml", data: encode(this.template.theme()!) });
    }
    for (const b of this.bands) {
      files.push({ name: `word/${b.name}.xml`, data: encode(b.xml) });
      const rels = this.bandRels.get(b.name) ?? [];
      if (rels.length > 0) {
        files.push({ name: `word/_rels/${b.name}.xml.rels`, data: encode(this.relsXml(rels)) });
      }
    }
    // The template's letterhead parts, byte for byte, each followed by its own
    // regenerated relationships (last-word#5).
    for (const [name, part] of this.templateParts()) {
      files.push({ name, data: part.xml });
      if (part.rels !== null) files.push({ name: `word/_rels/${name.slice("word/".length)}.rels`, data: encode(part.rels) });
    }
    if (this.footnotes.length > 0) {
      files.push({ name: "word/footnotes.xml", data: encode(this.footnotesXml()) });
      if (this.footnoteRels.length > 0) {
        files.push({ name: "word/_rels/footnotes.xml.rels", data: encode(this.relsXml(this.footnoteRels)) });
      }
    }
    if (this.comments.has()) files.push({ name: "word/comments.xml", data: encode(this.comments.commentsXml()) });
    if (this.comments.hasExtended()) files.push({ name: "word/commentsExtended.xml", data: encode(this.comments.extendedXml()) });
    files.push({ name: "word/_rels/document.xml.rels", data: encode(this.documentRelsXml()) });
    for (const m of this.media) {
      files.push({ name: `word/media/${m.name}`, data: m.bytes });
    }
    for (const [name, data] of this.templateMedia()) files.push({ name, data });
    this.charts.forEach((chart, i) => {
      const n = i + 1;
      files.push(
        { name: `word/charts/chart${n}.xml`, data: encode(chart.xml) },
        { name: `word/charts/_rels/chart${n}.xml.rels`, data: encode(chart.rels) },
        {
          name: `word/embeddings/Microsoft_Excel_Worksheet${n}.xlsx`,
          data: zipSync(chart.workbook.map(([name, xml]) => ({ name, data: encode(xml) }))),
        },
      );
    });
    return zipSync(files);
  }

  // ── Blocks ────────────────────────────────────────────────────────────────

  private renderBlocks(blocks: Block[], ctx: RenderCtx): string {
    let out = "";
    let prevWasTable = false;
    for (const block of blocks) {
      const type = (block as Any)?.type;
      // OOXML MERGES adjacent tables into one — pad with an empty paragraph.
      // Not cosmetic: without it a stat band followed by a callout becomes a
      // single two-row table in Word, with the first table's column grid
      // imposed on the second. PHP and Python have always done this; the port
      // did not, and its own reference document has adjacent tables.
      // Never reached by a valid document; its text is written rather than dropped.
      if (type === "shape" && (this.inBand || this.inFootnote || this.inTextBox)) {
        out += this.renderBlocks(Shapes.flatten((block as Any).blocks), ctx);
        prevWasTable = false;
        continue;
      }
      if (this.inBand && (Schema.BAND_REFUSED_TYPES as readonly string[]).includes(type)) {
        continue; // validation refuses these in a band; unvalidated, they are nothing
      }
      if (this.inFootnote && (Schema.FOOTNOTE_REFUSED_TYPES as readonly string[]).includes(type)) {
        continue; // validation refuses these in a footnote; unvalidated, they are nothing
      }
      if (type === "table" && prevWasTable) out += `<w:p/>`;
      out += this.renderBlock(block as Any, ctx);
      prevWasTable = type === "table";
    }
    return out;
  }

  private renderBlock(block: Any, ctx: RenderCtx): string {
    switch (block.type) {
      case "heading":
        // A heading is a paragraph and takes the same properties. Without
        // that, a section label that needed spacing or alignment had to be a
        // bold paragraph impersonating a heading — and so appeared in no
        // navigation pane and no table of contents.
        block = this.styledOver(block, `heading${clampLevel(block.level)}` as StyleKey);
        return this.paragraph(this.pPr(block, `Heading${clampLevel(block.level)}`), this.headingRuns(block));
      case "paragraph":
        block = this.styledOver(block, ctx.paragraphStyle === "Quote" ? "quote" : ctx.paragraphStyle === "FootnoteText" ? "footnote" : "paragraph");
        return this.paragraph(this.pPr(block, ctx.paragraphStyle ?? null), this.renderRuns(block.runs ?? []));
      case "list":
        return this.renderList(block.items ?? [], block.ordered === true, 0);
      case "table":
        return this.renderTable(block);
      case "code":
        return this.renderCode(block);
      case "quote":
        return this.renderQuote(block);
      case "image":
        return this.renderImage(block);
      case "chart":
        return this.renderChart(block);
      case "shape":
        return this.renderShape(block);
      case "pageBreak":
        return `<w:p><w:r><w:br w:type="page"/></w:r></w:p>`;
      case "columnBreak":
        return `<w:p><w:r><w:br w:type="column"/></w:r></w:p>`;
      case "toc":
        // Raw markup no escaped text can contain, replaced once every heading is known.
        return `<lastword:toc n="${this.tocBlocks.push(tocLevelsOf(block)) - 1}"/>`;
      case "hr":
        return (
          `<w:p><w:pPr><w:pBdr>` +
          `<w:bottom w:val="single" w:sz="6" w:space="1" w:color="auto"/>` +
          `</w:pBdr></w:pPr></w:p>`
        );
      default:
        return "";
    }
  }

  /**
   * A shape or text box, in its own paragraph: inline, or floating from that paragraph when
   * it has an anchor. A text box's blocks are laid out against the box's inner width.
   */
  private renderShape(block: Any): string {
    const n = ++this.shapeCount;
    let content: string | null = null;
    if (Array.isArray(block.blocks)) {
      const width = this.contentWidth;
      this.contentWidth = innerTwips(block);
      this.inTextBox = true;
      try {
        content = this.renderBlocks(block.blocks, {});
      } finally {
        this.inTextBox = false;
        this.contentWidth = width;
      }
      // The format needs a block here, and Word wants a paragraph last, as in a cell.
      if (!content.endsWith("</w:p>")) content += "<w:p/>";
    }
    return `<w:p><w:r>${shapeDrawing(block, content, this.drawingIdOffset + SHAPE_DOCPR_BASE + n, n)}</w:r></w:p>`;
  }

  /** A heading's runs, inside the `_Toc` bookmark a table of contents links to when one lists it. */
  private headingRuns(block: Any): string {
    const level = clampLevel(block.level);
    const runs = this.renderRuns(block.runs ?? []);
    const text = phpTrim(plainRunText(block.runs));
    if (level > this.tocLevels || text === "" || this.inBand || this.inFootnote || this.inTextBox) return runs;
    const name = `_Toc${this.tocHeadings.length + 1}`;
    this.tocHeadings.push({ level, text, name });
    return this.bookmarked(name, runs);
  }

  private bookmarked(name: string, xml: string): string {
    const id = ++this.bookmarkId;
    return `<w:bookmarkStart w:id="${id}" w:name="${Xml.attr(name)}"/>${xml}<w:bookmarkEnd w:id="${id}"/>`;
  }

  /**
   * A table of contents: one `TOC \o "1-n" \h \z \u` field, its instruction built from the
   * validated level alone. Its cached result is a link per listed heading, indented by level,
   * with no page numbers, because the writer does not paginate: `w:dirty` and the settings'
   * `w:updateFields` have Word rebuild it when the file opens. Mirrors PHP `tocXml()`.
   */
  private tocXml(levels: number): string {
    const begin =
      `<w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r>` +
      `<w:r><w:instrText xml:space="preserve"> TOC \\o "1-${levels}" \\h \\z \\u </w:instrText></w:r>` +
      `<w:r><w:fldChar w:fldCharType="separate"/></w:r>`;
    const end = `<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
    const entries = this.tocHeadings.filter((h) => h.level <= levels);
    if (entries.length === 0) return `<w:p>${begin}${end}</w:p>`;
    return entries
      .map((entry, i) => {
        const indent = (entry.level - 1) * 240;
        return (
          `<w:p><w:pPr><w:spacing w:after="60"/>${indent > 0 ? `<w:ind w:left="${indent}"/>` : ""}</w:pPr>${i === 0 ? begin : ""}` +
          `<w:hyperlink w:anchor="${entry.name}" w:history="1"><w:r><w:t xml:space="preserve">${Xml.text(entry.text)}</w:t></w:r></w:hyperlink>` +
          `${i === entries.length - 1 ? end : ""}</w:p>`
        );
      })
      .join("");
  }

  private paragraph(pPr: string, runs: string): string {
    return `<w:p>${pPr}${runs}</w:p>`;
  }

  /**
   * Paragraph properties, in CT_PPr order:
   * pStyle, keepNext, numPr, pBdr, shd, spacing, ind, contextualSpacing, jc, outlineLvl.
   */
  private pPr(block: Any, style: string | null, numPr: string | null = null): string {
    let inner = this.pPrInner(block, style, numPr);
    if (!this.inBand && isPlainObject(block?.revision)) {
      // The mark's insertion or deletion, then the properties it had before, its style unchanged.
      inner += this.markRevisionXml(block);
      const format = block.revision.format;
      if (isPlainObject(format)) {
        const old = this.pPrInner(pick(format.from, Revisions.PARAGRAPH_FORMAT_KEYS), style, numPr);
        inner += `<w:pPrChange${this.revisionAttrs(format)}>${old === "" ? "<w:pPr/>" : `<w:pPr>${old}</w:pPr>`}</w:pPrChange>`;
      }
    }
    return inner === "" ? "" : `<w:pPr>${inner}</w:pPr>`;
  }

  private pPrInner(block: Any, style: string | null, numPr: string | null): string {
    let inner = "";
    if (style) inner += `<w:pStyle w:val="${Xml.attr(style)}"/>`;
    if (block?.keepNext === true) inner += `<w:keepNext/>`;
    else if (block?.keepNext === false && style?.startsWith("Heading")) inner += `<w:keepNext w:val="0"/>`;
    if (numPr) inner += numPr;

    if (block?.borders && typeof block.borders === "object") {
      inner += bordersXml("pBdr", block.borders, BOX_EDGES);
    }
    inner += shadingXml(block?.shading);

    // before, after, line and lineRule all live on ONE w:spacing element;
    // emitting two would be invalid.
    let spacing = "";
    const before = twips(block?.spaceBefore);
    if (before !== null) spacing += ` w:before="${before}"`;
    const after = twips(block?.spaceAfter);
    if (after !== null) spacing += ` w:after="${after}"`;
    if (isNum(block?.lineHeight) && block.lineHeight > 0) {
      spacing += ` w:line="${whole(block.lineHeight * 240)}" w:lineRule="auto"`;
    }
    if (spacing !== "") inner += `<w:spacing${spacing}/>`;

    let ind = "";
    const left = twips(block?.indentLeft);
    if (left !== null) ind += ` w:left="${left}"`;
    const right = twips(block?.indentRight);
    if (right !== null) ind += ` w:right="${right}"`;
    if (ind !== "") inner += `<w:ind${ind}/>`;
    // A list item sits against the next one (its style's contextual spacing) until it says
    // how far apart they are.
    if (numPr && (before !== null || after !== null)) inner += `<w:contextualSpacing w:val="0"/>`;

    const align = block?.align;
    if (typeof align === "string" && align !== "left") {
      const jc = align === "justify" ? "both" : align === "center" || align === "right" ? align : null;
      if (jc) inner += `<w:jc w:val="${jc}"/>`;
    }

    return inner;
  }

  // ── Runs ──────────────────────────────────────────────────────────────────

  private renderRuns(runs: Run[]): string {
    const marked: Marked[] = this.inBand || this.inFootnote ? runs : this.comments.marks(runs);
    if (!this.inBand && marked.some((run) => isPlainObject(run?.revision))) return this.renderRevisedRuns(marked);
    return this.renderMarkedRuns(marked);
  }

  private renderMarkedRuns(runs: Marked[]): string {
    let out = "";
    for (const run of runs) {
      const raw = run?.[RAW];
      if (raw !== undefined) {
        out += raw;
        continue;
      }
      if (isFootnoteRun(run)) {
        // The mark only: a footnote run carries no text, so no link either.
        // Unvalidated text typed on the mark is written before it rather than
        // lost, which is what repair does.
        if (typeof run.text === "string" && run.text !== "") {
          const { footnote: _note, comments: _comments, ...plain } = run as Any;
          out += this.renderRuns([plain as Run]);
        }
        out += this.renderFootnoteRun(run);
        continue;
      }
      if (typeof run?.text !== "string") continue;
      out += this.withBookmark(run, this.withLink(run.link, this.renderRun(run)));
    }
    return out;
  }

  /** A hyperlink around markup: an anchor for an internal link, a relationship for any other. */
  private withLink(link: string | null | undefined, xml: string): string {
    if (!link) return xml;
    const target = link.startsWith("#") ? link.slice(1) : null;
    // An internal link is an anchor, with no relationship; validation has checked it exists.
    const to = Schema.isBookmarkName(target)
      ? `w:anchor="${Xml.attr(this.bookmarkNames.get(foldCase(target)) ?? target)}"`
      : `r:id="${this.hyperlinkRel(link)}"`;
    return `<w:hyperlink ${to} w:history="1">${xml}</w:hyperlink>`;
  }

  /** A bookmark spans its run, link and all; an empty run makes it a point. */
  private withBookmark(run: Run, xml: string): string {
    if (!Schema.isBookmarkName(run.bookmark) || this.inBand || this.inFootnote || this.inTextBox) return xml;
    return this.bookmarked(run.bookmark, xml);
  }

  // ── Tracked changes ───────────────────────────────────────────────────────

  /**
   * Runs, some carrying a revision, in the elements Word wraps them in: w:ins or w:moveTo
   * outermost, a w:del or w:moveFrom inside them (a deletion inside an insertion), a hyperlink
   * outside both. Runs sharing an id are one element; a move's, in each direction, sit inside
   * one range. A review comment's markers inside one revision stay inside it. Mirrors PHP
   * `renderRevisedRuns()`.
   */
  private renderRevisedRuns(runs: Marked[]): string {
    let xml = "";
    for (let i = 0; i < runs.length; ) {
      const run = runs[i]!;
      const { arrival, departure } = revisionParts(run);
      const outer = arrival ?? departure;
      if (outer === null || run[RAW] !== undefined) {
        // No revision element: only a formatting change, or none, which goes the ordinary way.
        xml += this.renderMarkedRuns([run]);
        i++;
        continue;
      }
      const end = revisionSpan(runs, i, continuesOuter(run));
      const group = runs.slice(i, end);
      i = end;
      const [kind, entry] = outer;
      const start = this.moveRangeStart(kind, entry);
      let body = `<w:${REVISION_TAGS[kind]}${this.revisionAttrs(entry)}>`;
      for (let k = 0; k < group.length; ) {
        const inner = arrival !== null && group[k]![RAW] === undefined ? revisionParts(group[k]!).departure : null;
        if (inner === null) {
          body += this.renderRevisedRun(group[k++]!, arrival === null);
          continue;
        }
        const stop = revisionSpan(group, k, continuesDeletion(group[k]!));
        body += `<w:${REVISION_TAGS[inner[0]]}${this.revisionAttrs(inner[1])}>`;
        while (k < stop) body += this.renderRevisedRun(group[k++]!, true);
        body += `</w:${REVISION_TAGS[inner[0]]}>`;
      }
      body += `</w:${REVISION_TAGS[kind]}>`;
      const real = group.filter((one) => one[RAW] === undefined).length;
      xml += start + this.withLink(isFootnoteRun(run) ? null : run.link, body) + this.moveRangeEnd(kind, entry, real);
    }
    return xml;
  }

  /** One run inside a revision's element: a comment's marker, a footnote mark, or the run with its bookmark. */
  private renderRevisedRun(run: Marked, deleted: boolean): string {
    if (run[RAW] !== undefined) return run[RAW];
    return isFootnoteRun(run) ? this.renderFootnoteRun(run) : this.withBookmark(run, this.renderRun(run, deleted));
  }

  /** ` w:id="N" w:author="..." w:date="..."`, the next id taken. No date unless the model has one. */
  private revisionAttrs(entry: Any): string {
    const date = typeof entry.date === "string" && entry.date !== "" ? ` w:date="${Xml.attr(entry.date)}"` : "";
    return ` w:id="${++this.revisionId}" w:author="${Xml.attr(String(entry.author ?? ""))}"${date}`;
  }

  private moveRangeStart(kind: string, entry: Any): string {
    const range = this.inFootnote ? null : this.moveRanges.get(kind, entry);
    if (range === null || range.seen > 0) return "";
    const attrs = this.revisionAttrs(entry);
    range.id = this.revisionId;
    return `<w:${kind}RangeStart${attrs} w:name="${Xml.attr(entry.name)}"/>`;
  }

  private moveRangeEnd(kind: string, entry: Any, runs: number): string {
    const range = this.inFootnote ? null : this.moveRanges.get(kind, entry);
    if (range === null) return "";
    range.seen += runs;
    return range.seen < range.total ? "" : `<w:${kind}RangeEnd w:id="${range.id}"/>`;
  }

  /** The paragraph mark's rPr when its insertion or deletion is tracked, else "". */
  private markRevisionXml(owner: Any): string {
    let mark = "";
    for (const [kind, tag] of [["insert", "ins"], ["delete", "del"]] as const) {
      if (isPlainObject(owner.revision[kind])) mark += `<w:${tag}${this.revisionAttrs(owner.revision[kind])}/>`;
    }
    return mark === "" ? "" : `<w:rPr>${mark}</w:rPr>`;
  }

  /** `deleted`: inside a w:del or w:moveFrom, where the text is w:delText. */
  private renderRun(run: Run, deleted = false): string {
    let rPr = DocxWriter.rPrInner(run);
    const format = !this.inBand && isPlainObject(run.revision) ? (run.revision as Any).format : undefined;
    if (isPlainObject(format)) {
      // The properties the run had before, last in its rPr. The link's own style is not part of the change.
      const old = DocxWriter.rPrInner({ ...pick(format.from, Revisions.RUN_FORMAT_KEYS), text: "", ...(run.link ? { link: run.link } : {}) });
      rPr += `<w:rPrChange${this.revisionAttrs(format)}>${old === "" ? "<w:rPr/>" : `<w:rPr>${old}</w:rPr>`}</w:rPrChange>`;
    }
    const pr = rPr === "" ? "" : `<w:rPr>${rPr}</w:rPr>`;
    if (deleted) return `<w:r>${pr}${DocxWriter.runBody(run.text, "delText")}</w:r>`;

    // A run's `field`: one allow-listed token as a live field, its text the cached result.
    if (Schema.isFieldToken(run.field)) {
      const token = Schema.splitFieldTokens(run.field)[0] as FieldToken;
      return this.fieldRuns(token.name, token.instruction, `<w:r>${pr}`, run.text !== "" ? run.text : null);
    }

    // In a `{blocks}` band (PHP 0.14.0, last-word#6) the field tokens are live
    // fields, as in a band's slots: complex fields, every piece in this run's
    // formatting. In the body they are literal text, as always.
    if (this.inBand && Schema.FIELD_TOKEN.test(run.text)) {
      let out = "";
      for (const piece of Schema.splitFieldTokens(run.text)) {
        out +=
          typeof piece === "string"
            ? `<w:r>${pr}${DocxWriter.runBody(piece)}</w:r>`
            : this.fieldRuns(piece.name, piece.instruction, `<w:r>${pr}`);
      }
      return out;
    }

    return `<w:r>${pr}${DocxWriter.runBody(run.text)}</w:r>`;
  }

  /** A run's rPr children, without the wrapper: "" for a plain run. */
  private static rPrInner(run: Run): string {
    const linked = Boolean(run.link);
    // rPr children in CT_RPr schema order — it is an xsd:sequence, so this is
    // the schema's order and not a preference:
    // rStyle, rFonts, b, i, smallCaps, strike, color, spacing, sz, szCs, u, shd
    let rPr = "";
    let font = typeof run.font === "string" && run.font !== "" ? run.font : null;
    if (run.code) {
      // `code` wins over an explicit font: it is the more specific request.
      rPr += `<w:rStyle w:val="InlineCode"/>`;
      font = "Consolas";
    } else if (linked) {
      rPr += `<w:rStyle w:val="Hyperlink"/>`;
    }
    if (font !== null) {
      // Three attributes, not one: with only w:ascii, Word picks its own face
      // for anything it classes as high-ANSI or complex-script and one run
      // renders in two fonts.
      const f = Xml.attr(font);
      rPr += `<w:rFonts w:ascii="${f}" w:hAnsi="${f}" w:cs="${f}"/>`;
    }
    // `false` is written out: the style of the paragraph or the run may turn it on (a
    // heading's bold, a quote's italic, a link's underline).
    if (run.bold) rPr += `<w:b/>`;
    else if (run.bold === false) rPr += `<w:b w:val="0"/>`;
    if (run.italic) rPr += `<w:i/>`;
    else if (run.italic === false) rPr += `<w:i w:val="0"/>`;
    if (run.smallCaps) rPr += `<w:smallCaps/>`;
    if (run.strike) rPr += `<w:strike/>`;
    const color = hex(run.color);
    if (color !== null) rPr += `<w:color w:val="${color}"/>`;
    // Tracking of zero is already the default, so it is absent rather than
    // w:val="0" — otherwise every untracked run would differ from the same run
    // written before this feature existed. Negative is legal, and is how a
    // large display size gets tightened.
    if (isNum(run.letterSpacing) && run.letterSpacing !== 0) {
      rPr += `<w:spacing w:val="${twips(run.letterSpacing)}"/>`;
    }
    const size = halfPoints(run.size);
    // szCs is not decoration: omit it and a complex-script run silently keeps
    // the default size.
    if (size !== null) rPr += `<w:sz w:val="${size}"/><w:szCs w:val="${size}"/>`;
    if (run.underline) rPr += `<w:u w:val="single"/>`;
    else if (run.underline === false) rPr += `<w:u w:val="none"/>`;
    // Exact-hex highlight via run shading — w:highlight only takes named
    // colors; the reader maps both back to `highlight`.
    rPr += shadingXml(run.highlight);
    return rPr;
  }

  /** Run text as w:t pieces, a newline as a soft line break (w:br). */
  private static runBody(text: string, tag = "t"): string {
    const parts = text.split("\n");
    let content = "";
    parts.forEach((part, i) => {
      if (i > 0) content += `<w:br/>`;
      if (part !== "") content += `<w:${tag} xml:space="preserve">${Xml.text(part)}</w:${tag}>`;
    });
    if (content === "") content = `<w:${tag} xml:space="preserve"></w:${tag}>`;
    return content;
  }

  // ── Footnotes ─────────────────────────────────────────────────────────────

  /**
   * A footnote run: its blocks rendered into the next footnote, and the
   * reference run that marks it in the text. Nothing inside another footnote,
   * and nothing for a footnote with no blocks to render (validation refuses
   * both, and a footnote in a header or footer, which Word cannot hold). Mirrors PHP
   * `renderFootnoteRun()`.
   *
   * The blocks render with the footnote part's OWN relationships swapped in,
   * so a link or image in a footnote registers in
   * `word/_rels/footnotes.xml.rels`. Media share the document's counter, so
   * names and drawing ids stay unique across the package.
   */
  private renderFootnoteRun(run: Any): string {
    const note = run.footnote;
    const blocks: Block[] = isPlainObject(note) && Array.isArray((note as Any).blocks) ? (note as Any).blocks : [];
    if (this.inBand || this.inFootnote || this.inTextBox || blocks.length === 0) return "";

    const [rels, hyperlinkIds] = [this.rels, this.hyperlinkIds];
    [this.rels, this.hyperlinkIds] = [this.footnoteRels, this.footnoteHyperlinkIds];
    this.inFootnote = true;
    let content: string;
    try {
      content = this.renderBlocks(blocks, { paragraphStyle: "FootnoteText" });
    } finally {
      [this.footnoteRels, this.footnoteHyperlinkIds] = [this.rels, this.hyperlinkIds];
      [this.rels, this.hyperlinkIds] = [rels, hyperlinkIds];
      this.inFootnote = false;
    }
    if (content === "") return "";

    // The mark opens the first paragraph, after its properties, followed by
    // the space Word puts between the number and the text. A footnote that
    // opens with a table or a quote gets a paragraph of its own for the mark,
    // and one that ends with a table a closing paragraph: a footnote is a
    // block container, and must end in a paragraph as a cell must.
    const mark = FOOTNOTE_MARK + `<w:r><w:t xml:space="preserve"> </w:t></w:r>`;
    if (content.startsWith("<w:p>")) {
      let at = "<w:p>".length;
      if (content.slice(at, at + "<w:pPr>".length) === "<w:pPr>") {
        at = endOfElement(content, at, "w:pPr");
      }
      content = content.slice(0, at) + mark + content.slice(at);
    } else {
      content = `<w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr>${FOOTNOTE_MARK}</w:p>` + content;
    }
    if (!content.endsWith("</w:p>")) {
      content += `<w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr></w:p>`;
    }

    this.footnotes.push(content);
    const id = this.footnotes.length;
    return `<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;
  }

  /**
   * word/footnotes.xml: the separator (-1) and continuation separator (0) Word
   * requires before any footnote of the document's own -- without them Word
   * reports the file as damaged -- then the document's, from 1.
   */
  private footnotesXml(): string {
    const separator = (type: string, id: number, tag: string): string =>
      `<w:footnote w:type="${type}" w:id="${id}">` +
      `<w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:${tag}/></w:r></w:p>` +
      `</w:footnote>`;

    let xml =
      Xml.declaration() +
      `<w:footnotes xmlns:w="${NS_W}" xmlns:r="${NS_R}" xmlns:wp="${NS_WP}" xmlns:a="${NS_A}" xmlns:pic="${NS_PIC}">` +
      separator("separator", -1, "separator") +
      separator("continuationSeparator", 0, "continuationSeparator");
    this.footnotes.forEach((content, i) => {
      xml += `<w:footnote w:id="${i + 1}">${content}</w:footnote>`;
    });
    return xml + `</w:footnotes>`;
  }

  /**
   * The settings part, written only when something needs it: in this engine,
   * even/odd headers or footnotes. CT_Settings is a sequence: evenAndOddHeaders
   * precedes footnotePr, which names the two separator footnotes, as Word itself
   * writes it.
   */
  private settingsXml(): string {
    return (
      Xml.declaration() +
      `<w:settings xmlns:w="${NS_W}">` +
      (this.background !== null ? `<w:displayBackgroundShape/>` : "") +
      (this.evenAndOdd ? `<w:evenAndOddHeaders/>` : "") +
      (this.tocBlocks.length > 0 ? `<w:updateFields w:val="true"/>` : "") +
      (this.footnotes.length > 0 ? `<w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>` : "") +
      `</w:settings>`
    );
  }

  private hyperlinkRel(url: string): string {
    const existing = this.hyperlinkIds.get(url);
    if (existing) return existing;
    const id = this.nextRelId();
    this.rels.push({ id, type: REL_HYPERLINK, target: url, external: true });
    this.hyperlinkIds.add(url, id);
    return id;
  }

  // ── Lists ─────────────────────────────────────────────────────────────────

  private renderList(items: ListItem[], ordered: boolean, depth: number): string {
    const numId = ordered ? NUM_ID_DECIMAL : NUM_ID_BULLET;
    const ilvl = Math.min(depth, MAX_ILVL);
    let out = "";
    for (const each of items) {
      const item = this.styledOver(each, "list");
      const numPr = `<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${numId}"/></w:numPr>`;
      out += this.paragraph(this.pPr(item, "ListParagraph", numPr), this.renderRuns(item.runs ?? []));
      if (item.children && item.children.length > 0) {
        out += this.renderList(item.children, ordered, depth + 1);
      }
    }
    return out;
  }

  // ── Tables ────────────────────────────────────────────────────────────────

  private renderTable(block: Any): string {
    const rows: Any[] = Array.isArray(block.rows) ? block.rows.filter((r: Any) => r && typeof r === "object") : [];
    if (rows.length === 0) return "";

    const { laid, colCount } = layoutRows(rows);

    // A table narrower than the text column narrows its grid too: emitting
    // w:tblW pct while leaving the grid at full width hands Word two
    // contradictory answers.
    let tableWidth = this.contentWidth;
    let tblW = `<w:tblW w:w="0" w:type="auto"/>`;
    if (isNum(block.width) && block.width > 0) {
      const pct = Math.min(100, block.width);
      tableWidth = Math.round(this.contentWidth * (pct / 100));
      tblW = `<w:tblW w:w="${Math.round(pct * 50)}" w:type="pct"/>`;
    }

    const weights =
      Array.isArray(block.widths) && block.widths.length === colCount
        ? block.widths.map((w: Any) => (isNum(w) ? w : 0))
        : null;
    const grid = splitColumns(tableWidth, colCount, weights);

    let tblPr = tblW;
    if (block.align === "center" || block.align === "right") tblPr += `<w:jc w:val="${block.align}"/>`;
    const borders =
      block.borders && typeof block.borders === "object"
        ? block.borders
        : Object.fromEntries(TABLE_EDGES.map((e) => [e, DEFAULT_BORDER]));
    tblPr += bordersXml("tblBorders", borders, TABLE_EDGES);
    // Without w:tblLayout fixed, Word re-fits columns to their content and the
    // requested proportions are advisory.
    if (weights !== null) tblPr += `<w:tblLayout w:type="fixed"/>`;
    tblPr += marginsXml(
      "tblCellMar",
      block.cellPadding && typeof block.cellPadding === "object" ? block.cellPadding : DEFAULT_CELL_MARGINS_PT,
    );

    let out = `<w:tbl><w:tblPr>${tblPr}</w:tblPr><w:tblGrid>`;
    for (const w of grid) out += `<w:gridCol w:w="${w}"/>`;
    out += `</w:tblGrid>`;

    laid.forEach((line, r) => {
      const header = rows[r]?.header === true;
      out += `<w:tr>`;
      if (header) out += `<w:trPr><w:tblHeader/></w:trPr>`;
      let col = 0;
      for (const slot of line) {
        let width = 0;
        for (let i = col; i < Math.min(col + slot.span, grid.length); i++) width += grid[i]!;
        col += slot.span;
        out += `<w:tc>${this.tcPr(slot, width, header)}</w:tc>`;
      }
      out += `</w:tr>`;
    });

    return out + `</w:tbl>`;
  }

  /**
   * Cell properties, in CT_TcPr order:
   * tcW, gridSpan, vMerge, tcBorders, shd, tcMar, vAlign — followed by the
   * cell's content, which every cell must end with a w:p of.
   */
  private tcPr(slot: Slot, width: number, header: boolean): string {
    const cell = slot.cell;
    const continuation = slot.vMerge === "continue";

    let tcPr = `<w:tcW w:w="${width}" w:type="dxa"/>`;
    if (slot.span > 1) tcPr += `<w:gridSpan w:val="${slot.span}"/>`;
    if (slot.vMerge === "restart") tcPr += `<w:vMerge w:val="restart"/>`;
    else if (continuation) tcPr += `<w:vMerge/>`;

    if (!continuation && cell.borders && typeof cell.borders === "object") {
      tcPr += bordersXml("tcBorders", cell.borders, BOX_EDGES);
    }

    let shading = slot.shading ?? null;
    if (shading === null && header && !continuation) shading = `#${HEADER_FILL}`;
    tcPr += shadingXml(shading);

    if (!continuation && cell.padding && typeof cell.padding === "object") {
      tcPr += marginsXml("tcMar", cell.padding);
    }
    if (!continuation && (cell.valign === "top" || cell.valign === "center" || cell.valign === "bottom")) {
      tcPr += `<w:vAlign w:val="${cell.valign}"/>`;
    }

    let inner = this.renderBlocks(
      header && !continuation ? boldRuns(cell.blocks ?? []) : (cell.blocks ?? []),
      {},
    );
    // A table cell must end with a paragraph.
    if (inner === "" || !inner.endsWith("</w:p>")) inner += `<w:p/>`;

    return `<w:tcPr>${tcPr}</w:tcPr>${inner}`;
  }

  // ── Code / quote (SDT-wrapped for lossless round-trip) ──────────────────

  private renderCode(block: Any): string {
    const language = typeof block.language === "string" && block.language !== "" ? block.language : null;
    const tag = language ? `${SDT_TAG_CODE}:${language}` : SDT_TAG_CODE;
    const lines = String(block.text ?? "").split("\n");
    // Onto a template with a code style of its own, `styles` are said here.
    const asked = this.overTemplate("codeBlock");
    const size = halfPoints(asked.size);
    const rPr = size !== null ? `<w:rPr><w:sz w:val="${size}"/><w:szCs w:val="${size}"/></w:rPr>` : "";
    const apart = (asked.spaceBefore ?? 0) > 0 || (asked.spaceAfter ?? 0) > 0;
    const pPr = `<w:pPr>${this.pPrInner(asked, "CodeBlock", null)}${apart ? `<w:contextualSpacing/>` : ""}</w:pPr>`;
    let body = "";
    for (const line of lines) {
      const runs =
        line === "" ? "" : `<w:r>${rPr}<w:t xml:space="preserve">${Xml.text(line)}</w:t></w:r>`;
      body += this.paragraph(pPr, runs);
    }
    return (
      `<w:sdt><w:sdtPr><w:alias w:val="Code"/><w:tag w:val="${Xml.attr(tag)}"/></w:sdtPr>` +
      `<w:sdtContent>${body}</w:sdtContent></w:sdt>`
    );
  }

  private renderQuote(block: Any): string {
    const body = this.renderBlocks(block.blocks ?? [], { paragraphStyle: "Quote" });
    return (
      `<w:sdt><w:sdtPr><w:alias w:val="Quote"/><w:tag w:val="${SDT_TAG_QUOTE}"/></w:sdtPr>` +
      `<w:sdtContent>${body === "" ? "<w:p/>" : body}</w:sdtContent></w:sdt>`
    );
  }

  // ── Images ────────────────────────────────────────────────────────────────

  private renderImage(block: Any): string {
    const file = this.mediaFile(String(block.src ?? ""));
    if (!file) {
      throw new Error("last-word: image `src` must be a base64 data URL (data:image/png;base64,… or data:image/jpeg;base64,…)");
    }

    this.pictures++;
    const rid = this.nextRelId();
    this.rels.push({ id: rid, type: REL_IMAGE, target: `media/${file.name}`, external: false });

    const { width, height } = placedSize(block, file.size);
    const cx = Math.max(1, whole(width * EMU_PER_PX));
    const cy = Math.max(1, whole(height * EMU_PER_PX));

    const n = ++this.drawingId;
    const id = this.drawingIdOffset + n;
    const alt = typeof block.alt === "string" ? block.alt : "";
    const descr = alt === "" ? "" : ` descr="${Xml.attr(alt)}"`;

    return (
      `<w:p><w:r><w:drawing>` +
      `<wp:inline distT="0" distB="0" distL="0" distR="0">` +
      `<wp:extent cx="${cx}" cy="${cy}"/>` +
      `<wp:effectExtent l="0" t="0" r="0" b="0"/>` +
      `<wp:docPr id="${id}" name="Picture ${n}"${descr}/>` +
      `<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
      `<a:graphic><a:graphicData uri="${NS_PIC}">` +
      `<pic:pic>` +
      `<pic:nvPicPr><pic:cNvPr id="${n}" name="Picture ${n}"${descr}/><pic:cNvPicPr/></pic:nvPicPr>` +
      `<pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
      `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
      `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
      `</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
    );
  }

  /** The media file a picture's `src` is stored as, numbered by the first drawing that shows it; null for a `src` that is no data URL. */
  private mediaFile(src: string): MediaFile | null {
    const known = this.mediaOf.get(src);
    if (known !== undefined) return known;
    const decoded = parseDataUrl(src);
    if (!decoded) return null;
    const ext = extForMime(decoded.mime);
    // The same bytes under another spelling of their data URL are the same picture.
    const key = `${ext}|${base64Encode(decoded.bytes)}`;
    let file = this.mediaOf.get(key);
    if (file === undefined) {
      file = { name: `image${this.pictures + 1}.${ext}`, bytes: decoded.bytes, ext, size: sniffImageSize(decoded.bytes) };
      this.media.push(file);
      this.mediaOf.add(key, file);
    }
    this.mediaOf.add(src, file);
    return file;
  }

  // ── Charts ────────────────────────────────────────────────────────────────

  /**
   * A native chart, inline, in its own paragraph. An option nothing can be drawn
   * from (validation stops those before here) degrades to its title as text.
   */
  private renderChart(block: Any): string {
    const spec = chartSpec(block.option);
    if (spec === null) {
      const label = chartTitle(isPlainObject(block.option) ? (block.option as Any).title : null);
      return `<w:p><w:r><w:t xml:space="preserve">${Xml.text("[chart" + (label !== "" ? `: ${label}` : "") + "]")}</w:t></w:r></w:p>`;
    }
    const numberFormat = typeof block.numberFormat === "string" && block.numberFormat !== "" ? block.numberFormat : null;

    const n = this.charts.length + 1;
    this.charts.push({ xml: chartXml(spec, numberFormat), rels: chartRelsXml(n), workbook: workbookParts(spec, numberFormat) });
    const rid = this.nextRelId();
    this.rels.push({ id: rid, type: REL_CHART, target: `charts/chart${n}.xml`, external: false });

    const [cx, cy] = this.chartExtents(block);
    const alt = typeof block.alt === "string" ? block.alt : "";
    const descr = alt === "" ? "" : ` descr="${Xml.attr(alt)}"`;

    return (
      `<w:p><w:r><w:drawing>` +
      `<wp:inline distT="0" distB="0" distL="0" distR="0">` +
      `<wp:extent cx="${cx}" cy="${cy}"/>` +
      `<wp:effectExtent l="0" t="0" r="0" b="0"/>` +
      `<wp:docPr id="${this.drawingIdOffset + CHART_DOCPR_BASE + n}" name="Chart ${n}"${descr}/>` +
      `<wp:cNvGraphicFramePr/>` +
      `<a:graphic><a:graphicData uri="${NS_C}">` +
      `<c:chart xmlns:c="${NS_C}" r:id="${rid}"/>` +
      `</a:graphicData></a:graphic>` +
      `</wp:inline>` +
      `</w:drawing></w:r></w:p>`
    );
  }

  /**
   * A chart's extents in EMU. Width: widthPx, else `width` percent of the text
   * column, else the whole column -- never wider than the column. Height:
   * heightPx (scaled with the width when the width was capped), else
   * DEFAULT_ASPECT of the width. Mirrors PHP `chartExtents()`.
   */
  private chartExtents(block: Any): [number, number] {
    const column = this.contentWidth * EMU_PER_TWIP;
    const num = (v: unknown): number | null => (typeof v === "number" && Number.isFinite(v) ? v : null);
    const widthPx = num(block.widthPx);
    const heightPx = num(block.heightPx);
    const percent = num(block.width);

    let cx = column;
    if (widthPx !== null && widthPx > 0) cx = Math.round(widthPx * EMU_PER_PX);
    else if (percent !== null && percent > 0) cx = Math.round((column * Math.min(100, percent)) / 100);
    let cy: number | null = heightPx !== null && heightPx > 0 ? Math.round(heightPx * EMU_PER_PX) : null;

    if (cx > column) {
      if (cy !== null) cy = Math.round((cy * column) / cx);
      cx = column;
    }
    cx = Math.max(1, cx);
    return [whole(cx), Math.max(1, whole(cy ?? cx * DEFAULT_ASPECT))];
  }

  // ── Parts ─────────────────────────────────────────────────────────────────

  /** The parts carried from the template's section, output path => part. A kind the document replaced is not included. */
  private templateParts(): [string, TemplatePart][] {
    const section = this.template?.section();
    return section ? this.templateKinds.flatMap((kind) => [...section.parts(kind)]) : [];
  }

  /** The media those parts reference, by number so the entry order is fixed. */
  private templateMedia(): [string, Uint8Array][] {
    const section = this.template?.section();
    if (!section) return [];
    const all = new Map(this.templateKinds.flatMap((kind) => [...section.media(kind)]));
    const number = (path: string): number => Number(/template(\d+)/.exec(path)?.[1] ?? 0);
    return [...all].sort((a, b) => number(a[0]) - number(b[0]));
  }

  /** `before` is the references, then `w:type`; `after` is what follows `w:pgMar`: the page border, then `w:cols`. */
  private sectPr(page: PageGeometry, before: string, titlePg: boolean, after: string): string {
    const orient = page.orientation === "landscape" ? ` w:orient="landscape"` : "";
    // References FIRST: the schema orders them before w:pgSz. CT_SectPr is a
    // sequence, and w:titlePg comes after w:pgMar.
    return (
      `<w:sectPr>${before}<w:pgSz w:w="${page.w}" w:h="${page.h}"${orient}/>` +
      `<w:pgMar w:top="${page.top}" w:right="${page.right}" w:bottom="${page.bottom}" w:left="${page.left}"` +
      ` w:header="${page.header}" w:footer="${page.footer}" w:gutter="${page.gutter}"/>` +
      after +
      (titlePg ? `<w:titlePg/>` : "") +
      `</w:sectPr>`
    );
  }

  private contentTypesXml(hasCore: boolean): string {
    const exts = [...new Set(this.media.map((m) => m.ext))].sort();
    let defaults =
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Default Extension="xml" ContentType="application/xml"/>`;
    for (const ext of exts) {
      defaults += `<Default Extension="${ext}" ContentType="${mimeForExt(ext)}"/>`;
    }
    if (this.charts.length > 0) {
      defaults += `<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>`;
    }
    // A Default per extension the template's media brings that ours do not cover: an
    // image with no declared type is a package Word reports as unreadable content.
    const theirs = new Set(this.templateMedia().map(([path]) => path.slice(path.lastIndexOf(".") + 1)));
    for (const ext of [...theirs].filter((e) => !exts.includes(e)).sort()) {
      defaults += `<Default Extension="${ext}" ContentType="${TEMPLATE_MEDIA[ext]}"/>`;
    }
    let overrides =
      `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
      `<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>` +
      `<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>`;
    if (this.hasSettings()) {
      overrides += `<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>`;
    }
    if (this.template?.hasTheme() === true) {
      // A part present but undeclared makes the package invalid, and Word reports
      // that as "unreadable content" without naming the part.
      overrides += `<Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>`;
    }
    for (const b of this.bands) {
      overrides += `<Override PartName="/word/${b.name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${b.kind}+xml"/>`;
    }
    for (const [name] of this.templateParts()) {
      const kind = name.startsWith("word/header") ? "header" : "footer";
      overrides += `<Override PartName="/${name}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`;
    }
    if (this.footnotes.length > 0) {
      overrides += `<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>`;
    }
    if (this.comments.has()) {
      overrides += `<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>`;
    }
    if (this.comments.hasExtended()) {
      overrides += `<Override PartName="/word/commentsExtended.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"/>`;
    }
    this.charts.forEach((_, i) => {
      overrides += `<Override PartName="/word/charts/chart${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`;
    });
    if (hasCore) {
      overrides += `<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>`;
    }
    return (
      Xml.declaration() +
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${defaults}${overrides}</Types>`
    );
  }

  private packageRelsXml(hasCore: boolean): string {
    let rels = `<Relationship Id="rId1" Type="${REL_DOCUMENT}" Target="word/document.xml"/>`;
    if (hasCore) {
      rels += `<Relationship Id="rId2" Type="${REL_CORE}" Target="docProps/core.xml"/>`;
    }
    return (
      Xml.declaration() +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels}</Relationships>`
    );
  }

  /**
   * docProps/core.xml: dc:title, and (PHP 0.16.0) dc:creator for
   * `meta.author`, title first. Each only when there is one, so a title-only
   * document's part is byte-for-byte what it always was. Deterministic: no
   * dcterms created/modified timestamps.
   */
  private coreXml(title: string | null, author: string | null): string {
    return (
      Xml.declaration() +
      `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ` +
      `xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ` +
      `xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">` +
      (title !== null ? `<dc:title>${Xml.text(title)}</dc:title>` : "") +
      (author !== null ? `<dc:creator>${Xml.text(author)}</dc:creator>` : "") +
      `</cp:coreProperties>`
    );
  }

  /**
   * The document's relationships in the PHP engine's order: styles, numbering
   * and theme; then settings and footnotes, when written; then the bands, and
   * the hyperlinks, images and charts in the order they were made.
   */
  private documentRelsXml(): string {
    const fixed = [REL_STYLES, REL_NUMBERING, REL_THEME];
    const parts: Rel[] = [];
    if (this.hasSettings()) {
      parts.push({ id: "rIdSettings", type: REL_SETTINGS, target: "settings.xml", external: false });
    }
    if (this.footnotes.length > 0) {
      parts.push({ id: "rIdFootnotes", type: REL_FOOTNOTES, target: "footnotes.xml", external: false });
    }
    if (this.comments.has()) {
      parts.push({ id: "rIdComments", type: `${REL_BASE}/comments`, target: "comments.xml", external: false });
    }
    if (this.comments.hasExtended()) {
      parts.push({ id: "rIdCommentsExtended", type: REL_COMMENTS_EXTENDED, target: "commentsExtended.xml", external: false });
    }
    for (const b of this.bands) {
      parts.push({ id: `rId${capitalise(b.name)}`, type: `${REL_BASE}/${b.kind}`, target: `${b.name}.xml`, external: false });
    }
    for (const [name, part] of this.templateParts()) {
      const kind = name.startsWith("word/header") ? "header" : "footer";
      parts.push({ id: part.rId, type: `${REL_BASE}/${kind}`, target: name.slice("word/".length), external: false });
    }
    return this.relsXml([
      ...this.rels.filter((r) => fixed.includes(r.type)),
      ...parts,
      ...this.rels.filter((r) => !fixed.includes(r.type)),
    ]);
  }

  /** A relationships part: the document's, or a footnotes part's own. */
  private relsXml(rels: Rel[]): string {
    let out = Xml.declaration() + `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`;
    for (const rel of rels) {
      const mode = rel.external ? ` TargetMode="External"` : "";
      out += `<Relationship Id="${rel.id}" Type="${rel.type}" Target="${Xml.attr(rel.target)}"${mode}/>`;
    }
    return out + `</Relationships>`;
  }

  /**
   * The styles part this writer gives a document of these defaults, without a template: what a
   * reader compares a file's own styles with, so that what is written unasked is never
   * surfaced. Holds the footnote style too.
   */
  static ownStyles(defaults: Pick<Doc, "defaultFont" | "defaultSize" | "styles">): string {
    const writer = new DocxWriter();
    writer.footnotes = [""];
    writer.useStyles(defaults);
    return writer.stylesXml({ ...defaults, blocks: [] });
  }

  /**
   * `word/styles.xml`.
   *
   * With a template (last-word#3) the template's OWN part is emitted, and only
   * the definitions this writer emits that the template does not declare are
   * appended. Two Word behaviours shape this, and both fail SILENTLY:
   *
   *  - a `w:pStyle` naming an undefined style renders UNSTYLED rather than
   *    erroring, so a template with no `CodeBlock` would quietly produce
   *    unformatted code;
   *  - a duplicate definition is legal and the LATER one wins, so appending a
   *    style the template already has would override the house style for exactly
   *    the subset we happen to share.
   */
  private stylesXml(doc: Doc): string {
    const definitions = this.styleDefinitions();

    if (this.template?.hasStyles() === true) {
      let missing = "";
      for (const [styleId, xml] of Object.entries(definitions)) {
        if (!this.template.defines(styleId)) missing += xml;
      }
      return this.template.stylesWith(missing);
    }

    return (
      Xml.declaration() +
      `<w:styles xmlns:w="${NS_W}">` +
      this.docDefaults(doc) +
      Object.values(definitions).join("") +
      `</w:styles>`
    );
  }

  private docDefaults(doc: Doc): string {
    const font = typeof (doc as Any).defaultFont === "string" && (doc as Any).defaultFont !== ""
      ? Xml.attr((doc as Any).defaultFont)
      : "Calibri";
    const size = this.defaultHalfPoints;
    const unasked = spacingXml({ spaceAfter: defaultUnits("spaceAfter"), lineHeight: defaultUnits("lineHeight") });

    return (
      `<w:docDefaults><w:rPrDefault><w:rPr>` +
      `<w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:eastAsia="${font}" w:cs="${font}"/>` +
      `<w:sz w:val="${size}"/><w:szCs w:val="${size}"/>` +
      `</w:rPr></w:rPrDefault>` +
      `<w:pPrDefault><w:pPr>${unasked}</w:pPr></w:pPrDefault>` +
      `</w:docDefaults>`
    );
  }

  private useStyles(doc: Any): void {
    this.look = Styles.effective(doc) as Record<StyleKey, StyleValues>;
    this.given = Styles.given(doc);
    this.defaultHalfPoints = halfPoints(doc.defaultSize) ?? Styles.units("size", Styles.DEFAULT_SIZE);
  }

  /** Whether a template's own styles are written. */
  private ontoStyles(): boolean {
    return this.template?.hasStyles() === true;
  }

  private units(style: StyleKey, property: StyleProperty): number {
    return Styles.units(property, this.look[style][property]!);
  }

  /**
   * Whether a style says a value itself: one that is not the paragraph's, which is what it
   * would take from Normal. Onto a template only what `styles` asks for is added: the
   * template's Normal is not ours to compare with.
   */
  private says(style: StyleKey, property: StyleProperty): boolean {
    if (this.ontoStyles()) return this.given[style]?.[property] !== undefined;
    return this.units(style, property) !== this.units("paragraph", property);
  }

  /** A style's own `w:spacing`: what it always says, and what `says()`. */
  private styleSpacing(style: StyleKey, always: Spacing[] = []): string {
    const said = SPACINGS.filter((property) => always.includes(property) || this.says(style, property));
    return spacingXml(Object.fromEntries(said.map((property) => [property, this.units(style, property)])));
  }

  /** A style's own `w:ind`; the right side only when it has one. */
  private styleIndent(style: "quote" | "codeBlock", always: boolean): string {
    const [left, right] = [this.units(style, "indentLeft"), this.units(style, "indentRight")];
    const out = (always || left > 0 ? ` w:left="${left}"` : "") + (right > 0 ? ` w:right="${right}"` : "");
    return out === "" ? "" : `<w:ind${out}/>`;
  }

  private styleSize(style: StyleKey): string {
    const size = this.units(style, "size");
    return `<w:sz w:val="${size}"/><w:szCs w:val="${size}"/>`;
  }

  /** The size of a list or a quote, which is the document's until it has one of its own. */
  private ownSize(style: "list" | "quote"): string {
    const says = this.ontoStyles() ? this.given[style]?.size !== undefined : this.units(style, "size") !== this.defaultHalfPoints;
    return says ? this.styleSize(style) : "";
  }

  /**
   * What `styles` ask of a paragraph set in a style the TEMPLATE defines. The template's
   * definition is copied as it is, so the paragraph says it itself.
   */
  private overTemplate(style: StyleKey): StyleValues {
    const asked = this.given[style];
    if (asked === undefined || !this.ontoStyles()) return {};
    return style === "paragraph" || this.template!.defines(STYLE_IDS[style]) ? asked : {};
  }

  /** A block or list item with `overTemplate()` under what it says itself, and its runs with the size. */
  private styledOver(block: Any, style: StyleKey): Any {
    const { size, ...asked } = this.overTemplate(style);
    if (style === "list") {
      delete asked.indentLeft; // the numbering part's, which is never the template's
      if (!asked.spaceBefore && !asked.spaceAfter) {
        delete asked.spaceBefore; // items that touch, as they do unasked
        delete asked.spaceAfter;
      }
    }
    const code = this.overTemplate("inlineCode").size;
    if (Object.keys(asked).length > 0) {
      const own = Object.entries(block).filter(([, value]) => value !== undefined && value !== null);
      block = { ...block, ...asked, ...Object.fromEntries(own) };
    }
    if ((size === undefined && code === undefined) || !Array.isArray(block.runs)) return block;

    const fill = (run: Any): Any => {
      const own = run.code ? code : size;
      return own === undefined || (run.size !== undefined && run.size !== null) ? run : { ...run, size: own };
    };
    const runs = block.runs.map((run: Any) => {
      if (!isPlainObject(run)) return run;
      const change = (run as Any).revision;
      const from = change?.format?.from;
      const filled = fill(run);
      return isPlainObject(from) ? { ...filled, revision: { ...change, format: { ...change.format, from: fill(from) } } } : filled;
    });
    return { ...block, runs };
  }

  /**
   * Every style this writer can emit, keyed by `w:styleId`.
   *
   * Insertion order is the emission order and is unchanged from when this was
   * one concatenation, so the no-template output is byte-identical — which the
   * determinism suite and the PHP parity suite both check.
   */
  private styleDefinitions(): Record<string, string> {
    const styles: Record<string, string> = {};

    // The paragraph's own spacing where it is not the document default's.
    const own = SPACINGS.filter((property) => this.units("paragraph", property) !== defaultUnits(property));
    const body = spacingXml(Object.fromEntries(own.map((property) => [property, this.units("paragraph", property)])));
    styles["Normal"] =
      `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/>` +
      `${body === "" ? "" : `<w:pPr>${body}</w:pPr>`}</w:style>`;

    // Nothing this package writes is set in Title, so the style is there only when it is asked for.
    const unasked = Styles.effective({}).title as StyleValues;
    if (Styles.properties("title").some((property) => this.units("title", property) !== Styles.units(property, unasked[property]!))) {
      styles["Title"] =
        `<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/>` +
        `<w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>` +
        `<w:pPr>${this.styleSpacing("title", ["spaceAfter"])}</w:pPr>` +
        `<w:rPr><w:b/>${this.styleSize("title")}</w:rPr></w:style>`;
    }

    for (let level = 1; level <= 6; level++) {
      const style = `heading${level}` as StyleKey;
      styles[`Heading${level}`] =
        `<w:style w:type="paragraph" w:styleId="Heading${level}"><w:name w:val="heading ${level}"/>` +
        `<w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>` +
        `<w:pPr><w:keepNext/>${this.styleSpacing(style, ["spaceBefore", "spaceAfter"])}<w:outlineLvl w:val="${level - 1}"/></w:pPr>` +
        `<w:rPr><w:b/>${this.styleSize(style)}</w:rPr></w:style>`;
    }

    styles["Quote"] =
      `<w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/>` +
      `<w:basedOn w:val="Normal"/><w:qFormat/>` +
      `<w:pPr>${this.styleSpacing("quote")}${this.styleIndent("quote", true)}</w:pPr>` +
      `<w:rPr><w:i/><w:color w:val="595959"/>${this.ownSize("quote")}</w:rPr></w:style>`;

    // Every line of a block is a paragraph, so space either side of the block is what
    // contextual spacing leaves of it.
    const apart = this.look.codeBlock.spaceBefore! > 0 || this.look.codeBlock.spaceAfter! > 0;

    styles["CodeBlock"] =
      `<w:style w:type="paragraph" w:styleId="CodeBlock"><w:name w:val="Code Block"/>` +
      `<w:basedOn w:val="Normal"/>` +
      `<w:pPr>${this.styleSpacing("codeBlock", ["spaceAfter", "lineHeight"])}` +
      `<w:shd w:val="clear" w:color="auto" w:fill="F2F2F2"/>` +
      `${this.styleIndent("codeBlock", false)}${apart ? `<w:contextualSpacing/>` : ""}</w:pPr>` +
      `<w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:cs="Consolas"/>` +
      `${this.styleSize("codeBlock")}</w:rPr></w:style>`;

    // Items touch until they are given a space of their own.
    const touch = this.look.list.spaceBefore === 0 && this.look.list.spaceAfter === 0;
    const line = this.says("list", "lineHeight") ? { lineHeight: this.units("list", "lineHeight") } : {};
    const listed = touch ? `${spacingXml(line)}<w:contextualSpacing/>` : this.styleSpacing("list");
    const listSize = this.ownSize("list");

    styles["ListParagraph"] =
      `<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/>` +
      `<w:basedOn w:val="Normal"/><w:qFormat/>${listed === "" ? "" : `<w:pPr>${listed}</w:pPr>`}` +
      `${listSize === "" ? "" : `<w:rPr>${listSize}</w:rPr>`}</w:style>`;

    styles["InlineCode"] =
      `<w:style w:type="character" w:styleId="InlineCode"><w:name w:val="Inline Code"/>` +
      `<w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:cs="Consolas"/><w:sz w:val="${this.units("inlineCode", "size")}"/>` +
      `<w:shd w:val="clear" w:color="auto" w:fill="F2F2F2"/></w:rPr></w:style>`;

    styles["Hyperlink"] =
      `<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/>` +
      `<w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>`;

    // Only with a footnote, or a size or space of its own, so every other document's styles stay byte-identical.
    // Word's own names ("footnote text", "footnote reference"): a template that
    // defines them keeps its own, as for every other style. Shared with PHP.
    if (this.footnotes.length > 0 || this.given.footnote !== undefined) {
      styles["FootnoteText"] =
        `<w:style w:type="paragraph" w:styleId="FootnoteText">` +
        `<w:name w:val="footnote text"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/>` +
        `<w:pPr>${this.styleSpacing("footnote", ["spaceAfter", "lineHeight"])}</w:pPr>` +
        `<w:rPr>${this.styleSize("footnote")}</w:rPr>` +
        `</w:style>`;
      styles["FootnoteReference"] =
        `<w:style w:type="character" w:styleId="FootnoteReference">` +
        `<w:name w:val="footnote reference"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/>` +
        `<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>` +
        `</w:style>`;
    }

    // Only with a comment, for the same reason, and under Word's own names.
    if (this.comments.has()) {
      styles["CommentText"] =
        `<w:style w:type="paragraph" w:styleId="CommentText">` +
        `<w:name w:val="annotation text"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/>` +
        `<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>` +
        `<w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr>` +
        `</w:style>`;
      styles["CommentReference"] =
        `<w:style w:type="character" w:styleId="CommentReference">` +
        `<w:name w:val="annotation reference"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/>` +
        `<w:rPr><w:sz w:val="16"/><w:szCs w:val="16"/></w:rPr>` +
        `</w:style>`;
    }

    // The `LastWordTable` style used to live here, carrying the borders, the
    // cell margins and the first-row bold that PHP and Python wrote inline.
    // A named style cannot vary per table instance, so per-table borders
    // forced everything inline and the style has nothing left to say. Its
    // 60/108 cell margins became the shared default rather than being dropped.

    return styles;
  }

  private numberingXml(): string {
    // `styles.list.indentLeft` is the first level's; Word goes no further than 22 inches.
    const step = this.units("list", "indentLeft");
    const indent = (level: number): string => `<w:ind w:left="${Math.min(MAX_INDENT, step * (level + 1))}" w:hanging="${Math.min(LIST_HANGING, step)}"/>`;
    let out = Xml.declaration() + `<w:numbering xmlns:w="${NS_W}">`;
    // abstractNum 0: bullet, 6 indent levels
    out += `<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>`;
    for (let i = 0; i <= MAX_ILVL; i++) {
      out +=
        `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="bullet"/>` +
        `<w:lvlText w:val="•"/><w:lvlJc w:val="left"/>` +
        `<w:pPr>${indent(i)}</w:pPr></w:lvl>`;
    }
    out += `</w:abstractNum>`;
    // abstractNum 1: decimal, 6 indent levels
    out += `<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="hybridMultilevel"/>`;
    for (let i = 0; i <= MAX_ILVL; i++) {
      out +=
        `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="decimal"/>` +
        `<w:lvlText w:val="%${i + 1}."/><w:lvlJc w:val="left"/>` +
        `<w:pPr>${indent(i)}</w:pPr></w:lvl>`;
    }
    out += `</w:abstractNum>`;
    out += `<w:num w:numId="${NUM_ID_BULLET}"><w:abstractNumId w:val="0"/></w:num>`;
    out += `<w:num w:numId="${NUM_ID_DECIMAL}"><w:abstractNumId w:val="1"/></w:num>`;
    return out + `</w:numbering>`;
  }
}

// ── helpers ─────────────────────────────────────────────────────────────────

const encoder = new TextEncoder();

function encode(xml: string): Uint8Array {
  return encoder.encode(xml);
}

/** Just past the end of the element that opens at `at`, whatever elements of the same name are inside it. */
function endOfElement(xml: string, at: number, name: string): number {
  const tag = new RegExp(`<(/?)${name}(?=[ />])[^>]*?(/?)>`, "g");
  tag.lastIndex = at;
  let depth = 0;
  for (let m = tag.exec(xml); m !== null; m = tag.exec(xml)) {
    if (m[2] === "/") continue;
    depth += m[1] === "/" ? -1 : 1;
    if (depth === 0) return tag.lastIndex;
  }
  return xml.length;
}

/** What the document defaults say of a paragraph's spacing, in the file's units. */
function defaultUnits(property: Spacing): number {
  return Styles.units(property, Styles.DEFAULTS.paragraph[property]!);
}

function clampLevel(level: Any): number {
  const n = Number.isFinite(Number(level)) ? Math.trunc(Number(level)) : 1;
  return Math.min(6, Math.max(1, n));
}

function extForMime(mime: string): string {
  switch (mime) {
    case "image/png":
      return "png";
    case "image/jpeg":
    case "image/jpg":
      return "jpeg";
    case "image/gif":
      return "gif";
    default:
      // The rest of a data URL's type is the document's own string: a name in the package takes a plain one only.
      return /^image\/([a-z0-9][a-z0-9.+-]*)$/.exec(mime)?.[1] ?? "bin";
  }
}

function mimeForExt(ext: string): string {
  switch (ext) {
    case "png":
      return "image/png";
    case "jpeg":
      return "image/jpeg";
    case "gif":
      return "image/gif";
    default:
      return "application/octet-stream";
  }
}

/**
 * Resolve the rendered pixel size of an image block: explicit px win, missing
 * dimensions are derived from the intrinsic (sniffed) size keeping aspect,
 * and everything is capped at 6.5in width.
 */
export function resolveImageSize(
  block: { widthPx?: number; heightPx?: number },
  bytes: Uint8Array,
): { width: number; height: number } {
  return placedSize(block, sniffImageSize(bytes));
}

function placedSize(block: { widthPx?: number; heightPx?: number }, intrinsic: ImageSize | null): { width: number; height: number } {
  let width = typeof block.widthPx === "number" && block.widthPx > 0 ? block.widthPx : undefined;
  let height = typeof block.heightPx === "number" && block.heightPx > 0 ? block.heightPx : undefined;

  if (width === undefined && height === undefined) {
    width = intrinsic?.width ?? 300;
    height = intrinsic?.height ?? 200;
  } else if (width === undefined) {
    const aspect = intrinsic ? intrinsic.width / intrinsic.height : 1.5;
    width = height! * aspect;
  } else if (height === undefined) {
    const aspect = intrinsic ? intrinsic.width / intrinsic.height : 1.5;
    height = width / aspect;
  }

  if (width! > MAX_WIDTH_PX) {
    height = (height! * MAX_WIDTH_PX) / width!;
    width = MAX_WIDTH_PX;
  }

  return { width: Math.max(1, Math.round(width!)), height: Math.max(1, Math.round(height!)) };
}
