/**
 * DocxReader — .docx bytes → Doc JSON model. Handles this package's own
 * writer output losslessly (round-trip), the PHP mirror's output (same
 * metadata slots since 0.2.0, plus the legacy `LastWordCode_{lang}` bookmark
 * fallback for PHP ≤0.1.x files) and tolerates Word-authored files:
 * headings via pStyle Heading1-9 OR outlineLvl, numPr lists with ilvl nesting,
 * hyperlinks via rels, images via blip r:embed, page breaks, bottom-border-only
 * paragraphs → hr. Unknown constructs degrade to plain paragraphs, never throw.
 * Mirrors PHP `Reader\DocxReader`.
 */

import { base64Encode } from "../helpers/image-size";
import { ByText } from "../helpers/by-text";
import type { Block, Doc, DocStyles, ListItem, Revision, Run, TrackedChangeCounts, UnrepresentedNote } from "../schema/types";
import { SourceArchive, archiveLimits, type ArchiveLimits } from "../zip/source-archive";
import { TEMPLATE, sourceKind } from "../zip/office-template";
import { decodePart } from "./part-xml";
import { at, descendants, el, els, parseXml, textOf, type XmlNode } from "./xml";
import { foldCase } from "../schema/run-walk";
import { NS_W, asBox, branch, readVml, readWsp, type ReadShape } from "./shape-reader";
import { Repeats, SHARED_TEXT, jsonBytes } from "./repeats";
import { DocxComments } from "./docx-comments";
import { MOVE_RANGES, RevisionState, countInto, markDeleted, mayHoldRevisions, revisionElements, unkeptElements } from "./tracked-changes";
import { TrackedChangesRefused } from "../exceptions";
import { Revisions } from "../schema/revisions";
import { Shapes } from "../schema/shapes";
import { Styles, type StyleKey, type StyleProperty, type StyleValues } from "../schema/styles";
import { innerTwips } from "../writer/shape-xml";
import { Schema } from "../schema/schema";
import { HEX, cleanBorders } from "../schema/checks";
import { append, phpRound, phpTrim } from "../util";
import { columnCount, columnTextTwips, fitColumns, textTwips } from "../schema/columns";
import { readWithinNesting } from "../schema/nesting";
import { MEDIA_LIMIT, MEDIA_TOTAL_LIMIT, PART_LIMIT, looksLike } from "../writer/template-section";
import { DocxWriter, EMU_PER_PX, LIST_HANGING, MAX_INDENT, SDT_TAG_CODE, SDT_TAG_QUOTE, splitColumns, PAGE_SIZES } from "../writer/docx-writer";
import { NS_C, NS_CHARTEX, readChart } from "./chart-reader";
import { DEFAULT_ASPECT } from "../helpers/chart";
import { phpInt } from "./structure";
import { StyleSheet, highlightHex, type ParagraphLook, type RunLook, type TableStyle } from "./style-sheet";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;


interface RelInfo {
  target: string;
  external: boolean;
}

const MONO_FONTS = ["consolas", "courier new", "courier", "menlo", "monaco", "source code pro"];

const ORDERED_NUM_FMTS = [
  "decimal",
  "decimalZero",
  "upperRoman",
  "lowerRoman",
  "upperLetter",
  "lowerLetter",
];

/** Paragraph styles read as code and as quotes, this package's and the common foreign spellings. */
const CODE_STYLE = /^(CodeBlock|SourceCode|HTMLPreformatted|Code)$/i;
const QUOTE_STYLE = /^(Quote|IntenseQuote|BlockQuote|Blockquote)$/i;

type UnrepresentedKind = UnrepresentedNote["kind"];

const noteKey = ({ where, kind }: Pick<UnrepresentedNote, "where" | "kind">): string => `${kind}|${where}`;

/** Formatting that must be a colour, and formatting that must be more than nothing, to be in the model. */
const HEX_KEYS = ["color", "highlight", "shading"];
const POSITIVE_KEYS = ["size", "lineHeight"];

/** The deepest list level the writer has: a deeper one is read as this one. */
const MAX_LIST_LEVEL = 5;

/**
 * The deepest `mc:AlternateContent` read as markup inside a paragraph or a run; any deeper
 * is read as its text and reported. Between blocks there is no cap: the part's nesting
 * limit bounds that walk.
 */
const MAX_MC_DEPTH = 8;

/**
 * What marks a run that is a column break: its text is the newline the break reads as where
 * it cannot be a block, and the paragraph splits there where it can. A symbol, so no
 * document can forge it, and `parseParagraph()` takes it off.
 */
const COLUMN_BREAK = Symbol("columnBreak");
type Piece = Run & { [COLUMN_BREAK]?: true; [BOOKMARK]?: { id: string; name: string | null } };

/** What marks a piece that is a bookmark's start (its name) or end (null): `resolveBookmarks()` takes it off. */
const BOOKMARK = Symbol("bookmark");

/** How deeply body fields nest before the reader stops tracking them. */
const MAX_FIELD_DEPTH = 32;

/**
 * How many times one read looks ahead for a table of contents' end. Each look can run to
 * the end of its container, so a file of unclosed TOCs is bounded; past it a TOC reads as
 * its text, as an unclosed one does.
 */
const MAX_TOC_SCANS = 20;

/** An open complex field in body text. `token` is set once it is one the model holds. */
interface OpenField {
  instr: string;
  separated: boolean;
  token: string | null;
  text: string;
  /** The w:r its cached result began in, whose formatting it takes. */
  from: XmlNode | null;
  /** It began inside a deletion, so its result is deleted text as a whole. */
  deleted: boolean;
}

/** One paragraph, before it is decided what block it is. */
interface Paragraph {
  style: string;
  props: Record<string, unknown>;
  /** The heading level its style or outline level gives it, or null. */
  level: number | null;
  numPr: { numId: string; ilvl: number } | null;
  bottomBorder: boolean;
  codeLanguage: string | null;
  runs: Run[];
  /** The runs between column breaks, when it holds any; in `runs` each break is a newline. */
  segments: Run[][] | null;
  images: Block[];
  /** It holds a drawing, read or not: with no text, it is not a blank line. */
  drawn: boolean;
  /** Its style starts a page. */
  breakBefore: boolean;
  /** Header/footer only: pictures met before any of the paragraph's text. */
  leading: Block[];
  pageBreak: boolean;
  /** It has no runs and states nothing itself. */
  blank: boolean;
  /** Its own tracked change. In a default read, only that its mark is deleted, until it is joined to the next. */
  revision: Revision | null;
}

/** What one paragraph's runs carry from one w:r to the next. */
interface ParagraphState {
  pageBreak: boolean;
  drawn: boolean;
  images: Block[];
  leading: Block[];
  seenText: boolean;
  /**
   * A complex field in a header or footer: null outside one, its instruction so far, or
   * false while its cached result is skipped.
   */
  field: string | false | null;
  /** Body text: the complex fields open here, outermost first. */
  fields: OpenField[];
  /** Its fields do not balance inside the paragraph, so none is tracked and it reads as its text. */
  fieldsOff: boolean;
  /** Fields open past `MAX_FIELD_DEPTH`: counted, not tracked. */
  fieldOverflow: number;
  /** A footnote's own mark was just read: the space or tab after it is the mark's. */
  afterMark: boolean;
}

interface FlatListItem {
  numId: string;
  ilvl: number;
  runs: Run[];
  props: Record<string, unknown>;
  revision: ListItem["revision"] | null;
}

/** What the table style brings to the cell being read. */
interface CellStyle {
  /** Names the part of the style in the keys of what is kept. */
  key: string;
  p: ParagraphLook;
  r: RunLook;
}

const NO_CELL_STYLE: CellStyle = { key: "", p: {}, r: {} };

/** The paragraph being read, as its styles are resolved. */
interface Place {
  style: string | null;
  /** The style the writer gives it. */
  as: string;
  /** Its runs are written bold: it is in a header row. */
  bold: boolean;
  /** A list item's level, or null. */
  item: number | null;
  /** The list item follows no other, or is followed by none. */
  first: boolean;
  last: boolean;
  /** Its list level's own properties, and whether the list comes from its style. */
  numbering: ParagraphLook;
  fromStyle: boolean;
  /** Contextual spacing closes the space over it, or under it. */
  afterSame: boolean;
  beforeSame: boolean;
}

const NO_PLACE: Place = { style: null, as: "Normal", bold: false, item: null, first: true, last: true, numbering: {}, fromStyle: false, afterSame: false, beforeSame: false };

/** Which parts of its style a table turns on. */
type TableLook = Set<string>;

/**
 * Each entry of `styles`: what kind of style, its name in Word and the id the writer gives it.
 * The paragraph first, as others follow it.
 */
const STYLE_NAMES: [StyleKey, string, string, string][] = [
  ["paragraph", "paragraph", "normal", "Normal"],
  ["title", "paragraph", "title", "Title"],
  ...([1, 2, 3, 4, 5, 6] as const).map((n): [StyleKey, string, string, string] => [`heading${n}`, "paragraph", `heading ${n}`, `Heading${n}`]),
  ["list", "paragraph", "list paragraph", "ListParagraph"],
  ["quote", "paragraph", "quote", "Quote"],
  ["codeBlock", "paragraph", "code block", "CodeBlock"],
  ["inlineCode", "character", "inline code", "InlineCode"],
  ["footnote", "paragraph", "footnote text", "FootnoteText"],
];

interface WalkCtx {
  insideQuote?: boolean;
  /** The body, or a wrapper it reads through: a section can end here. */
  topLevel?: boolean;
}

/** What ending a section does to the blocks: see `planSections()`. */
interface SectionPlan {
  break: Record<string, unknown>;
  width: number;
  columns: number;
  dropped: number;
  /** What reading its headers and footers reported, `where` within the break. */
  notes: UnrepresentedNote[];
}

/** A footnote once read, and what every mark after the one that shows it whole holds: null until one does. */
interface FootnoteRead {
  blocks: Block[];
  repeat: { blocks: Block[]; changes: number } | null;
}

/** Where what a header or footer part could not keep is, until it is known which one it is shown as. */
const BAND = "band";

/** A deleted paragraph mark in a read that accepts it: carried until the paragraph joins the next. */
const ACCEPTED_MARK: Revision = { delete: { id: "accepted", author: Revisions.UNKNOWN_AUTHOR } };

export class DocxReader {
  /** The tracked changes a preserving read is inside, and what it could not keep. */
  private revisions = new RevisionState();

  /** Whether a paragraph was read whose deleted mark the default read must still accept. */
  private marksGone = false;

  /** `refuseTrackedChanges` throws on a file that holds any; `preserveTrackedChanges` keeps them in the model; `maxRepeatedBytes`: see `Repeats`. */
  constructor(private readonly options: { refuseTrackedChanges?: boolean; preserveTrackedChanges?: boolean; maxRepeatedBytes?: number } & ArchiveLimits = {}) {}

  private parts: Record<string, Uint8Array> = {};
  /** The same parts; one that is parsed comes from here, which checks it. */
  private source: SourceArchive | null = null;
  private rels = new Map<string, RelInfo>();
  private numOrdered = new Map<string, boolean>();
  /** Each list's levels, by numId and ilvl: their own paragraph properties. */
  private levels = new Map<string, Map<string, ParagraphLook>>();
  /** What `styleBorder()` has read. */
  private styleBorders = new WeakMap<XmlNode, Record<string, unknown> | null>();
  /** How far the writer would indent each level of a list, and hang its number, in twips. */
  private listStep = { left: 720, hanging: LIST_HANGING };

  /** The file's styles; null without a styles part, and then nothing but direct formatting is read. */
  private sheet: StyleSheet | null = null;

  /** The styles the writer would give this document: a value that comes from the file's is surfaced where it differs. */
  private own: StyleSheet | null = null;

  /** The document's own default face: text in it is not code, whatever the face. */
  private defaultFont: string = StyleSheet.FONT;

  /** The style the writer gives a plain paragraph where one is being read. */
  private plainAs = "Normal";

  /** True for the paragraphs directly in a header row's cell, which the writer makes bold. */
  private cellBold = false;
  private cellStyle: CellStyle = NO_CELL_STYLE;
  private place: Place = NO_PLACE;

  /** Kinds of formatting the paragraph being read loses, each reported once for it. */
  private paraLost = new Set<UnrepresentedKind>();

  /** The paragraph or table either side of each one in the parts read, past markup that is neither. */
  private siblings = new WeakMap<XmlNode, { before?: XmlNode; after?: XmlNode }>();

  /** Blocks of an empty paragraph that states nothing itself, whatever its style gives it. */
  private blanks = new WeakSet<object>();

  /** The section's text column in twips: with columns, the narrowest. */
  private contentWidth = 9360;

  /** How many columns the section being read has: where a column break can be a block. */
  private sectionColumns = 1;

  /**
   * The document's footnotes, by `w:id`, from the part its `footnotes`
   * relationship names: the `w:footnote` elements of its own (separators and
   * continuation notices are not footnotes).
   */
  private footnoteNodes = new Map<string, XmlNode>();
  private footnotesRoot: XmlNode | null = null;

  /** The footnotes part's OWN relationships, which resolve its links and images. */
  private footnoteRels = new Map<string, RelInfo>();

  /** A footnote's blocks once read, by id: a footnote referenced twice is read once. */
  private footnoteCache = new Map<string, FootnoteRead>();

  /** The footnote each mark's blocks are, and how many changes were accepted in them: for `codeText()`. */
  private footnoteOf = new WeakMap<object, { note: FootnoteRead; changes: number }>();

  /** The document's review comments, or null without a comments part. */
  private comments: DocxComments | null = null;

  /** True while a footnote's blocks are read: a reference inside one is ignored. */
  private inFootnote = false;

  /**
   * True while a header or footer is read as blocks: images are held to the template
   * letterhead's media checks, fields read as their tokens, and a picture before a
   * paragraph's text goes first.
   */
  private inBand = false;

  /** Bytes of the distinct images taken into header/footer blocks so far, against the media total cap, and a number for each. */
  private bandMediaBytes = 0;
  private bandImages = new ByText<number>();

  /** A band part once read, by part: what it holds, null when that is nothing or it could not be read, and what it could not keep. */
  private bandCache = new Map<string, { band: Record<string, unknown> | null; notes: UnrepresentedNote[]; told: Set<string> }>();

  /** For `bandId()`: each band's number, and each content's. */
  private bandIds = new WeakMap<object, number>();
  private bandContents = new Map<string, number>();
  private bandTexts = new ByText<number>();

  /** How deep the `mc:AlternateContent` being read is nested, in paragraphs and runs. */
  private mcDepth = 0;

  /** True while a text box's blocks are read: no bookmark, footnote or shape is kept in one. */
  private inTextBox = false;

  /** What the text box being read could not hold: it follows the box. */
  private boxSpill: Block[] = [];

  /** Shapes read into the model so far: past `Shapes.MAX_SHAPES` a shape is read as its text. */
  private shapeCount = 0;

  /** Where a shape report goes: `/blocks`, or the header or footer being read. */
  private shapeWhere = "/blocks";

  /** The body bookmarks read so far, by folded name, and the ids of their markers. */
  private bookmarksSeen = new Set<string>();
  private bookmarkIds = new Set<string>();

  /** A chart part once read, by part: null when it could not be. */
  private charts = new Map<string, ReturnType<typeof readChart>>();

  /** A media part as its data URL, by part: a picture shown often is one string. */
  private imageUrls = new Map<string, string>();
  /** Each distinct one of them: parts that hold the same picture share its string. */
  private pictures = new ByText<string>();

  /** What sections, footnote marks and drawings have taken of content the file holds once. */
  private repeats = new Repeats();

  private tocCount = 0;
  private tocScans = 0;

  /** What the document holds that the model does not: places, kinds and counts, never text. */
  private unrepresented: UnrepresentedNote[] = [];
  /** The first report of each kind at each place, for `note()`. */
  private noted = new Map<string, UnrepresentedNote>();

  private sectionPlan: SectionPlan[] = [];

  private sectionCursor = 0;

  /** The band part a section's reference types name, inherited from the section before. */
  private sectionTargets: Record<string, Record<string, string>> = { header: {}, footer: {} };

  read(bytes: Uint8Array): Doc {
    const source = SourceArchive.open(bytes, archiveLimits(this.options));
    this.source = source;
    const kind = sourceKind(source);
    this.parts = Object.create(null) as Record<string, Uint8Array>;
    for (const name of source.names()) this.parts[name] = source.raw(name)!;
    const tracked = this.countTrackedChanges();
    const isTracked = Object.values(tracked).some((n) => n > 0);
    if (isTracked && this.options.refuseTrackedChanges === true) throw new TrackedChangesRefused(tracked);
    this.revisions = new RevisionState();
    this.marksGone = false;
    this.rels = this.loadRels("word/_rels/document.xml.rels");
    this.inFootnote = false;
    this.footnoteCache = new Map();
    this.loadFootnotes();
    this.comments = this.loadComments();
    this.evenAndOddHeaders = this.readEvenAndOdd();
    this.numOrdered = this.loadNumbering();

    const docXml = this.partText("word/document.xml");
    const refuse = (): never => {
      throw new Error("Could not parse word/document.xml.");
    };
    const root = docXml ? parseXml(docXml, refuse) : null;
    const body = el(root, "body");
    if (body) this.comments?.index(body); // every range, before any block is read
    const defaults = this.loadStyles();
    if (this.sheet !== null) for (const part of [root, this.footnotesRoot]) if (part) this.indexSiblings(part);

    // Top-level `page` is the first section, and every later one a break holding what
    // differs from the page before it. Read before any block, so a chart that spans
    // the column -- the writer's default -- reads back without a size.
    this.unrepresented = [];
    this.noted = new Map();
    this.bookmarksSeen = new Set();
    this.bookmarkIds = new Set();
    this.repeats = new Repeats(this.options.maxRepeatedBytes);
    this.charts = new Map();
    this.imageUrls = new Map();
    this.pictures = new ByText();
    this.tocCount = 0;
    this.tocScans = 0;
    this.inBand = false;
    this.bandMediaBytes = 0;
    this.bandImages = new ByText();
    this.bandCache = new Map();
    this.bandContents = new Map();
    this.bandTexts = new ByText();
    this.bandIds = new WeakMap();
    this.mcDepth = 0;
    this.inTextBox = false;
    this.boxSpill = [];
    this.shapeCount = 0;
    const { sections, nested } = body ? this.sectionsOf(body) : { sections: [undefined], nested: 0 };
    this.sectionPlan = [];
    this.sectionCursor = 0;
    this.sectionTargets = { header: {}, footer: {} };
    const { page: first, degraded } = fitPage(this.readPage(sections[0], root) ?? {});
    const over: UnrepresentedNote[] = [];
    this.placeBands({}, first, first, over);
    for (const note of over) this.report(note);
    const page = Object.keys(first).length > 0 ? first : null;
    this.contentWidth = columnTextTwips(page?.columns, contentWidthOf(sections[0]));
    this.sectionColumns = columnCount(page?.columns);
    this.planSections(sections, first);
    const doc: Doc = { blocks: body ? this.parseBlocks(body, { topLevel: true }) : [] };

    const title = this.readTitle();
    if (title !== null) doc.title = title;
    // meta.author (PHP 0.16.0): dc:creator, beside the title it shares a part with.
    const author = this.readCoreElement("creator");
    if (author !== null && author !== "") doc.meta = { author };

    // Section geometry and document defaults are surfaced ONLY when they
    // differ from what the writer produces unasked, for the same reason table
    // options are: a Letter portrait page at one-inch margins is what every
    // document written before `page` existed contains.
    if (page !== null) doc.page = page as Any;
    Object.assign(doc, defaults);
    // Never document text: locations and counts only, like the exchange report.
    const dropped = nested + droppedByFirstSection(sections[0], degraded);
    if (dropped > 0) this.note("/page", "layout-not-preserved", dropped);
    if (this.marksGone) doc.blocks = Revisions.accepted(doc.blocks);
    if (isTracked && this.options.preserveTrackedChanges === true) this.keepRevisions(doc, root!);
    if (isTracked) doc.trackedChanges = { present: true, ...tracked };
    const review = this.comments?.finish(doc);
    if (review !== undefined) {
      doc.blocks = review.blocks;
      if (review.comments.length > 0) doc.comments = review.comments;
      append(this.unrepresented, review.unrepresented);
    }
    if (this.unrepresented.length > 0) doc.unrepresented = this.unrepresented;
    // A .dotx reads exactly like its .docx twin, and says so.
    if (kind === TEMPLATE) (doc as Any).sourceKind = TEMPLATE;

    return readWithinNesting(doc);
  }

  /** Every revision in the package's Word parts, by kind. */
  private countTrackedChanges(): TrackedChangeCounts {
    const counts: TrackedChangeCounts = { insertions: 0, deletions: 0, moves: 0, formatChanges: 0 };
    for (const name of Object.keys(this.parts)) {
      if (!/^word\/[^/]+[.]xml$/.test(name)) continue;
      const root = this.revisedPart(name);
      if (root !== null) countInto(counts, root);
    }
    return counts;
  }

  /** A part's root when it may hold revisions, else null. */
  private revisedPart(name: string): XmlNode | null {
    const xml = this.partText(name);
    return xml !== null && mayHoldRevisions(xml) ? parseXml(xml) : null;
  }

  /** What was read, brought inside the model's rules, and what had no slot in it counted: those are accepted. */
  private keepRevisions(doc: Doc, root: XmlNode): void {
    const kept = Revisions.fromRead({ blocks: doc.blocks });
    doc.blocks = kept.doc.blocks;
    // A footnote whose only marks are in code is not in the model, and neither are its changes.
    for (const note of this.footnoteCache.values()) if (note.repeat === null) this.revisions.unkept += acceptedBlocks(note.blocks).changes;
    const unkept = kept.unkept + this.revisions.unkept + unkeptElements(root) + (this.footnotesRoot !== null ? unkeptElements(this.footnotesRoot) : 0);
    if (unkept > 0) this.unrepresented.push({ where: "/blocks", kind: "tracked-change", count: unkept });
    let inBands = 0;
    for (const name of Object.keys(this.parts)) {
      const band = /^word\/(?:header|footer)\d*\.xml$/.test(name) ? this.revisedPart(name) : null;
      if (band !== null) inBands += revisionElements(band);
    }
    // A header or footer is read as the default read reads it: accepted.
    if (inBands > 0) this.unrepresented.push({ where: "/page", kind: "tracked-change", count: inBands });
  }

  /** Whether revisions are read into the model here: asked for, and not in a header, a footer or a text box. */
  private get preserving(): boolean {
    return this.options.preserveTrackedChanges === true && !this.inBand && !this.inTextBox;
  }

  /**
   * What ending each section does to the blocks. `w:type` says how a section STARTS, so
   * the break between sections k-1 and k is decided by section k's type; absent is
   * nextPage. A continuous section on the same paper changes only the model's columns, and
   * the next one is compared with the page the model actually has. Mirrors PHP `DocxReader::planSections()`.
   */
  private planSections(sections: (XmlNode | undefined)[], first: Record<string, unknown>): void {
    let current = first;
    for (const sectPr of sections.slice(1)) {
      const mark = this.unrepresented.length;
      let next = this.readPage(sectPr) ?? {};
      const notes = this.unrepresented.splice(mark);
      for (const note of notes) if (this.noted.get(noteKey(note)) === note) this.noted.delete(noteKey(note));
      const knownPaper = paperKnown(sectPr);
      if (!knownPaper) {
        const { size: _unknown, ...rest } = next; // the paper before it
        next = { ...rest, ...(current.size !== undefined ? { size: current.size } : {}) };
      }
      const type = at(el(sectPr, "type"), "val");
      const change = this.pageChange(current, next);
      let dropped = 0;
      let into: Record<string, unknown>;
      // Columns and a frame are held to the page the model has, which is not always the section's.
      let fitted: ReturnType<typeof fitPage>;
      if (type === "continuous" && change.orientation === undefined && change.size === undefined) {
        // On the same page: the columns change, and nothing else can.
        const { columns: _before, ...page } = current;
        fitted = fitPage(next.columns !== undefined ? { ...page, columns: next.columns } : page);
        const { columns } = this.pageChange(current, fitted.page);
        into = { start: "continuous", ...(columns !== undefined ? { columns } : {}) };
        const { columns: _columns, ...rest } = change;
        dropped += Object.keys(rest).length > 0 ? 1 : 0;
      } else {
        dropped += type === undefined || type === "nextPage" || type === "continuous" ? 0 : 1;
        fitted = fitPage(next);
        into = this.pageChange(current, fitted.page);
        this.placeBands(current, fitted.page, into, notes);
      }
      current = fitted.page;
      dropped += fitted.degraded || parseColumns(sectPr).degraded ? 1 : 0;
      dropped += restarts(sectPr, true) ? 1 : 0;
      dropped += knownPaper ? 0 : 1;
      this.sectionPlan.push({
        break: into,
        width: columnTextTwips(current.columns, contentWidthOf(sectPr)),
        columns: columnCount(current.columns),
        dropped,
        notes,
      });
    }
  }

  /**
   * The bands a break changes, each its own copy. One past what the copies may add up to is
   * left out of the break, and counted: the page keeps the one it had.
   */
  private placeBands(from: Record<string, unknown>, to: Record<string, unknown>, into: Record<string, unknown>, notes: UnrepresentedNote[]): void {
    for (const key of Schema.PAGE_BANDS) {
      if (into[key] === undefined) continue;
      const band = this.repeats.take(into[key] as object);
      if (band !== null) {
        into[key] = band;
        continue;
      }
      delete into[key];
      if (from[key] === undefined) delete to[key];
      else to[key] = from[key];
      notes.push({ where: `/page/${key}`, kind: "layout-not-preserved", count: 1 });
    }
  }

  /** What tells two header or footer models apart: one number per distinct content. A long text, such as an image or a link target, is in it as its number. */
  private bandId(band: object): number {
    let id = this.bandIds.get(band);
    if (id === undefined) {
      const json = JSON.stringify(band, (_key, one) => {
        if (typeof one !== "string" || one.length < SHARED_TEXT) return one;
        let n = this.bandTexts.get(one);
        if (n === undefined) this.bandTexts.add(one, (n = this.bandTexts.size));
        return n; // no text is a number, so the two are never confused
      });
      id = this.bandContents.get(json) ?? this.bandContents.size;
      this.bandContents.set(json, id);
      this.bandIds.set(band, id);
    }
    return id;
  }

  /**
   * What a section changes from the page before it. PHP `pageChange()`: a side is compared
   * with defaults filled in; a band a section no longer shows is `{"blocks": []}`; the
   * first-page bands are never inherited, so never compared.
   */
  private pageChange(from: Record<string, unknown>, to: Record<string, unknown>): Record<string, unknown> {
    const out: Record<string, unknown> = {};
    const orientation = (p: Record<string, unknown>): unknown => p.orientation ?? "portrait";
    if (orientation(from) !== orientation(to)) out.orientation = orientation(to);
    const size = (p: Record<string, unknown>): unknown => p.size ?? "letter";
    if (size(from) !== size(to)) out.size = size(to);
    const was = (from.margins ?? {}) as Record<string, number>;
    const now = (to.margins ?? {}) as Record<string, number>;
    const margins: Record<string, number> = {};
    // In PHP's order, which the writer reads back the same: top, left, bottom, right.
    for (const side of ["top", "left", "bottom", "right", "header", "footer"]) {
      const fallback = side === "header" || side === "footer" ? 36 : 72;
      const value = now[side] ?? fallback;
      if ((was[side] ?? fallback) !== value) margins[side] = value;
    }
    if (Object.keys(margins).length > 0) out.margins = margins;
    for (const key of Schema.PAGE_BANDS) {
      const previous = key === "firstHeader" || key === "firstFooter" ? undefined : (from[key] as Any);
      const band = to[key] as object | undefined;
      if (band !== undefined && (previous === undefined || this.bandId(band) !== this.bandId(previous))) out[key] = band;
      else if (band === undefined && previous !== undefined && !(Array.isArray(previous.blocks) && previous.blocks.length === 0)) out[key] = { blocks: [] };
    }
    if (JSON.stringify(to.border) !== JSON.stringify(from.border)) out.border = to.border ?? { style: "none" };
    const columns = to.columns ?? { count: 1 };
    if (JSON.stringify(columns) !== JSON.stringify(from.columns ?? { count: 1 })) out.columns = columns;
    return out;
  }

  /**
   * The section the top-level walk has just passed the end of: the width the next blocks
   * measure against, what was dropped, and the break, if it is one.
   */
  private endSection(blocks: Block[]): void {
    const plan = this.sectionPlan[this.sectionCursor++];
    if (plan === undefined) return;
    this.contentWidth = plan.width;
    this.sectionColumns = plan.columns;
    const where = `/blocks/${blocks.length}`;
    for (const note of plan.notes) this.report({ ...note, where: where + note.where });
    if (plan.dropped > 0) this.report({ where, kind: "layout-not-preserved", count: plan.dropped });
    blocks.push({ type: "pageBreak", page: plan.break } as Block);
  }

  /**
   * The body's sections in order, each by the `w:sectPr` describing it, the body's own
   * last; and how many sit inside a code or quote block, which are not read. Through the
   * same wrappers `parseBlocks()` reads through. PHP `DocxReader::sections()`.
   */
  private sectionsOf(body: XmlNode): { sections: (XmlNode | undefined)[]; nested: number } {
    const sections: (XmlNode | undefined)[] = [];
    let nested = 0;
    for (const node of this.blockChildren(body)) {
      if (node.name === "p") {
        const sectPr = el(el(node, "pPr"), "sectPr");
        if (sectPr) sections.push(sectPr);
      } else if (node.name === "sdt") {
        const content = el(node, "sdtContent");
        if (content) nested += sectionsIn(content);
      }
    }
    sections.push(el(body, "sectPr"));
    return { sections, nested };
  }

  private readPage(sectPr: XmlNode | undefined, document: XmlNode | null = null): Record<string, unknown> | null {
    if (!sectPr) return null;
    const out: Record<string, unknown> = {};

    const pgSz = el(sectPr, "pgSz");
    let w = numAttr(pgSz, "w") ?? 12240;
    let h = numAttr(pgSz, "h") ?? 15840;
    if (at(pgSz, "orient") === "landscape") {
      out.orientation = "landscape";
      [w, h] = [h, w];
    }
    for (const [name, dims] of Object.entries(PAGE_SIZES)) {
      if (dims[0] === w && dims[1] === h && name !== "letter") out.size = name;
    }

    const pgMar = el(sectPr, "pgMar");
    const margins: Record<string, number> = {};
    // Each value only when it differs from what the writer puts there unasked
    // -- 1440 twips a side, 720 to the header and the footer -- so a document
    // read before the distances were read reads the same. Schema.pageMargins()
    // fills the defaults back in for a viewer.
    for (const side of [...BOX_EDGES, "header", "footer"] as const) {
      const value = numAttr(pgMar, side);
      const fallback = side === "header" || side === "footer" ? 720 : 1440;
      if (value === null || value === fallback) continue;
      if (value < 0 && fallback === 720) this.note("/page", "layout-not-preserved"); // a distance from the paper's edge
      else margins[side] = points(value);
    }
    if (Object.keys(margins).length > 0) out.margins = margins;

    Object.assign(out, this.readBands(sectPr), pageDecoration(sectPr, document));
    const { columns } = parseColumns(sectPr);
    if (columns !== null) out.columns = columns;

    return Object.keys(out).length > 0 ? out : null;
  }

  /**
   * The section's headers and footers, by model key, in `Schema.PAGE_BANDS`
   * order: `header` / `footer` from the DEFAULT references, and (PHP 0.16.0)
   * `firstHeader` / `firstFooter` from the FIRST ones while `w:titlePg` is on,
   * `evenHeader` / `evenFooter` from the EVEN ones while settings turn on
   * `w:evenAndOddHeaders`. A switch that is off makes its references nothing,
   * as in Word.
   *
   * A variant that names the same part as the default is not repeated (the
   * writer references the default for page one when only one kind has a
   * first-page band). One with no part, or an empty part, while the default
   * has content, is `{"blocks": []}`: that page shows no header in Word, and
   * the model says so rather than letting a write-back put the default there.
   * Mirrors PHP `DocxReader::parseBands()`.
   */
  private readBands(sectPr: XmlNode): Record<string, unknown> {
    const titlePgEl = el(sectPr, "titlePg");
    const titlePg = titlePgEl !== undefined && toggleOn(at(titlePgEl, "val"));
    // A reference a section leaves out is inherited from the section before.
    for (const kind of ["header", "footer"] as const) {
      for (const type of ["default", "first", "even"]) {
        const own = this.bandTarget(sectPr, kind, type);
        if (own !== null) this.sectionTargets[kind]![type] = own;
      }
    }
    const found: Record<string, Record<string, unknown>> = {};
    for (const kind of ["header", "footer"] as const) {
      const def = this.sectionTargets[kind]!.default ?? null;
      const band = def !== null ? this.bandPartOnce(def, kind) : null;
      if (band !== null) found[kind] = band;
      for (const [type, on] of [
        ["first", titlePg],
        ["even", this.evenAndOddHeaders],
      ] as const) {
        if (!on) continue;
        const key = `${type}${kind === "header" ? "Header" : "Footer"}`;
        const target = this.sectionTargets[kind]![type] ?? null;
        if (target !== null && target === def) continue;
        let variant: Record<string, unknown> | null = target !== null ? this.bandPartOnce(target, key) : null;
        if (variant === null && band !== null) variant = { blocks: [] };
        if (variant !== null) found[key] = variant;
      }
    }

    const out: Record<string, unknown> = {};
    for (const key of Schema.PAGE_BANDS) {
      if (found[key] !== undefined) out[key] = found[key];
    }
    return out;
  }

  /**
   * The part name (`word/header1.xml`) a section's header or footer reference
   * of this type names, or null. The last reference of a type wins, as it
   * always has for the default; a reference with no type is the default.
   */
  private bandTarget(sectPr: XmlNode, kind: "header" | "footer", type: string): string | null {
    let partName: string | null = null;
    for (const node of sectPr.children) {
      if (node.name === `${kind}Reference` && (at(node, "type") ?? "default") === type) {
        const target = this.rels.get(at(node, "id") ?? "")?.target;
        partName = typeof target === "string" ? "word/" + target.replace(/\\/g, "/").replace(/^\/+/, "") : null;
      }
    }
    return partName;
  }

  /** `w:evenAndOddHeaders` in word/settings.xml: even pages have their own header and footer. */
  private evenAndOddHeaders = false;

  /** Whether the settings part the document's rels name turns on even/odd headers. A DOCTYPE leaves it off. */
  private readEvenAndOdd(): boolean {
    const relsXml = this.partText("word/_rels/document.xml.rels");
    const target = relsXml !== null ? relTargetOfType(relsXml, "settings") : null;
    if (target === null) return false;
    const name = target.startsWith("/") ? target.replace(/^\/+/, "") : "word/" + target.split("\\").join("/").replace(/^\/+/, "");
    const xml = this.partText(name);
    if (xml === null) return false;
    const node = el(parseXml(xml), "evenAndOddHeaders");
    return node !== undefined && toggleOn(at(node, "val"));
  }

  /** `readBandPart()`, once per part: one that several sections share is read once, and reported once for each key it is shown as. */
  private bandPartOnce(partName: string, key: string): Record<string, unknown> | null {
    let part = this.bandCache.get(partName);
    if (part === undefined) {
      const [unrepresented, noted] = [this.unrepresented, this.noted];
      [this.unrepresented, this.noted] = [[], new Map()];
      try {
        part = { band: this.readBandPart(partName), notes: this.unrepresented, told: new Set() };
      } finally {
        [this.unrepresented, this.noted] = [unrepresented, noted];
      }
      this.bandCache.set(partName, part);
    }
    if (!part.told.has(key)) for (const note of part.notes) this.report({ ...note, where: note.where === BAND ? `/page/${key}` : note.where });
    part.told.add(key);
    return part.band;
  }

  /**
   * One header or footer part as a band: left / center / right text with its field tokens
   * read back (`{page}`, `{date:yyyy-MM-dd}`, ...), or the `{blocks}` form when one line
   * cannot hold it. Null when the part is missing or holds nothing. Tab-separated segments
   * become left/center/right; a field that is a token becomes it and its cached result is
   * skipped, any other field keeps its cached result as text. Mirrors PHP `parseBandPart()`.
   */
  private readBandPart(partName: string): Record<string, unknown> | null {
    const xml = this.partText(partName);
    const root = xml ? parseXml(xml) : null;
    if (root === null) return null;

    const [images, extra] = bandOverflow(root);
    if ((images > 0 || extra > 0) && this.parts[partName]!.length <= PART_LIMIT) {
      return this.readBlocksBand(root, partName, images);
    }
    this.noteBand(images, extra, 0);
    const p = el(root, "p");
    if (!p) return null;

    const segments: string[] = [""];
    let firstRun: XmlNode | null = null;
    let field: string | false | null = null; // inside a complex field: its instruction so far
    const append = (s: string): void => {
      segments[segments.length - 1] += s;
    };
    const walk = (node: XmlNode): void => {
      for (const child of node.children) {
        const name = child.name;
        if (name === "fldSimple") {
          const token = fieldToken(at(child, "instr") ?? "");
          if (token !== "") append(token);
          else walk(child); // not a token: its cached result is the text
        } else if (name === "r") {
          firstRun ??= child;
          walk(child);
        } else if (name === "fldChar") {
          const type = at(child, "fldCharType");
          if (type === "begin") {
            field = "";
          } else if (type === "separate" && typeof field === "string") {
            const token = fieldToken(field);
            append(token);
            // A token's cached result ("1", the author) is skipped; any other
            // field's is its text, as in PHP's blocks band.
            field = token !== "" ? false : null;
          } else if (type === "end") {
            field = null;
          }
        } else if (name === "instrText" && typeof field === "string") {
          field += child.text;
        } else if (field === null && name === "t") {
          append(child.text);
        } else if (field === null && name === "tab") {
          segments.push("");
        } else if (name === "hyperlink" || name === "smartTag") {
          walk(child);
        } else if (name === "AlternateContent") {
          // One branch, never both; one the reader cannot choose is read as its first
          // choice, and reported; an empty one loses nothing.
          let taken = branch(child);
          if (taken === null) {
            taken = el(child, "Choice") ?? null;
            if (taken !== null) this.note(BAND, "shape");
          }
          if (taken !== null) walk(taken);
        }
      }
    };
    walk(p);

    this.place = { ...NO_PLACE, style: styleIdOf(p) };
    let slots: Record<string, string>;
    if (segments.length === 1) {
      const align = this.alignOf(el(p, "pPr"));
      const slot = align === "center" || align === "right" ? align : "left";
      slots = { [slot]: segments[0] ?? "" };
    } else if (segments.length === 2) {
      slots = { left: segments[0] ?? "", right: segments[1] ?? "" };
    } else {
      slots = { left: segments[0] ?? "", center: segments[1] ?? "", right: segments.slice(2).join(" ") };
    }

    const band: Record<string, unknown> = {};
    for (const slot of ["left", "center", "right"]) {
      if ((slots[slot] ?? "") !== "") band[slot] = slots[slot];
    }
    if (Object.keys(band).length === 0) return null;

    const rPr = el(firstRun ?? undefined, "rPr");
    const look = this.runLook(rPr);
    if (look !== null) {
      const { is } = look;
      const size = is.sz ?? StyleSheet.SIZE;
      if (size !== 18) band.size = size / 2;
      if (is.color !== "6B7280") band.color = `#${is.color || "000000"}`;
      if (is.b || is.i || is.caps || is.smallCaps || (is.u ?? "none") !== "none" || (is.font ?? StyleSheet.FONT) !== this.defaultFont) {
        this.note(BAND, "run-style-dropped"); // a line of text, a size and a colour: nothing else
      }
      return band;
    }
    const sz = Number(at(el(rPr, "sz"), "val"));
    if (Number.isInteger(sz) && at(el(rPr, "sz"), "val") !== undefined && sz !== 18 && sz > 0) band.size = sz / 2;
    const color = (at(el(rPr, "color"), "val") ?? "").toUpperCase();
    if (/^[0-9A-F]{6}$/.test(color) && color !== "6B7280") band.color = "#" + color;

    return band;
  }

  /**
   * A header or footer as `{blocks: [...]}` (last-word#6), read by the body's own block
   * reader against the part's OWN relationships. What even blocks cannot hold is still
   * reported: pictures that did not become image blocks as `image`, charts as `chart`. A
   * page break is dropped: it means nothing in a running header.
   */
  private readBlocksBand(root: XmlNode, partName: string, pictures: number): Record<string, unknown> | null {
    const rels = this.rels;
    const slash = partName.lastIndexOf("/") + 1;
    this.rels = this.loadRels(`${partName.slice(0, slash)}_rels/${partName.slice(slash)}.rels`);
    this.inBand = true;
    this.shapeWhere = BAND;
    if (this.sheet !== null) this.indexSiblings(root);
    const count = { images: 0, charts: 0 };
    let blocks: Block[];
    try {
      // Its tracked changes are accepted here; the empty paragraph a deleted mark joined is the container's own.
      blocks = bandBlocksOnly(Revisions.accepted(this.parseBlocks(root, {})), count).filter((block) => !(block.type === "paragraph" && block.runs.length === 0));
    } finally {
      this.rels = rels;
      this.inBand = false;
      this.shapeWhere = "/blocks";
    }
    this.noteBand(Math.max(0, pictures - count.images - count.charts), 0, count.charts);
    return blocks.length === 0 ? null : { blocks };
  }

  /** What a header or footer held that the model could not (last-word#5). */
  private noteBand(images: number, blocks: number, charts: number): void {
    for (const [kind, count] of [["image", images], ["nested-block", blocks], ["chart", charts]] as const) {
      if (count > 0) this.report({ where: BAND, kind, count });
    }
  }

  // ── Parts / metadata ─────────────────────────────────────────────────────

  private partText(name: string): string | null {
    const part = this.source?.read(name) ?? null;
    return part ? decodePart(part) : null;
  }

  private readTitle(): string | null {
    return this.readCoreElement("title");
  }

  /**
   * One Dublin Core element's text from docProps/core.xml (`title`,
   * `creator`), or null when the part is missing, declares a DOCTYPE, or has
   * no such element. (An empty title still reads as "", as it always has here.)
   */
  private readCoreElement(localName: string): string | null {
    const xml = this.partText("docProps/core.xml");
    if (!xml) return null;
    const node = el(parseXml(xml), localName);
    return node ? node.text : null;
  }

  private loadRels(name: string): Map<string, RelInfo> {
    const out = new Map<string, RelInfo>();
    const xml = this.partText(name);
    if (!xml) return out;
    const root = parseXml(xml);
    for (const rel of els(root, "Relationship")) {
      const id = at(rel, "Id");
      const target = at(rel, "Target");
      if (!id || !target) continue;
      out.set(id, { target, external: at(rel, "TargetMode") === "External" });
    }
    return out;
  }

  /**
   * The footnotes part the document's `footnotes` relationship names, and its
   * own relationships. Sized by the archive's own limits, as document.xml is; a
   * part declaring a DOCTYPE is not read, and its references then read as
   * nothing. Mirrors PHP `DocxReader::loadFootnotes()`.
   */
  private loadFootnotes(): void {
    this.footnoteNodes = new Map();
    this.footnoteRels = new Map();
    this.footnotesRoot = null;
    const part = this.relatedPart("footnotes");
    if (part === null) return;
    const { name, root } = part;
    this.footnotesRoot = root;
    for (const node of root.children) {
      const type = at(node, "type");
      if (node.name === "footnote" && (type === undefined || type === "normal")) {
        const id = at(node, "id");
        if (id !== undefined && !this.footnoteNodes.has(id)) this.footnoteNodes.set(id, node);
      }
    }

    const relsName = `word/_rels/${name.split("/").pop()}.rels`;
    const partRels = this.partText(relsName);
    this.footnoteRels = partRels !== null ? this.loadRels(relsName) : new Map();
  }

  /** The document's comments part and what extends it, or null without one. Read as the footnotes part is. */
  private loadComments(): DocxComments | null {
    const part = this.relatedPart("comments");
    return part === null ? null : new DocxComments(part.root, this.relatedPart("commentsExtended")?.root ?? null);
  }

  /** The part the document's relationship of this type names, parsed, or null. */
  private relatedPart(type: string): { name: string; root: XmlNode } | null {
    const relsXml = this.partText("word/_rels/document.xml.rels");
    const target = relsXml !== null ? relTargetOfType(relsXml, type) : null;
    if (target === null) return null;
    const name = target.startsWith("/")
      ? target.replace(/^\/+/, "")
      : "word/" + target.split("\\").join("/").replace(/^\/+/, "");
    const xml = this.partText(name);
    const root = xml === null ? null : parseXml(xml);
    return root ? { name, root } : null;
  }

  /** The comments a run read from this w:r carries: body text only. */
  private commentsOf(r: XmlNode): Pick<Run, "comments"> {
    const ids = this.inBand || this.inFootnote || this.inTextBox ? null : (this.comments?.idsFor(r) ?? null);
    return ids === null ? {} : { comments: ids };
  }

  /**
   * The model run for a `w:footnoteReference`: `{text: "", footnote: {blocks}}`,
   * its blocks read by the body's own block reader against the footnotes
   * part's relationships. Null -- nothing in the model -- for a reference inside
   * another footnote, a header or a footer (Word allows none), for an id with no
   * footnote, and for a footnote with no content.
   */
  private footnoteRun(id: string): Run | null {
    const node = this.footnoteNodes.get(id);
    if (this.inFootnote || this.inBand || node === undefined) return null;
    if (!this.footnoteCache.has(id)) {
      const rels = this.rels;
      this.rels = this.footnoteRels;
      const inTextBox = this.inTextBox;
      this.inTextBox = false;
      this.inFootnote = true;
      const leave = this.enter("FootnoteText");
      try {
        // Without the content-free paragraphs, as PHP reads every container:
        // the writer puts the mark in a paragraph of its own before a note that
        // opens with a table, and closes one that ends with a table with an
        // empty one, and neither is the author's.
        const read = this.revisions.aside(true, () => this.parseBlocks(node, {}));
        const blocks = this.preserving ? read : Revisions.accepted(read);
        // One a deleted mark joins is where that joining stops, so it stays while the mark does.
        this.footnoteCache.set(id, { blocks: blocks.filter((block, i) => !isEmptyParagraph(block) || (blocks[i - 1] as Any)?.revision?.delete !== undefined), repeat: null });
      } finally {
        leave();
        this.rels = rels;
        this.inFootnote = false;
        this.inTextBox = inTextBox;
      }
    }
    const note = this.footnoteCache.get(id)!;
    if (note.blocks.length === 0) return null;
    if (note.repeat === null) {
      // The first mark keeps the note's tracked changes. Every other holds it with them
      // accepted, so writing the document back does not make each change twice.
      const { blocks, changes } = acceptedBlocks(note.blocks);
      note.repeat = { blocks: changes === 0 ? note.blocks : blocks.filter((block) => !isEmptyParagraph(block)), changes };
      this.footnoteOf.set(note.blocks, { note, changes: 0 });
      return { text: "", footnote: { blocks: note.blocks } };
    }
    if (note.repeat.blocks.length === 0) return null;
    const own = this.repeats.again(note.repeat.blocks);
    if (own === null) {
      this.note("/blocks", "layout-not-preserved"); // more than the model may repeat: its mark goes
      return null;
    }
    this.revisions.unkept += note.repeat.changes;
    this.footnoteOf.set(own, { note, changes: note.repeat.changes });
    return { text: "", footnote: { blocks: own } };
  }

  private loadNumbering(): Map<string, boolean> {
    const out = new Map<string, boolean>();
    this.levels = new Map();
    const xml = this.partText("word/numbering.xml");
    if (!xml) return out;
    const root = parseXml(xml);
    const abstractOrdered = new Map<string, boolean>();
    const abstractLevels = new Map<string, Map<string, ParagraphLook>>();
    for (const abs of els(root, "abstractNum")) {
      const id = at(abs, "abstractNumId") ?? "";
      const lvl0 = els(abs, "lvl").find((l) => at(l, "ilvl") === "0") ?? el(abs, "lvl");
      const fmt = at(el(lvl0, "numFmt"), "val") ?? "bullet";
      abstractOrdered.set(id, ORDERED_NUM_FMTS.includes(fmt));
      const levels = new Map<string, ParagraphLook>();
      for (const lvl of els(abs, "lvl")) {
        const ilvl = at(lvl, "ilvl") ?? "";
        if (/^[0-5]$/.test(ilvl) && !levels.has(ilvl)) levels.set(ilvl, StyleSheet.pPr(el(lvl, "pPr")));
      }
      abstractLevels.set(id, levels);
    }
    for (const num of els(root, "num")) {
      const numId = at(num, "numId") ?? "";
      const absId = at(el(num, "abstractNumId"), "val") ?? "";
      out.set(numId, abstractOrdered.get(absId) ?? false);
      this.levels.set(numId, abstractLevels.get(absId) ?? new Map());
    }
    return out;
  }

  // ── Body walking ─────────────────────────────────────────────────────────

  /**
   * The children of a block container (w:body, w:tc, w:sdtContent, a header ...) as model
   * blocks, consecutive list, code and quote paragraphs grouped. Mirrors PHP
   * `parseBlockContainer()`.
   */
  private parseBlocks(container: XmlNode, ctx: WalkCtx): Block[] {
    const blocks: Block[] = [];
    let listBuf: FlatListItem[] = [];
    let codeBuf: string[] | null = null;
    let codeLang: string | null = null;
    let quoteBuf: Block[] | null = null;

    const flushList = (): void => {
      if (listBuf.length > 0) {
        append(blocks, this.buildLists(listBuf));
        listBuf = [];
      }
    };
    const flushCode = (): void => {
      if (codeBuf !== null) {
        const block: Any = { type: "code" };
        if (codeLang !== null) block.language = codeLang;
        block.text = codeBuf.join("\n");
        blocks.push(block as Block);
        codeBuf = null;
        codeLang = null;
      }
    };
    const flushQuote = (): void => {
      if (quoteBuf !== null) {
        blocks.push({ type: "quote", blocks: quoteBuf });
        quoteBuf = null;
      }
    };
    const flushAll = (): void => {
      flushList();
      flushCode();
      flushQuote();
    };

    let sectionEnded = false;
    /** The block count just after a section ended: what follows opens the next one. */
    let sectionStart = -1;
    const endSection = (): void => {
      flushAll();
      this.endSection(blocks);
      sectionEnded = false;
      sectionStart = blocks.length;
    };
    // Inside a table of contents: the child and the element that end it. Its paragraphs are
    // Word's cached entries, which the toc block regenerates, so they are skipped.
    let tocUntil: { index: number; end: XmlNode } | null = null;
    const children = this.blockChildren(container);
    let joining = false; // the paragraph before this one has a deleted mark
    for (const [index, node] of children.entries()) {
      if (sectionEnded) endSection();
      // After this paragraph, whatever it turns out to hold.
      sectionEnded = ctx.topLevel === true && node.name === "p" && el(el(node, "pPr"), "sectPr") !== undefined;
      if (tocUntil !== null) {
        if (index < tocUntil.index) continue;
        append(blocks, this.paragraphPart(node, tocUntil.end, false));
        tocUntil = null;
        continue;
      }
      const toc = node.name === "p" && !this.inBand && !this.inFootnote ? tocStart(node) : null;
      if (toc !== null) {
        // A TOC becomes a toc block only where the model can hold one, and only when its end
        // is found. Anything else reads as its text.
        const close = ctx.topLevel === true && this.tocCount < Schema.MAX_TOCS && this.tocScans++ < MAX_TOC_SCANS ? tocClose(children, index, toc.begin) : null;
        if (close === null) this.note("/blocks", "structure-not-recovered");
        else {
          flushAll();
          append(blocks, this.paragraphPart(node, toc.begin, true));
          blocks.push({ type: "toc", ...(toc.levels !== Schema.TOC_LEVELS_DEFAULT ? { levels: toc.levels } : {}) });
          this.tocCount++;
          if (close.index === index) append(blocks, this.paragraphPart(node, close.end, false));
          else tocUntil = close;
          continue;
        }
      }
      if (MOVE_RANGES.includes(node.name)) {
        this.revisions.moveRange(node); // a range marker between paragraphs
        continue;
      }
      if (node.name === "tbl") {
        flushAll();
        // Drop the pad the writer puts BETWEEN adjacent tables — the one that stops Word
        // merging them. Deliberately narrow: only an empty paragraph sandwiched between
        // two tables goes, so a blank line an author wrote still survives the read.
        if (blocks.length >= 2 && this.isBlank(blocks[blocks.length - 1]) && blocks[blocks.length - 2]!.type === "table") {
          blocks.pop();
        }
        blocks.push(this.parseTable(node, { ...ctx, topLevel: false }));
        continue;
      }
      if (node.name === "sdt") {
        flushAll();
        append(blocks, this.parseTaggedSdt(node));
        continue;
      }
      if (node.name === "AlternateContent") {
        // A choice the reader does not understand, with no fallback: its text.
        flushAll();
        append(blocks, this.textOfMarkup(node));
        continue;
      }

      const p = this.parseParagraph(node, ctx.insideQuote === true);
      const joined = joining;
      joining = p.revision?.delete !== undefined;
      // A paragraph that only carries a section break is not the author's.
      if (sectionEnded && p.runs.length === 0 && p.images.length === 0 && !p.pageBreak && p.numPr === null && !p.bottomBorder) continue;

      const isCode = CODE_STYLE.test(p.style);
      const isQuote = QUOTE_STYLE.test(p.style) && !ctx.insideQuote;
      // A column break is a block only where the model can hold one: a body paragraph or
      // heading at the top level, in a section with columns. Anywhere else it stays the
      // newline it reads as, so the words either side stay apart, and is reported.
      const split = p.segments !== null && ctx.topLevel === true && this.sectionColumns > 1 && p.numPr === null && !isCode && !isQuote;
      if (p.segments !== null && !split) this.note("/blocks", "layout-not-preserved", p.segments.length - 1);

      if (p.leading.length > 0) {
        flushAll();
        append(blocks, p.leading);
      }
      if (p.breakBefore && (p.numPr !== null || isCode || isQuote)) this.note(this.shapeWhere, "layout-not-preserved"); // nothing breaks inside a list, code or a quote
      if (p.numPr !== null) {
        flushCode();
        flushQuote();
        const { format, ...mark } = p.revision ?? {};
        if (format !== undefined) this.revisions.unkept++; // a list item has no paragraph formatting to change
        const marked = Object.keys(mark).length;
        const kept = marked > 0 && (!this.preserving || Revisions.hasText(p)); // an empty item's mark is accepted
        if (!kept) this.revisions.unkept += marked;
        listBuf.push({ ...p.numPr, runs: p.runs, props: p.props, revision: kept ? mark : null });
        continue;
      }
      // Code: the SDT-less tolerance path — a bare style, or PHP last-word ≤0.1.x output,
      // which kept the language in an invisible `LastWordCode_{lang}` bookmark.
      if (isCode) {
        flushList();
        flushQuote();
        if (codeBuf === null) {
          codeBuf = [];
          codeLang = p.codeLanguage;
        }
        const line = this.codeText(p);
        if (joined && codeBuf.length > 0) codeBuf[codeBuf.length - 1] += line;
        else codeBuf.push(line);
        continue;
      }
      if (isQuote) {
        flushList();
        flushCode();
        append((quoteBuf ??= []), this.paragraphBlocks(p));
        continue;
      }
      flushAll();
      if (joined && this.inBand && p.runs.length === 0 && p.images.length === 0 && !p.bottomBorder && p.revision === null) {
        blocks.push({ type: "paragraph", runs: [], ...p.props } as Block); // where the joining stops
      }
      if (p.breakBefore) {
        // A page break block, where the model takes one and there is not one already.
        if (ctx.topLevel !== true || this.inBand || this.inFootnote || this.inTextBox) this.note(this.shapeWhere, "layout-not-preserved");
        else if ((blocks[blocks.length - 1]?.type ?? "pageBreak") !== "pageBreak" && (plainText(p.runs) !== "" || p.images.length > 0)) blocks.push({ type: "pageBreak" });
      }
      if (split) {
        // The paragraph between breaks, each break a block; its pictures and any page break
        // follow, as for a paragraph that does not split.
        // The paragraph's mark ends the last piece, so its revision goes there.
        const last = p.segments!.length - 1;
        p.segments!.forEach((runs, k) => {
          if (k > 0) blocks.push({ type: "columnBreak" } as Block);
          if (runs.length > 0) append(blocks, this.paragraphBlocks({ ...p, runs, images: [], pageBreak: false, revision: k === last ? p.revision : null }));
          else if (k === last) this.dropRevision(p);
        });
        append(blocks, p.images);
        if (p.pageBreak) blocks.push({ type: "pageBreak" });
        continue;
      }
      append(blocks, this.paragraphBlocks(p));
    }
    // The paragraph the writer closes an empty last section with is not the author's.
    flushAll();
    if (!sectionEnded && blocks.length === sectionStart + 1 && this.isBlank(blocks[sectionStart])) blocks.pop();
    if (sectionEnded) endSection();
    return blocks;
  }

  /** What one paragraph that is not a list item or code becomes: itself, its pictures, its page break. */
  private paragraphBlocks(p: Paragraph): Block[] {
    const text = plainText(p.runs);
    const shown = hasContent(p.runs);
    const bare = !shown && p.images.length === 0;
    // A paragraph with nothing to show carries no revision: its mark's insertion is accepted.
    // A read that accepts them all joins the paragraph by its mark, whatever its runs are.
    const kept = p.revision !== null && (text !== "" || ((shown || p.images.length === 0) && (this.preserving ? Revisions.hasText(p) : p.runs.length > 0)));
    if (!kept) this.dropRevision(p);
    const revision = kept ? { revision: p.revision } : {};
    if (bare && p.pageBreak) return [{ type: "pageBreak" }];
    const blocks: Block[] = [];
    if (p.level !== null && (text !== "" || p.runs.length === 0)) {
      blocks.push({ type: "heading", level: p.level, runs: p.runs, ...p.props, ...revision } as Block);
    } else if (bare && p.bottomBorder && p.runs.length === 0) {
      return [{ type: "hr" }];
    } else if (bare && p.runs.length === 0 && p.revision?.delete !== undefined) {
      return []; // an empty paragraph whose mark is deleted is gone
    } else if (shown || (p.images.length === 0 && (p.runs.length > 0 || !(p.drawn || this.inBand)))) {
      // In a header or footer an empty paragraph is the container's own, as in PHP.
      const block = { type: "paragraph", runs: p.runs, ...p.props, ...revision } as Block;
      if (p.blank && !kept) this.blanks.add(block);
      blocks.push(block);
    }
    append(blocks, p.images);
    if (p.pageBreak) blocks.push({ type: "pageBreak" });
    return blocks;
  }

  /**
   * What a paragraph holds before (or after) the element `end` -- the text around a TOC -- as
   * the blocks it reads as: a paragraph, its pictures and its page break, or nothing when
   * there is none of them.
   */
  private paragraphPart(p: XmlNode, end: XmlNode, before: boolean): Block[] {
    const read = this.parseParagraph(this.partAround(p, end, before), false, true);
    if (read.segments !== null) this.note("/blocks", "layout-not-preserved", read.segments.length - 1);
    // A comment's point or a bookmark has no text, and is something all the same.
    if (read.runs.length === 0 && read.images.length === 0 && !read.pageBreak) {
      this.dropRevision(read);
      return [];
    }
    return this.paragraphBlocks({ ...read, level: null });
  }

  /**
   * An element's copy with what it holds before (or after) `end`, which is somewhere inside
   * it: cut through every wrapper and run on the way, each keeping its properties. The
   * paragraph's mark, and what was changed about it, goes with the part after.
   */
  private partAround(node: XmlNode, end: XmlNode, before: boolean): XmlNode {
    const at = node.children.findIndex((child) => child === end || holds(child, end));
    const kept = node.children.filter((child, i) => (before ? i < at : i > at || (i < at && PROPERTIES.includes(child.name))));
    const cut = node.children[at]!;
    if (cut !== end) kept.splice(before ? kept.length : kept.length - (node.children.length - 1 - at), 0, this.partAround(cut, end, before));
    const part = { ...node, children: before && node.name === "p" ? kept.map(withoutMark) : kept };
    if (node.name === "r") this.comments?.partOf(part, node);
    return part;
  }

  /**
   * A block container's children, through w:customXml, unknown w:sdt and any other wrapper,
   * so wrapped content degrades instead of vanishing. The sdts tagged as this package's
   * code and quote are returned as they are, and an `mc:AlternateContent` as the one
   * branch the reader takes, or itself when it can take none.
   */
  private blockChildren(container: XmlNode): XmlNode[] {
    const out: XmlNode[] = [];
    for (const node of container.children) {
      switch (node.name) {
        case "p":
        case "tbl":
          out.push(node);
          break;
        case "sdt": {
          const content = el(node, "sdtContent");
          if (lastWordTag(node) !== null) out.push(node);
          else if (content) append(out, this.blockChildren(content));
          break;
        }
        case "AlternateContent": {
          const taken = branch(node);
          if (taken !== null) append(out, this.blockChildren(taken));
          else out.push(node);
          break;
        }
        case "moveFromRangeStart":
        case "moveFromRangeEnd":
        case "moveToRangeStart":
        case "moveToRangeEnd":
          if (this.preserving) out.push(node); // a move range may open in one paragraph and close between two others
          break;
        case "tcPr":
        case "sectPr":
        case "sdtPr":
        case "bookmarkStart":
        case "bookmarkEnd":
        case "proofErr":
        case "del":
        case "moveFrom":
          break;
        default:
          append(out, this.blockChildren(node));
      }
    }
    return out;
  }

  /** A `lastword:`-tagged sdt as the code or quote block it carries. */
  private parseTaggedSdt(sdt: XmlNode): Block[] {
    const tag = lastWordTag(sdt)!;
    const content = el(sdt, "sdtContent");
    if (!content) return [];
    if (tag === SDT_TAG_QUOTE) {
      const leave = this.enter("Quote", false, this.cellStyle);
      try {
        return [{ type: "quote", blocks: this.parseBlocks(content, { insideQuote: true }) }];
      } finally {
        leave();
      }
    }
    const block: Any = { type: "code" };
    if (tag.length > SDT_TAG_CODE.length + 1) block.language = tag.slice(SDT_TAG_CODE.length + 1);
    let joined = false;
    const lines: string[] = [];
    for (const node of els(content, "p")) {
      const p = this.parseParagraph(node);
      const line = this.codeText(p);
      if (joined) lines[lines.length - 1] += line;
      else lines.push(line);
      joined = p.revision?.delete !== undefined;
    }
    block.text = lines.join("\n");
    return [block as Block];
  }

  /** A paragraph as a line of code: its text alone, every revision accepted. A footnote's mark is not in it, so the next mark is the one that shows the footnote whole. */
  private codeText(p: Paragraph): string {
    const runs = p.runs.map((run) => {
      if (!isNoteRun(run)) return run;
      const { footnote, ...mark } = run;
      const shown = this.footnoteOf.get(footnote!.blocks);
      if (shown?.note.blocks === footnote!.blocks) shown.note.repeat = null;
      else this.revisions.unkept -= shown?.changes ?? 0;
      return mark;
    });
    return plainText(this.preserving ? this.revisions.flatten(runs, p.revision) : runs);
  }

  /** A paragraph's own revision; in a read that accepts them, only that its mark is deleted. */
  private paragraphRevision(pPr: XmlNode | undefined): Revision | null {
    if (this.preserving) return this.revisions.ofParagraph(pPr, (old) => this.styledParagraph(paragraphPropsFrom(old), old, true));
    if (!markDeleted(pPr)) return null;
    if (!this.inBand && !this.inTextBox) this.marksGone = true; // those two are accepted as they are read
    return ACCEPTED_MARK;
  }

  /** A paragraph's own revision with nothing in the model to be about: accepted, and counted by a read that keeps them. */
  private dropRevision(p: Paragraph): void {
    if (this.preserving) this.revisions.unkept += Object.keys(p.revision ?? {}).length;
  }

  // ── Reports ──────────────────────────────────────────────────────────────

  /** One more of a report kind at a place: counts only, never document text. */
  private note(where: string, kind: UnrepresentedKind, count = 1): void {
    const known = this.noted.get(noteKey({ where, kind }));
    if (known !== undefined) known.count += count;
    else this.report({ where, kind, count });
  }

  /** A report of its own, whatever else was reported at its place. */
  private report(note: UnrepresentedNote): void {
    this.unrepresented.push(note);
    if (!this.noted.has(noteKey(note))) this.noted.set(noteKey(note), note);
  }

  /** Formatting as the model holds it: a colour, a size or a border it does not take goes, and is counted. */
  private sound<T extends Record<string, unknown>>(props: T): T {
    let dropped = 0;
    const out: Record<string, unknown> = { ...props };
    for (const [key, value] of Object.entries(props)) {
      if (key === "borders") {
        const clean = cleanBorders(value as Record<string, unknown>);
        out.borders = clean.borders;
        dropped += clean.dropped;
      } else if ((HEX_KEYS.includes(key) && !HEX.test(value as string)) || (POSITIVE_KEYS.includes(key) && !((value as number) > 0))) {
        delete out[key];
        dropped++;
      }
    }
    if (dropped > 0) this.note(this.shapeWhere, "format-approximated", dropped);
    return out as T;
  }

  /**
   * Markup the reader will not interpret, as the text in it: one paragraph per `w:p` that
   * holds text, in document order, from one branch only. Reported as a `shape` the model
   * did not keep, unless it holds nothing at all.
   */
  private textOfMarkup(alternate: XmlNode): Block[] {
    if (alternate.children.length > 0) this.note(this.shapeWhere, "shape");
    const texts = new Map<XmlNode | null, string>();
    const walk = (node: XmlNode, paragraph: XmlNode | null): void => {
      if (node.name === "AlternateContent") {
        // One branch of every one, its fallback, else its first choice: no text twice.
        const taken = node.children.find((c) => c.name === "Fallback") ?? node.children[0];
        if (taken !== undefined) walk(taken, paragraph);
        return;
      }
      if (node.name === "t" && node.ns === NS_W) {
        texts.set(paragraph, (texts.get(paragraph) ?? "") + textOf(node));
        return;
      }
      const inside = node.name === "p" && node.ns === NS_W ? node : paragraph;
      for (const child of node.children) walk(child, inside);
    };
    walk(alternate, null);
    return [...texts.values()].filter((text) => text !== "").map((text) => ({ type: "paragraph", runs: [{ text }] }) as Block);
  }

  /**
   * A shape the reader met, as the blocks it becomes where it is: the shape, then whatever its
   * box could not hold. Where the model holds no shape -- inside another text box, in a
   * footnote, past the cap -- it is its text alone, and reported. Mirrors PHP `readShape()`.
   */
  private readShape({ shape, content, notes }: ReadShape): Block[] {
    const holds = !this.inTextBox && !this.inFootnote && this.shapeCount < Shapes.MAX_SHAPES;
    const blocks = content !== null ? this.readTextBox(content, shape) : [];
    if (!holds) {
      this.note(this.shapeWhere, "shape");
      return blocks; // the outer box takes anything it spilled
    }
    this.shapeCount++;
    for (const kind of new Set(notes)) this.note(this.shapeWhere, kind);
    const spill = this.boxSpill;
    this.boxSpill = [];
    if (content === null) return [shape, ...spill];
    if (Shapes.isLine(shape)) {
      asBox(shape);
      this.note(this.shapeWhere, "format-approximated");
    }
    const [kept, over] = Shapes.fit(blocks);
    if (over.length > 0) this.note(this.shapeWhere, "layout-not-preserved");
    shape.blocks = kept;
    return [shape, ...over, ...spill];
  }

  /**
   * A text box's `w:txbxContent` as blocks, its tables against the box's inner width, with no
   * bookmark or footnote kept in it. A shape inside it is read as its text.
   */
  private readTextBox(content: XmlNode, shape: Any): Block[] {
    const [inside, width] = [this.inTextBox, this.contentWidth];
    // Accepted: a text box carries none.
    if (this.options.preserveTrackedChanges === true && !inside) this.revisions.unkept += revisionElements(content);
    this.inTextBox = true;
    this.contentWidth = innerTwips(shape);
    const leave = this.enter("Normal");
    try {
      // Without the empty paragraphs, as a footnote is read: the writer closes a box with one.
      return Shapes.flatten(Revisions.accepted(this.revisions.aside(false, () => this.parseBlocks(content, {})))).filter((block) => !isEmptyParagraph(block));
    } finally {
      leave();
      [this.inTextBox, this.contentWidth] = [inside, width];
    }
  }

  // ── Paragraphs ───────────────────────────────────────────────────────────

  /** `plain`: only what is left of a paragraph round something else is wanted, as an ordinary one. */
  private parseParagraph(p: XmlNode, insideQuote = false, plain = false): Paragraph {
    const pPr = el(p, "pPr");
    const { is, level, numPr } = this.enterParagraph(p, insideQuote, plain);
    const style = styleIdOf(p) ?? "";

    // Field markup that does not balance inside the paragraph is not tracked at all: it reads
    // as its text, and says so.
    const fieldsOff = !this.inBand && !fieldsBalance(p);
    if (fieldsOff) this.note("/blocks", "structure-not-recovered");
    const state: ParagraphState = { pageBreak: false, drawn: false, images: [], leading: [], seenText: false, field: null, fields: [], fieldsOff, fieldOverflow: 0, afterMark: false };
    const segments: Run[][] = [[]];
    const revision = this.paragraphRevision(pPr); // before its runs: the order ids are read in
    const read = this.parseInline(p, undefined, state);
    // A field still capturing at the paragraph's end: its text, as text.
    for (const open of state.fields) if (open.token !== null && open.text !== "") read.push({ text: open.text });
    const pieces = resolveBookmarks(read).map((piece) => {
      const { [COLUMN_BREAK]: breaks, ...run } = piece;
      if (breaks) segments.push([]);
      else segments[segments.length - 1]!.push(run);
      return run as Run;
    });
    const direct = this.sound(paragraphPropsFrom(pPr));
    // An empty paragraph where they are dropped stays as empty as it says it is.
    const props = pieces.length === 0 && (this.inFootnote || this.inTextBox || this.inBand) ? direct : this.sound(this.styledParagraph(direct, pPr));
    const text = plainText(pieces);
    if (is.tabs && text.includes("\t")) this.paraLost.add("layout-not-preserved"); // tab stops: Word's own are used
    if (phpTrim(text) !== "") for (const kind of this.paraLost) this.note(this.shapeWhere, kind);
    this.paraLost = new Set();
    return {
      style,
      props,
      blank: pieces.length === 0 && Object.keys(direct).length === 0,
      level,
      numPr,
      breakBefore: is.pageBreakBefore ?? false,
      bottomBorder: el(el(pPr, "pBdr"), "bottom") !== undefined,
      codeLanguage: legacyBookmarkLanguage(p),
      runs: mergeRuns(pieces),
      segments: segments.length > 1 ? segments.map(mergeRuns) : null,
      images: state.images,
      drawn: state.drawn,
      leading: state.leading,
      pageBreak: state.pageBreak,
      revision,
    };
  }

  // ── Runs ─────────────────────────────────────────────────────────────────

  /**
   * The runs of a paragraph-like container, through hyperlinks, insertions and any wrapper
   * the reader does not know, so their text degrades instead of dropping. Pictures and the
   * rest of what is not text go to `state`. Mirrors PHP `parseInlineContainer()`.
   */
  private parseInline(container: XmlNode, link: string | undefined, state: ParagraphState): Piece[] {
    const runs: Piece[] = [];
    for (const child of container.children) {
      switch (child.name) {
        case "r":
          // A list: one w:r holding text AND a footnote reference (another
          // producer's spelling) is two runs in the model.
          append(runs, this.parseRun(child, link, state));
          break;
        case "hyperlink": {
          const rel = this.rels.get(at(child, "id") ?? "");
          const anchor = at(child, "anchor");
          const url = rel?.external ? rel.target : anchor ? `#${anchor}` : undefined;
          append(runs, this.parseInline(child, url ?? link, state));
          break;
        }
        case "fldSimple": {
          const token = fieldToken(at(child, "instr") ?? "");
          const live = this.preserving && !this.revisions.deleted;
          const inner = this.parseInline(child, link, state);
          if (token === "") {
            append(runs, inner);
            break;
          }
          if (!this.inBand) {
            // In body text an allow-listed field is a field run, its cached result the text.
            const notes = inner.filter(isNoteRun); // a field shows text: a footnote mark in it goes after it
            const shown = inner.filter((piece) => {
              if (piece[BOOKMARK] !== undefined || isNoteRun(piece)) return false;
              if (!live || !Revisions.isGone(piece)) return true;
              this.revisions.unkept++; // deleted text in a live field's result: the field shows what is left
              return false;
            });
            const { [COLUMN_BREAK]: _column, comments: _comments, ...own } = shown[0] ?? { text: "", ...(this.preserving ? this.revisions.current(false) : {}) };
            // One run for all of them, so it is in every range any of them is in.
            const ids = [...new Set(shown.flatMap((piece) => piece.comments ?? []))];
            runs.push(this.fieldRun({ ...own, text: plainText(shown), ...(ids.length > 0 ? { comments: ids } : {}), field: own.field ?? token }));
            append(runs, notes);
            state.seenText = true;
            break;
          }
          // The cached result's formatting, the field's token as text.
          const { [COLUMN_BREAK]: _break, ...first } = inner[0] ?? { text: "" };
          runs.push({ ...first, text: token });
          state.seenText = true;
          break;
        }
        case "AlternateContent": {
          const taken = this.mcDepth < MAX_MC_DEPTH ? branch(child) : null;
          if (taken === null) {
            append(state.images, this.textOfMarkup(child));
            break;
          }
          this.mcDepth++;
          try {
            append(runs, this.parseInline(taken, link, state));
          } finally {
            this.mcDepth--;
          }
          break;
        }
        case "ins":
        case "moveTo":
        case "del":
        case "moveFrom":
          if (this.preserving) append(runs, this.revisions.within(child, () => this.parseInline(child, link, state)));
          // Accepted: a deletion's text is dropped, a move's source too (its text is at its destination).
          else if (child.name === "ins" || child.name === "moveTo") append(runs, this.parseInline(child, link, state));
          else append(runs, this.bookmarksIn(child)); // the removed text's bookmark stays as a point
          break;
        case "moveFromRangeStart":
        case "moveFromRangeEnd":
        case "moveToRangeStart":
        case "moveToRangeEnd":
          if (this.preserving) this.revisions.moveRange(child);
          break;
        case "pPr":
        case "sdtPr":
        case "proofErr":
        case "commentRangeStart":
        case "commentRangeEnd":
          break;
        case "bookmarkStart":
        case "bookmarkEnd":
          append(runs, this.bookmarkMark(child));
          break;
        default:
          append(runs, this.parseInline(child, link, state));
      }
    }
    return runs;
  }

  /** Bookmark markers inside removed text, in document order; never descend into a run's drawing/text box. */
  private bookmarksIn(container: XmlNode): Piece[] {
    const markers: Piece[] = [];
    const pending = [...container.children].reverse();
    while (pending.length > 0) {
      const node = pending.pop()!;
      if (node.name === "r") continue;
      if (node.name === "bookmarkStart" || node.name === "bookmarkEnd") append(markers, this.bookmarkMark(node));
      else for (let i = node.children.length - 1; i >= 0; i--) pending.push(node.children[i]!);
    }
    return markers;
  }

  /**
   * A body bookmark's marker, when the bookmark is one the model takes: a name in its grammar
   * (Word's hidden `_` ones are not), not the reserved code-language prefix, not a second of
   * the same name ignoring case, and within the document's cap. A hidden bookmark's end is
   * nothing, so it cannot cut a user bookmark's range.
   */
  private bookmarkMark(node: XmlNode): Piece[] {
    if (this.inBand || this.inFootnote || this.inTextBox) return [];
    const id = at(node, "id") ?? "";
    if (node.name === "bookmarkEnd") return this.bookmarkIds.has(id) ? [{ text: "", [BOOKMARK]: { id, name: null } }] : [];
    const name = at(node, "name") ?? "";
    const key = foldCase(name);
    if (this.bookmarkIds.has(id) || !Schema.isBookmarkName(name) || name.startsWith(Schema.BOOKMARK_RESERVED_PREFIX)) return [];
    if (this.bookmarksSeen.has(key) || this.bookmarksSeen.size >= Schema.MAX_BOOKMARKS) return [];
    this.bookmarksSeen.add(key);
    this.bookmarkIds.add(id);
    return [{ text: "", [BOOKMARK]: { id, name } }];
  }

  /** A run's children, each `mc:AlternateContent` replaced by the children of the one branch read. */
  private runChildren(r: XmlNode, state: ParagraphState, depth = 0): XmlNode[] {
    const out: XmlNode[] = [];
    for (const node of r.children) {
      if (node.name !== "AlternateContent") {
        out.push(node);
        continue;
      }
      const taken = this.mcDepth + depth < MAX_MC_DEPTH ? branch(node) : null;
      if (taken !== null) append(out, this.runChildren(taken, state, depth + 1));
      else append(state.images, this.textOfMarkup(node)); // too deep, or no branch it can read
    }
    return out;
  }

  /**
   * One w:r as model runs: usually one, none when it carries no text, and a
   * footnote run where it holds a `w:footnoteReference` (with the text either
   * side of it as runs of their own). Mirrors PHP `parseRun()`.
   */
  private parseRun(r: XmlNode, link: string | undefined, state: ParagraphState): Piece[] {
    const out: Piece[] = [];
    const deleted = this.preserving && this.revisions.deleted;
    if (this.preserving) this.revisions.startRun(el(r, "rPr"), (old) => this.styledRun(runPropsFrom(old), old, link));
    const carried = (withFormat = true): Pick<Run, "comments" | "revision"> => ({
      ...this.commentsOf(r),
      ...(this.preserving ? this.revisions.current(withFormat) : {}),
    });
    let text = "";
    const flush = (): void => {
      if (text === "") return;
      state.seenText = true;
      out.push({ ...this.runWith(text, r, link), ...carried() });
      text = "";
    };
    for (const child of this.runChildren(r, state)) {
      if (this.inBand && (child.name === "fldChar" || child.name === "instrText")) {
        text += bandField(child, state);
        continue;
      }
      if (child.name === "fldChar" || child.name === "instrText") {
        const done = state.fieldsOff ? null : bodyField(child, state, deleted);
        if (done === null) continue;
        flush();
        if (done.token !== null) out.push(this.fieldRun({ ...this.runWith(done.text, done.from ?? r, link), ...carried(), field: done.token }));
        continue;
      }
      switch (child.name) {
        case "delText":
        case "t": {
          if (child.name === "delText" && !deleted) break; // outside a deletion, not text
          if (state.field !== null) break; // a header field's cached result, or its instruction's own text
          const open = capturing(state);
          if (open === false) break; // an instruction's own text, not the document's
          if (open !== null && deleted && !open.deleted) {
            this.revisions.unkept++; // deleted text in a live field's result: the field shows what is left
            break;
          }
          if (open !== null) {
            open.text += child.text;
            open.from ??= r;
            break;
          }
          let piece = child.text;
          // The space Word puts between a footnote's own mark and its text is
          // the mark's, not the text's.
          if (state.afterMark && piece !== "") {
            if (piece[0] === " ") piece = piece.slice(1);
            state.afterMark = false;
          }
          text += piece;
          break;
        }
        case "footnoteRef":
          // A footnote's own number, inside footnotes.xml: Word draws it.
          state.afterMark = true;
          break;
        case "footnoteReference": {
          const note = this.footnoteRun(at(child, "id") ?? "");
          if (note !== null && this.inTextBox) {
            // A text box holds no footnote: its text goes after the box.
            append(this.boxSpill, note.footnote!.blocks);
            this.note(this.shapeWhere, "nested-block");
          } else if (note !== null) {
            flush();
            out.push({ ...note, ...carried(false) });
          }
          break;
        }
        case "commentReference": {
          // A point comment: one whose range kept no text, or had none.
          const ids = this.inTextBox ? null : (this.comments?.pointAt(child) ?? null);
          if (ids === null) break;
          flush();
          out.push({ text: "", comments: ids });
          break;
        }
        case "br":
          if (deleted && ["page", "column"].includes(at(child, "type") ?? "")) this.revisions.unkept++; // a deleted break: not made live
          else if (at(child, "type") === "page" && (this.inTextBox || this.inFootnote)) this.note(this.shapeWhere, "layout-not-preserved"); // no pages in it to break
          else if (at(child, "type") === "page") state.pageBreak = true;
          else if (at(child, "type") === "column") {
            // A run of its own, so the words either side never fuse.
            flush();
            out.push({ ...this.runWith("\n", r, link), ...carried(), [COLUMN_BREAK]: true });
          } else text += "\n";
          break;
        case "cr":
          text += "\n";
          break;
        case "tab":
          if (state.afterMark) state.afterMark = false; // a tab after the mark is the mark's too
          else text += "\t";
          break;
        case "pict": {
          const vml = this.inBand ? null : readVml(child);
          if (vml !== null && deleted) this.revisions.unkept++;
          else if (vml !== null) append(state.images, this.readShape(vml));
          break;
        }
        case "drawing": {
          state.drawn = true;
          if (deleted) {
            this.revisions.unkept++; // a deleted picture: not made live
            break;
          }
          const wsp = this.inBand ? null : readWsp(child);
          if (wsp !== null) {
            append(state.images, this.readShape(wsp));
            break;
          }
          // A picture before a header's text -- a logo beside an address -- goes first.
          const first = this.inBand && !state.seenText && text === "";
          const read = this.parseDrawing(child);
          if (this.inTextBox && read[0]?.type === "chart") this.note(this.shapeWhere, "chart"); // a text box holds no chart
          else append(first ? state.leading : state.images, read);
          break;
        }
        default:
          break;
      }
    }
    flush();
    return out;
  }

  /** A field's run. With no text there is nothing for a revision to be about: it is accepted, and counted. */
  private fieldRun(run: Run): Run {
    if (run.text !== "" || run.revision === undefined) return run;
    const { revision, ...rest } = run;
    this.revisions.unkept += Object.keys(revision).length;
    return rest;
  }

  /** A model run from text and its w:r's run properties. */
  private runWith(text: string, r: XmlNode, link: string | undefined): Run {
    const rPr = el(r, "rPr");
    return { text, ...this.sound(this.styledRun(this.sound(runPropsFrom(rPr)), rPr, link, text)), ...(link ? { link } : {}) };
  }

  // ── Styles ───────────────────────────────────────────────────────────────

  /**
   * The file's styles, and the styles the writer would give a document with the same defaults.
   * Returns those defaults, `defaultFont` and `defaultSize`: what a paragraph with no style of
   * its own is set in, where that is not what the writer uses unasked; and `styles`, the same
   * for each style the model has.
   */
  private loadStyles(): Pick<Doc, "defaultFont" | "defaultSize" | "styles"> {
    [this.sheet, this.own, this.defaultFont] = [null, null, StyleSheet.FONT];
    [this.plainAs, this.cellBold, this.cellStyle, this.place] = ["Normal", false, NO_CELL_STYLE, NO_PLACE];
    [this.paraLost, this.siblings, this.blanks] = [new Set(), new WeakMap(), new WeakSet()];
    const xml = this.partText("word/styles.xml");
    const root = xml ? parseXml(xml) : null;
    if (root === null) return {};
    this.sheet = new StyleSheet(root, this.themeFonts());
    const body = this.sheet.run(null, null);
    this.defaultFont = body.font ?? StyleSheet.FONT;
    const size = body.sz ?? StyleSheet.SIZE;
    const out: Pick<Doc, "defaultFont" | "defaultSize" | "styles"> = {
      ...(this.defaultFont !== "Calibri" ? { defaultFont: this.defaultFont } : {}),
      ...(size !== 22 ? { defaultSize: size / 2 } : {}),
    };
    const styles = this.fileStyles(this.sheet, out);
    if (Object.keys(styles).length > 0) out.styles = styles;
    const left = Styles.units("indentLeft", Styles.effective(out).list.indentLeft);
    this.listStep = { left, hanging: Math.min(LIST_HANGING, left) };
    this.own = new StyleSheet(parseXml(DocxWriter.ownStyles(out))!);
    return out;
  }

  /**
   * The document's `styles`: the size and spacing of each style the file defines and the model
   * has, where it is not the default. Said once here, a value is not repeated on the blocks.
   * One the model does not take (a line of an exact height, a space past Word's own limit) is
   * left to the blocks to say.
   */
  private fileStyles(sheet: StyleSheet, defaults: Pick<Doc, "defaultFont" | "defaultSize">): DocStyles {
    const out: Partial<Record<StyleKey, StyleValues>> = {};
    for (const [style, type, name, id] of STYLE_NAMES) {
      const found = style === "paragraph" ? null : sheet.find(type, name, id);
      if (found === null && style !== "paragraph") continue;
      const character = type === "character";
      const p = character ? {} : sheet.paragraph(found, {}, {});
      const r = character ? sheet.run(null, found) : sheet.run(found, null);
      const look: Record<StyleProperty, number | null> = {
        size: r.sz ?? StyleSheet.SIZE,
        spaceBefore: p.beforeAuto ? null : (p.before ?? 0),
        spaceAfter: p.afterAuto ? null : (p.after ?? 0),
        lineHeight: (p.lineRule ?? "auto") === "auto" ? (p.line ?? 240) : null,
        indentLeft: p.left ?? 0,
        indentRight: p.right ?? 0,
      };
      if (style === "list") {
        look.indentLeft = this.fileListStep();
        if (p.contextualSpacing) look.spaceBefore = look.spaceAfter = 0; // items that touch, as the writer's do
      }
      const was = Styles.effective({ ...defaults, styles: out })[style] as StyleValues;
      const said: StyleValues = {};
      for (const property of Styles.properties(style)) {
        const units = look[property];
        if (units === null || units === Styles.units(property, was[property]!)) continue;
        const value = property === "size" ? units / 2 : property === "lineHeight" ? lineMultiple(units) : points(units);
        if (Styles.allowed(property, value)) said[property] = value;
      }
      if (Object.keys(said).length > 0) out[style] = said;
    }
    // In the order the writer's table has them, whichever was read first.
    return Object.fromEntries(Styles.keys().flatMap((style) => (out[style] === undefined ? [] : [[style, out[style]]]))) as DocStyles;
  }

  /** How far each level of the file's lists is indented past the one above it, when they all agree; else null. */
  private fileListStep(): number | null {
    let step: number | null = null;
    for (const levels of this.levels.values()) {
      for (const [key, p] of levels) {
        const level = Number(key) + 1;
        const left = p.left ?? 0;
        step ??= level === 1 ? left : Math.trunc(left / level);
        if (left !== Math.min(MAX_INDENT, step * level)) return null;
      }
    }
    return step;
  }

  /** The Latin faces of the document's theme, which a style names as "minor" and "major". */
  private themeFonts(): { minor?: string; major?: string } {
    const scheme = findFirst(this.relatedPart("theme")?.root, "fontScheme");
    const face = (which: string): string | undefined => at(el(el(scheme, `${which}Font`), "latin"), "typeface") || undefined;
    return { minor: face("minor"), major: face("major") };
  }

  private indexSiblings(root: XmlNode): void {
    const link = (parent: XmlNode): void => {
      let before: XmlNode | undefined;
      for (const node of parent.children) {
        if (!["p", "tbl", "sdt", "customXml"].includes(node.name)) continue;
        this.siblings.set(node, { before });
        if (before !== undefined) this.siblings.get(before)!.after = node;
        before = node;
      }
    };
    link(root);
    for (const node of descendants(root)) link(node);
  }

  /** Into blocks the writer sets as `as` (a footnote, a quote, a cell); the answer leaves them again. */
  private enter(as: string, bold = false, cell: CellStyle = NO_CELL_STYLE): () => void {
    const was = [this.plainAs, this.cellBold, this.cellStyle, this.place, this.paraLost] as const;
    [this.plainAs, this.cellBold, this.cellStyle, this.paraLost] = [as, bold, cell, new Set()];
    return () => {
      [this.plainAs, this.cellBold, this.cellStyle, this.place, this.paraLost] = was;
    };
  }

  /**
   * What a paragraph's style makes it -- a heading by its name or its outline level (9 is body
   * text), a list item by its numbering -- and the style the writer will give it, kept in
   * `place` while its runs are read.
   */
  private enterParagraph(p: XmlNode, insideQuote: boolean, plain: boolean): { is: ParagraphLook; level: number | null; numPr: Paragraph["numPr"] } {
    const pPr = el(p, "pPr");
    const style = styleIdOf(p);
    const direct = StyleSheet.pPr(pPr);
    const is = this.sheet?.paragraph(style, this.cellStyle.p, direct) ?? direct;

    const heading = /^Heading([1-9])$/i.exec(style ?? "");
    let level = heading !== null ? Number(heading[1]) : direct.outline === undefined ? (this.sheet?.headingLevel(style) ?? null) : null;
    if (level === null && is.outline !== undefined && is.outline < 9) level = is.outline + 1;
    if (level !== null) level = Math.min(level, 6);

    const own = el(pPr, "numPr");
    const none = direct.numId !== undefined && direct.numId <= 0; // numbering taken off
    let numPr: Paragraph["numPr"] = own !== undefined && !none
      ? { numId: at(el(own, "numId"), "val") ?? "", ilvl: Math.max(0, Math.min(MAX_LIST_LEVEL, parseInt(at(el(own, "ilvl"), "val") ?? "0", 10) || 0)) }
      : null;
    let fromStyle = false;
    if (numPr === null && this.sheet !== null && direct.numId === undefined && (is.numId ?? 0) > 0) {
      if (level !== null) this.paraLost.add("layout-not-preserved"); // a numbered heading: the number is not in the model
      else if (this.numOrdered.has(String(is.numId)) && !CODE_STYLE.test(style ?? "")) {
        numPr = { numId: String(is.numId), ilvl: Math.max(0, Math.min(MAX_LIST_LEVEL, is.ilvl ?? 0)) };
        fromStyle = true;
      }
    }

    const quote = QUOTE_STYLE.test(style ?? "") && !insideQuote;
    const as = plain ? this.plainAs : numPr !== null ? "ListParagraph" : quote ? "Quote" : level !== null ? `Heading${level}` : this.plainAs;
    const { before, after } = this.siblings.get(p) ?? {};
    const close = is.contextualSpacing ?? false;
    this.place = {
      style,
      as,
      bold: this.cellBold && (as === this.plainAs || as === `Heading${level}`),
      item: numPr?.ilvl ?? null,
      first: !this.isItem(before),
      last: !this.isItem(after),
      numbering: numPr !== null ? (this.levels.get(numPr.numId)?.get(String(numPr.ilvl)) ?? {}) : {},
      fromStyle,
      afterSame: close && this.sameStyle(style, before),
      beforeSame: close && this.sameStyle(style, after),
    };
    return { is, level, numPr };
  }

  /** Whether a neighbour is a paragraph of the same style. */
  private sameStyle(style: string | null, other: XmlNode | undefined): boolean {
    return other?.name === "p" && this.sheet!.paragraphStyle(styleIdOf(other)) === this.sheet!.paragraphStyle(style);
  }

  /** Whether a neighbour is a list item. */
  private isItem(other: XmlNode | undefined): boolean {
    return other?.name === "p" && (this.sheet!.paragraph(styleIdOf(other), {}, StyleSheet.pPr(el(other, "pPr"))).numId ?? 0) > 0;
  }

  /** The paragraph being read, as its style and its place in a list set it. */
  private paragraphLook(pPr: XmlNode | undefined): ParagraphLook {
    const { style, numbering, fromStyle } = this.place;
    return this.sheet!.paragraph(style, this.cellStyle.p, StyleSheet.pPr(pPr), numbering, fromStyle);
  }

  /** A paragraph's alignment, its style's when it has none of its own; undefined for left. */
  private alignOf(pPr: XmlNode | undefined): string | undefined {
    return alignFrom(this.sheet === null ? at(el(pPr, "jc"), "val") : this.paragraphLook(pPr).jc);
  }

  /**
   * A paragraph's own properties, plus what its style gives it where the writer's own style
   * would not. A value the paragraph states itself is kept as it is, except a space that
   * contextual spacing closes. `old`: the properties before a change, whose losses are not told.
   */
  private styledParagraph(given: Record<string, unknown>, pPr: XmlNode | undefined, old = false): Record<string, unknown> {
    if (this.sheet === null) return given;
    const props: Any = { ...given };
    const { as, item, first, last, style } = this.place;
    const is = this.paragraphLook(pPr);
    const was = this.own!.paragraph(as, {}, {});
    let approximated = false;

    const align = this.alignOf(pPr);
    if (align !== undefined) props.align = align;

    // Space either side. Between two paragraphs of a style with contextual spacing there is
    // none; HTML's automatic spacing is 14pt, and none in a list.
    const space = { before: is.before ?? 0, after: is.after ?? 0 };
    for (const [side, key, same] of [["before", "spaceBefore", this.place.afterSame], ["after", "spaceAfter", this.place.beforeSame]] as const) {
      if (is[`${side}Auto`]) {
        space[side] = item !== null ? 0 : 280;
        approximated = true;
        delete props[key];
      }
      if (same) {
        space[side] = 0;
        delete props[key];
      }
    }
    // The writer's list items touch, and one that says either space has both.
    const touch = item !== null && was.contextualSpacing === true && props.spaceBefore === undefined && props.spaceAfter === undefined;
    if (!touch || space.before !== (first ? (was.before ?? 0) : 0) || space.after !== (last ? was.after : 0)) {
      if (props.spaceBefore === undefined && space.before !== (was.before ?? 0)) props.spaceBefore = points(space.before);
      if (props.spaceAfter === undefined && (space.after !== was.after || (touch && props.spaceBefore === undefined))) props.spaceAfter = points(space.after);
    }

    if (props.lineHeight === undefined) {
      let line = is.line ?? 240;
      const rule = is.lineRule ?? "auto";
      if (rule !== "auto") {
        // A height in points: the multiple of the text's own line that comes to it.
        const single = (this.sheet.run(style, null, this.cellStyle.r, this.cellStyle.key).sz ?? StyleSheet.SIZE) * 12;
        line = rule === "atLeast" && line <= single ? 240 : phpRound((line * 240) / single);
        approximated ||= line !== 240;
      }
      if (line > 0 && line !== was.line) props.lineHeight = lineMultiple(line);
    }

    const left = item !== null ? Math.min(MAX_INDENT, this.listStep.left * (item + 1)) : (was.left ?? 0);
    if (props.indentLeft === undefined && (is.left ?? 0) !== left && (item === null || is.left !== undefined)) props.indentLeft = points(is.left ?? 0);
    if (props.indentRight === undefined && (is.right ?? 0) !== (was.right ?? 0)) props.indentRight = points(is.right ?? 0);
    approximated ||= (is.first ?? 0) !== 0 && (item === null || is.first !== -this.listStep.hanging);

    const keeps = is.keepNext ?? false;
    if (keeps !== (was.keepNext ?? false)) props.keepNext = keeps;
    if (props.shading === undefined && is.shd) props.shading = `#${is.shd}`;
    const borders: Record<string, unknown> = { ...props.borders };
    for (const edge of BOX_EDGES) {
      const border = borders[edge] === undefined ? this.styleBorder(is[`edge.${edge}`]) : null;
      if (border !== null && border.style !== "none") borders[edge] = border;
    }
    if (Object.keys(borders).length > 0) props.borders = borders;

    if (approximated && !old) this.paraLost.add("layout-not-preserved");
    return props;
  }

  /** `borderFrom()` for an edge a style draws, which many blocks may have: read once. */
  private styleBorder(edge: XmlNode | undefined): Record<string, unknown> | null {
    if (edge === undefined) return null;
    let border = this.styleBorders.get(edge);
    if (border === undefined) this.styleBorders.set(edge, (border = borderFrom(edge)));
    return border && { ...border };
  }

  /** What a run is set in once its styles are counted, and what of that it says itself; null without a styles part. */
  private runLook(rPr: XmlNode | undefined): { is: RunLook; direct: RunLook } | null {
    if (this.sheet === null) return null;
    const direct = this.sheet.rPr(rPr);
    return { is: this.sheet.run(this.place.style, at(el(rPr, "rStyle"), "val") ?? null, this.cellStyle.r, this.cellStyle.key, direct), direct };
  }

  /**
   * A run's own properties, plus what its styles give it where the writer's own styles would
   * not. A value the run states itself is kept as it is; a flag is `false` only where the
   * writer's style would turn it on. Without `text`, nothing it loses is told.
   */
  private styledRun(given: Record<string, unknown>, rPr: XmlNode | undefined, link: string | undefined, text = ""): Record<string, unknown> {
    const look = this.runLook(rPr);
    if (look === null) return given;
    const { is, direct } = look;
    const props: Any = { ...given };

    const font = is.font ?? StyleSheet.FONT;
    if (props.font !== undefined && props.font !== direct.font) delete props.font; // the theme's face, not the one written beside it
    if (!props.code && props.font === undefined && font !== this.defaultFont && MONO_FONTS.includes(font.toLowerCase())) props.code = true;
    const code = props.code === true;
    const was = this.own!.run(this.place.as, code ? "InlineCode" : link ? "Hyperlink" : null);

    for (const [flag, key] of [["bold", "b"], ["italic", "i"], ["underline", "u"], ["strike", "strike"], ["smallCaps", "smallCaps"]] as const) {
      const isOn = (from: RunLook): boolean => (key === "u" ? (from.u ?? "none") !== "none" : (from[key] ?? false));
      // A header cell's text is bold in the file as well, so it says so either way.
      const forced = flag === "bold" && this.place.bold;
      if (isOn(is) && (!isOn(was) || forced || props[flag])) props[flag] = true;
      else if (!isOn(is) && (isOn(was) || forced)) props[flag] = false;
      else delete props[flag];
    }
    if (props.color === undefined && (is.color ?? "") !== (was.color ?? "")) props.color = `#${is.color || "000000"}`;
    if (props.highlight === undefined && direct.hl === undefined && direct.shd === undefined) {
      const fill = is.hl || is.shd || "";
      if (fill !== "" && fill !== (was.shd ?? "")) props.highlight = `#${fill}`;
    }
    const size = is.sz ?? StyleSheet.SIZE;
    if (props.size === undefined && size !== was.sz) props.size = size / 2;
    if (!code && props.font === undefined && font !== was.font) props.font = font;
    if (props.letterSpacing === undefined && (is.spacing ?? 0) !== 0) props.letterSpacing = is.spacing! / 20;

    const lost =
      is.caps || is.vanish || is.dstrike || is.effect || !["none", "single"].includes(is.u ?? "none") ||
      (is.vertAlign ?? "baseline") !== "baseline" || (is.position ?? 0) !== 0 || (is.w ?? 100) !== 100;
    if (lost && phpTrim(text) !== "") this.paraLost.add("run-style-dropped");
    return props;
  }

  /** A paragraph with no runs and nothing of its own: the adjacent-table pad, or the end of a section. */
  private isBlank(block: Block | undefined): boolean {
    return isEmptyParagraph(block) || (block !== undefined && this.blanks.has(block));
  }

  // ── Lists ────────────────────────────────────────────────────────────────

  private buildLists(flat: FlatListItem[]): Block[] {
    const blocks: Block[] = [];
    let i = 0;
    while (i < flat.length) {
      const numId = flat[i]!.numId;
      const group: FlatListItem[] = [];
      while (i < flat.length && flat[i]!.numId === numId) {
        group.push(flat[i]!);
        i++;
      }
      const ordered = this.numOrdered.get(numId) ?? false;
      const items = buildTree(group);
      const block: Block = ordered
        ? ({ type: "list", ordered: true, items } as Block)
        : ({ type: "list", items } as Block);
      blocks.push(block);
    }
    return blocks;
  }

  // ── Tables ───────────────────────────────────────────────────────────────

  /**
   * A table back into the model.
   *
   * Two things make this the hardest read in the package. First, the writer
   * emits borders, cell margins and a `w:tcW` for every cell whether or not
   * the model asked — so anything it would have produced anyway is NOT
   * surfaced, or every document written before these options existed would
   * come back carrying options nobody set. Second, the file contains the
   * `w:vMerge` continuation cells the writer synthesised, and they have to be
   * dropped and turned back into a `rowSpan` on the cell above.
   */
  private parseTable(tbl: XmlNode, ctx: WalkCtx): Block {
    const tblPr = el(tbl, "tblPr");
    const grid = els(el(tbl, "tblGrid"), "gridCol").map((g) => numAttr(g, "w") ?? 0);
    const table: Record<string, unknown> = { type: "table" };

    const tblW = el(tblPr, "tblW");
    if (at(tblW, "type") === "pct") {
      const w = numAttr(tblW, "w");
      const width = w === null ? null : Math.round((w / 50) * 100) / 100;
      if (width !== null && width > 0 && width <= 100) table.width = width;
      else if (width !== null) this.note(this.shapeWhere, "format-approximated"); // wider than the text, or nothing
    }

    const jc = at(el(tblPr, "jc"), "val");
    if (jc === "center" || jc === "right") table.align = jc;

    // What the table's style gives it. A table style is read for what the model holds:
    // borders, cell margins, and by part of the table (the header row, the first column, the
    // bands) shading and text. Lines a part draws are not.
    const style = this.sheet?.table(at(el(tblPr, "tblStyle"), "val")) ?? null;
    const look = tableLook(el(tblPr, "tblLook"));
    let approximated = style !== null && style.lines && look.size > 0;
    let found = bordersFrom(el(tblPr, "tblBorders"), TABLE_EDGES);
    if (style !== null) {
      found = {};
      for (const edge of TABLE_EDGES) {
        const drawn = el(el(tblPr, "tblBorders"), edge);
        const border = drawn !== undefined ? borderFrom(drawn) : this.styleBorder(style.borders.get(edge));
        if (border !== null) found[edge] = border;
      }
      if (Object.keys(found).length === 0) found = { top: { style: "none" } }; // no lines at all, which the writer has to be told
    }
    const borders = found && this.sound({ borders: found }).borders;
    if (borders && !isDefaultTableBorders(borders)) table.borders = borders;

    let padding = sidesFrom(el(tblPr, "tblCellMar"));
    if (style !== null) {
      const margins = { top: 0, right: 0, bottom: 0, left: 0, ...style.margins, ...StyleSheet.margins(el(tblPr, "tblCellMar")) };
      padding = Object.fromEntries(Object.entries(margins).map(([side, w]) => [side, points(w)]));
    }
    if (padding && !isDefaultCellMargins(padding)) table.cellPadding = padding;

    // Weights are only surfaced when the grid is NOT what an equal split
    // would have produced — compared against the split the writer computes,
    // not tested for exact equality, so a three-column table whose width does
    // not divide by three is still recognised as equal.
    const total = grid.reduce((a, b) => a + b, 0);
    if (grid.some((w) => w < 0)) {
      this.note(this.shapeWhere, "format-approximated");
    } else if (grid.length > 0 && total > 0 && !sameGrid(grid, splitColumns(total, grid.length))) {
      table.widths = grid.map((w) => Math.round((w / total) * 10000) / 100);
    }

    // Pass 1: read every emitted cell, keeping its grid column and merge state.
    interface Slot {
      col: number;
      span: number;
      vMerge: string | null;
      cell: Record<string, unknown> | null;
    }
    const headers: boolean[] = [];
    const trs = els(tbl, "tr");
    const laid: Slot[][] = trs.map((tr, r) => {
      const header = el(el(tr, "trPr"), "tblHeader") !== undefined;
      headers.push(header);
      const slots: Slot[] = [];
      let col = 0;
      for (const tc of els(tr, "tc")) {
        const tcPr = el(tc, "tcPr");
        const span = Math.max(1, Math.min(Schema.MAX_COL_SPAN, Math.trunc(numAttr(el(tcPr, "gridSpan"), "val") ?? 1)));
        const vMergeEl = el(tcPr, "vMerge");
        const vMerge = vMergeEl ? (at(vMergeEl, "val") ?? "continue") : null;

        let cell: Record<string, unknown> | null = null;
        if (vMerge !== "continue") {
          const part = style !== null ? tablePart(style, look, r, trs.length, col, col + span >= Math.max(1, grid.length)) : null;
          const leave = this.enter("Normal", header, part ?? NO_CELL_STYLE);
          try {
            cell = { blocks: this.parseBlocks(tc, ctx) };
          } finally {
            leave();
          }
          const format: Record<string, unknown> = {};

          const shd = el(tcPr, "shd");
          const fill = shd !== undefined ? at(shd, "fill") : part?.shd || undefined;
          approximated ||= header && style !== null && (fill === undefined || fill === "auto"); // the writer makes it grey
          // A header row's grey came FROM `header`, so it is attributable and
          // not surfaced. Any other fill is the author's.
          if (fill !== undefined && fill !== "auto" && !(header && fill.toUpperCase() === HEADER_FILL)) {
            format.shading = `#${fill.toUpperCase()}`;
          }
          const cellBorders = bordersFrom(el(tcPr, "tcBorders"), BOX_EDGES);
          if (cellBorders) format.borders = cellBorders;
          Object.assign(cell, this.sound(format));
          const cellPadding = sidesFrom(el(tcPr, "tcMar"));
          if (cellPadding) cell.padding = cellPadding;
          const valign = at(el(tcPr, "vAlign"), "val");
          if (valign === "top" || valign === "center" || valign === "bottom") cell.valign = valign;
          if (span > 1) cell.colSpan = span;
        }

        slots.push({ col, span, vMerge, cell });
        col += span;
      }
      return slots;
    });

    if (approximated) this.note(this.shapeWhere, "format-approximated");

    // Pass 2: fold each run of continuations back into the cell that started it.
    // Bottom up, a grid column at a time: how many continuations a cell has under it.
    let below = new Map<number, number>();
    for (const line of [...laid].reverse()) {
      const here = new Map<number, number>();
      for (const slot of line) {
        const covered = below.get(slot.col) ?? 0;
        if (slot.vMerge === "continue") here.set(slot.col, covered + 1);
        else if (slot.vMerge === "restart" && slot.cell && covered > 0) slot.cell.rowSpan = covered + 1;
      }
      below = here;
    }

    table.rows = laid.map((line, r) => {
      const header = headers[r]!;
      const cells = line.filter((s) => s.cell !== null).map((s) => s.cell!);
      return header ? { header: true, cells } : { cells };
    });

    return table as unknown as Block;
  }

  // ── Images ───────────────────────────────────────────────────────────────

  private parseDrawing(drawing: XmlNode): Block[] {
    const frame = el(drawing, "inline") ?? el(drawing, "anchor");
    if (!frame) return [];

    const blip = findFirst(frame, "blip");
    if (!blip) return this.parseChartDrawing(frame);
    // In a header or footer only an EMBEDDED picture is read: a linked one is a URL,
    // and nothing here ever fetches.
    const rid = this.inBand ? at(blip, "embed") : (at(blip, "embed") ?? at(blip, "link"));
    const rel = rid ? this.rels.get(rid) : undefined;
    if (!rel || (this.inBand && rel.external)) return [];

    const target = rel.target.replace(/^\.\//, "");
    const partName = target.startsWith("/") ? target.slice(1) : `word/${target}`;
    const media = this.parts[partName];
    if (!media) return [];

    const ext = (partName.split(".").pop() ?? "").toLowerCase();
    // A header or footer is where a customer's letterhead lives, so its pictures face the
    // template letterhead's media checks: PNG or JPEG by name and by bytes, under the caps.
    if (this.inBand) {
      if (!["png", "jpg", "jpeg"].includes(ext) || !looksLike(ext, media)) return [];
      if (media.length > MEDIA_LIMIT) return [];
    }
    const mime = ext === "png" ? "image/png" : ext === "jpg" || ext === "jpeg" ? "image/jpeg" : ext === "gif" ? "image/gif" : "image/png";
    let src = this.imageUrls.get(partName);
    if (src === undefined) {
      const url = `data:${mime};base64,${base64Encode(media)}`;
      src = this.pictures.get(url);
      if (src === undefined) this.pictures.add(url, (src = url));
      this.imageUrls.set(partName, src);
    }
    if (this.inBand && this.bandImages.get(src) === undefined) {
      // Each distinct image once, however often it is shown, as validation counts them.
      if (this.bandMediaBytes + media.length > MEDIA_TOTAL_LIMIT) return [];
      this.bandMediaBytes += media.length;
      this.bandImages.add(src, this.bandImages.size);
    }

    const block: Any = { type: "image", src };

    const extent = el(frame, "extent");
    const [cx, cy] = [this.extentOf(extent, "cx"), this.extentOf(extent, "cy")];
    if (cx > 0) block.widthPx = Math.max(1, Math.round(cx / EMU_PER_PX));
    if (cy > 0) block.heightPx = Math.max(1, Math.round(cy / EMU_PER_PX));

    const descr = at(el(frame, "docPr"), "descr");
    if (descr) block.alt = descr;

    return [block as Block];
  }

  /** One side of a drawing's size in EMU, 0 for none. One no drawing has is none, and counted. */
  private extentOf(extent: XmlNode | undefined, side: "cx" | "cy"): number {
    const emu = parseInt(at(extent, side) ?? "0", 10) || 0;
    if (emu <= MAX_NUMBER) return emu;
    this.note(this.inBand ? this.shapeWhere : "/blocks", "layout-not-preserved");
    return 0;
  }

  /**
   * A drawing holding a chart, back as a chart block; [] for any other drawing, and for a
   * chart this package cannot model, which is counted. A part drawn again is not read again.
   */
  private parseChartDrawing(frame: XmlNode): Block[] {
    const graphicData = findFirst(frame, "graphicData");
    const uri = at(graphicData, "uri");
    if (!graphicData || (uri !== NS_C && uri !== NS_CHARTEX)) return [];
    // A header, a footer or a text box holds no chart: the caller drops it, and counts it.
    if (this.inBand || this.inTextBox) return [{ type: "chart", option: {} } as Block];
    const rid = at(el(graphicData, "chart"), "id");
    const rel = rid ? this.rels.get(rid) : undefined;
    const target = rel?.target.replace(/^\.\//, "") ?? "";
    const partName = target.startsWith("/") ? target.slice(1) : `word/${target}`;
    const again = this.charts.has(partName);
    if (!again) {
      const xml = uri === NS_C && rel !== undefined ? this.partText(partName) : null;
      this.charts.set(partName, xml !== null ? readChart(xml, bytes => this.repeats.chargeBytes(bytes)) : null);
    }
    const read = this.charts.get(partName)!;
    if (read === null) {
      this.note("/blocks", "chart");
      return [];
    }

    const block: Any = { type: "chart", option: read.option };

    // The size, unless it is exactly what the writer gives a chart that names
    // none: the text column, DEFAULT_ASPECT as tall.
    const extent = el(frame, "extent");
    const [cx, cy] = [this.extentOf(extent, "cx"), this.extentOf(extent, "cy")];
    const column = this.contentWidth * 635;
    if (cx > 0 && cy > 0 && !(cx === column && cy === Math.round(column * DEFAULT_ASPECT))) {
      block.widthPx = Math.max(1, Math.round(cx / EMU_PER_PX));
      block.heightPx = Math.max(1, Math.round(cy / EMU_PER_PX));
    }
    if (read.numberFormat !== null) block.numberFormat = read.numberFormat;
    const descr = at(el(frame, "docPr"), "descr");
    if (descr) block.alt = descr;
    if (again) {
      const { option, ...around } = block;
      const own = this.repeats.again(option, jsonBytes({ ...around, option: 0 }) - 1);
      if (own === null) {
        this.note("/blocks", "chart"); // more than the model may repeat
        return [];
      }
      block.option = own;
    }

    return [block as Block];
  }
}

/**
 * What the one-line band cannot hold from a header or footer part: its pictures (DrawingML,
 * VML, embedded objects), and every block after the first paragraph that carries text or
 * may hold blocks. Both zero: it is a one-line band.
 */
function bandOverflow(root: XmlNode): [images: number, blocks: number] {
  let images = 0;
  const walk = (node: XmlNode): void => {
    for (const child of node.children) {
      if (["drawing", "pict", "object"].includes(child.name)) images++;
      // mc:AlternateContent's fallback is the same picture again.
      if (child.name !== "Fallback") walk(child);
    }
  };
  walk(root);
  let blocks = 0;
  let first = true;
  for (const node of root.children) {
    if (node.name === "p") {
      if (!first && phpTrim(textOf(node)) !== "") blocks++;
      first = false;
    } else if (["tbl", "sdt", "AlternateContent"].includes(node.name)) {
      blocks++;
    }
  }
  return [images, blocks];
}

/** Blocks without what a band refuses (`Schema.BAND_REFUSED_TYPES`), at any depth, counting images kept and charts dropped. */
function bandBlocksOnly(blocks: Block[], count: { images: number; charts: number }): Block[] {
  const out: Block[] = [];
  for (const block of blocks as Any[]) {
    if (block.type === "chart") count.charts++;
    if ((Schema.BAND_REFUSED_TYPES as readonly string[]).includes(block.type)) continue;
    if (block.type === "image") count.images++;
    if (block.type === "quote") block.blocks = bandBlocksOnly(block.blocks, count);
    if (block.type === "table") {
      for (const row of block.rows) for (const cell of row.cells) cell.blocks = bandBlocksOnly(cell.blocks, count);
    }
    out.push(block);
  }
  return out;
}

/**
 * One piece of a complex field in a header or footer: a field that is a token comes back as
 * it, and its cached result ("1", the author's name) is skipped. Any other field keeps its
 * cached result as text, as the body does. Mirrors PHP `bandField()`.
 */
function bandField(node: XmlNode, state: ParagraphState): string {
  if (node.name === "instrText") {
    if (typeof state.field === "string") state.field += node.text;
    return "";
  }
  const type = at(node, "fldCharType");
  if (type === "begin") {
    state.field = "";
  } else if (type === "separate" && typeof state.field === "string") {
    const token = fieldToken(state.field);
    state.field = token !== "" ? false : null;
    return token;
  } else if (type === "end") {
    state.field = null;
  }
  return "";
}

/**
 * One piece of a complex field in body text. Fields nest, so they are a stack. An allow-listed
 * one not inside another is captured, and returned when its end arrives with its cached
 * result; `token` null for anything else that ends, whose cached result stays text. A field
 * inside another's instruction (an IF's PAGE) is the instruction's. Mirrors PHP `bodyField()`.
 */
function bodyField(node: XmlNode, state: ParagraphState, deleted: boolean): Pick<OpenField, "token" | "text" | "from"> | null {
  const { fields } = state;
  const top = fields[fields.length - 1];
  if (node.name === "instrText") {
    if (top !== undefined && !top.separated) top.instr += node.text;
    return null;
  }
  const type = at(node, "fldCharType");
  if (type === "begin") {
    // The stack is walked for every piece of text, so a hostile file's depth is bounded.
    if (fields.length >= MAX_FIELD_DEPTH) state.fieldOverflow++;
    else fields.push({ instr: "", separated: false, token: null, text: "", from: null, deleted });
    return null;
  }
  if (state.fieldOverflow > 0) {
    if (type === "end") state.fieldOverflow--;
    return null;
  }
  if (top === undefined) return null;
  if (type === "separate") {
    top.separated = true;
    const token = fieldToken(top.instr);
    if (token !== "" && fields.slice(0, -1).every((f) => f.separated && f.token === null)) top.token = token;
    return null;
  }
  if (type !== "end") return null;
  fields.pop();
  return top.token !== null || fields.length === 0 ? top : null;
}

/** Where body text goes while fields are open: false when it is an instruction's, the capturing field, or null for plain text. */
function capturing(state: ParagraphState): OpenField | false | null {
  if (state.fields.some((f) => !f.separated)) return false;
  return state.fields.find((f) => f.token !== null) ?? null;
}

/** Whether every complex field in the paragraph begins and ends in it. */
function fieldsBalance(p: XmlNode): boolean {
  let depth = 0;
  for (const node of descendants(p)) {
    if (node.name !== "fldChar") continue;
    const type = at(node, "fldCharType");
    if (type === "begin") depth++;
    else if (type === "end" && --depth < 0) return false;
  }
  return depth === 0;
}

function holds(node: XmlNode, wanted: XmlNode): boolean {
  for (const inner of descendants(node)) if (inner === wanted) return true;
  return false;
}

/** The properties a wrapper, a paragraph or a run holds beside its content. */
const PROPERTIES = ["pPr", "rPr", "sdtPr"];

/** A `w:pPr` without its paragraph mark or a change to it; anything else as it is. */
function withoutMark(node: XmlNode): XmlNode {
  return node.name === "pPr" ? { ...node, children: node.children.filter((child) => child.name !== "rPr" && child.name !== "pPrChange") } : node;
}

/** Whether runs show something: text, or a footnote's mark. */
function hasContent(runs: Run[]): boolean {
  return runs.some((run) => run.text !== "" || isNoteRun(run));
}

/** Every element of a paragraph's own, in document order: none of a text box in it, nor of an `mc:AlternateContent` branch that is not read. */
function* ownElements(node: XmlNode): Generator<XmlNode> {
  const stack = [node];
  while (stack.length > 0) {
    const next = stack.pop()!;
    if (next !== node) yield next;
    if (next.name === "txbxContent") continue;
    const taken = next.name === "AlternateContent" ? branch(next) : next;
    for (let i = (taken?.children.length ?? 0) - 1; i >= 0; i--) stack.push(taken!.children[i]!);
  }
}

const isTocInstruction = (instr: string): boolean => /^\s*TOC(?:\s|$)/i.test(instr);

/** A TOC instruction's levels: `\o "1-n"`, clamped to 1-6, else the default. No other switch is read. */
function tocLevels(instr: string): number {
  const m = /\\o\s*(?:"\s*)?\d\s*-\s*(\d)/.exec(instr);
  return m === null ? Schema.TOC_LEVELS_DEFAULT : Math.max(1, Math.min(Schema.MAX_HEADING_LEVEL, Number(m[1])));
}

/** Where a paragraph starts a table of contents: its levels, and the field's begin (or its w:fldSimple). */
function tocStart(p: XmlNode): { levels: number; begin: XmlNode } | null {
  let open: XmlNode | null = null;
  let instr = "";
  for (const node of ownElements(p)) {
    if (node.name === "fldSimple") {
      const own = at(node, "instr") ?? "";
      if (isTocInstruction(own)) return { levels: tocLevels(own), begin: node };
    } else if (node.name === "fldChar") {
      if (at(node, "fldCharType") === "begin") {
        open = node;
        instr = "";
      } else if (open !== null && isTocInstruction(instr)) {
        return { levels: tocLevels(instr), begin: open };
      } else {
        open = null;
      }
    } else if (node.name === "instrText" && open !== null) {
      instr += textOf(node);
    }
  }
  return null;
}

/** Where the TOC that `begin` opens ends: the container child holding its end, and the end; null when the container ends first. */
function tocClose(children: XmlNode[], from: number, begin: XmlNode): { index: number; end: XmlNode } | null {
  if (begin.name === "fldSimple") return { index: from, end: begin };
  let depth = 0;
  for (let index = from; index < children.length; index++) {
    for (const node of ownElements(children[index]!)) {
      if (node.name !== "fldChar" || (depth === 0 && node !== begin)) continue;
      const type = at(node, "fldCharType");
      if (type === "begin") depth++;
      else if (type === "end" && --depth === 0) return { index, end: node };
    }
  }
  return null;
}

/**
 * Bookmark markers back into runs: a bookmark whose start and end hold exactly one run of text
 * (after merging) is that run's `bookmark`; any other -- one spanning differently formatted
 * runs, or ending in a later paragraph -- is a point where it starts. Linear in a hostile
 * paragraph of thousands: only the marker after each start is looked at. Mirrors PHP.
 */
function resolveBookmarks(pieces: Piece[]): Piece[] {
  if (!pieces.some((piece) => piece[BOOKMARK] !== undefined)) return pieces;
  const next: number[] = []; // the marker after each piece
  let later = -1;
  for (let i = pieces.length - 1; i >= 0; i--) {
    next[i] = later;
    if (pieces[i]![BOOKMARK] !== undefined) later = i;
  }
  const out: Piece[] = [];
  for (let i = 0; i < pieces.length; i++) {
    const mark = pieces[i]![BOOKMARK];
    if (mark === undefined) out.push(pieces[i]!);
    if (mark === undefined || mark.name === null) continue;
    const end = next[i]!;
    const close = end < 0 ? undefined : pieces[end]![BOOKMARK];
    const inside = close?.name === null && close.id === mark.id ? mergeRuns(pieces.slice(i + 1, end)) : [];
    const only = inside.length === 1 ? inside[0]! : null;
    if (only !== null && only.text !== "" && only.field === undefined && !isNoteRun(only)) {
      out.push({ ...only, bookmark: mark.name });
      i = end;
    } else {
      out.push({ text: "", bookmark: mark.name });
    }
  }
  return out;
}

/** The sdt's tag when it is one of ours: `lastword:code[:{lang}]` or `lastword:quote`. */
function lastWordTag(sdt: XmlNode): string | null {
  const tag = at(el(el(sdt, "sdtPr"), "tag"), "val") ?? "";
  return tag === SDT_TAG_QUOTE || tag === SDT_TAG_CODE || tag.startsWith(`${SDT_TAG_CODE}:`) ? tag : null;
}

/** The code language of a PHP last-word <=0.1.x `LastWordCode_{lang}` bookmark, or null. */
function legacyBookmarkLanguage(p: XmlNode): string | null {
  const prefix = "LastWordCode_";
  const name = p.children.map((c) => (c.name === "bookmarkStart" ? (at(c, "name") ?? "") : "")).find((n) => n.startsWith(prefix) && n.length > prefix.length);
  return name === undefined ? null : name.slice(prefix.length);
}

/** Blocks with every tracked change accepted, and how many there were. */
function acceptedBlocks(blocks: Block[]): { blocks: Block[]; changes: number } {
  const { blocks: accepted, counts } = Revisions.acceptBlocks(blocks);
  return { blocks: accepted.filter((block): block is Block => block !== null), changes: counts.reduce((a, b) => a + b, 0) };
}

/** Concatenated visible text of a paragraph (tabs and soft breaks included). */
function plainText(runs: Run[]): string {
  return runs.map((r) => r.text).join("");
}

/** Section breaks at any block level under a node. A walk: this nesting is attacker-supplied. */
function sectionsIn(root: XmlNode): number {
  let count = 0;
  const stack: XmlNode[] = [root];
  while (stack.length > 0) {
    for (const node of stack.pop()!.children) {
      if (node.name === "p") {
        if (el(el(node, "pPr"), "sectPr")) count++;
      } else if (node.name === "customXml") {
        stack.push(node);
      } else if (node.name === "sdt") {
        const content = el(node, "sdtContent");
        if (content) stack.push(content);
      }
    }
  }
  return count;
}

/** What the first section asks for that the model cannot hold. */
function droppedByFirstSection(sectPr: XmlNode | undefined, degraded: boolean): number {
  return (degraded || parseColumns(sectPr).degraded ? 1 : 0) + (restarts(sectPr, false) ? 1 : 0) + (paperKnown(sectPr) ? 0 : 1);
}

/**
 * A section's `w:cols` (ISO/IEC 29500-1 17.6.4) as the model's `columns`, or null for one
 * column, and whether a setting had to change to get there. Whether they fit is the page's
 * question: see `fitPage()`. Unequal columns are the
 * `w:col` children unless `w:equalWidth` is on; Word writes them with no `w:num`. What the
 * model cannot hold degrades to the nearest it can, as the repairer makes it, and never by
 * dropping text. At most `MAX_COLUMNS` + 1 `w:col` are looked at: the children are
 * attacker-supplied. Mirrors PHP `parseColumns()`.
 */
function parseColumns(sectPr: XmlNode | undefined): { columns: Record<string, unknown> | null; degraded: boolean } {
  const cols = el(sectPr, "cols");
  if (cols === undefined) return { columns: null, degraded: false };
  const twips = (v: string | undefined): number | null => (v !== undefined && /^\s*-?\d{1,9}\s*$/.test(v) ? Number(v) : null);
  let degraded = false;

  const children: XmlNode[] = [];
  let tooMany = false;
  for (const node of cols.children) {
    if (node.name !== "col") continue;
    if (children.length === Schema.MAX_COLUMNS) {
      tooMany = true;
      break;
    }
    children.push(node);
  }
  const equalAttr = at(cols, "equalWidth");
  let equal = children.length === 0 || (equalAttr !== undefined && toggleOn(equalAttr));

  const num = at(cols, "num")?.trim();
  let count = equal ? 1 : children.length;
  if (num !== undefined) {
    count = /^-?\d+$/.test(num) ? Number(num) : 0;
    if (count < 1) {
      degraded = true;
      count = 1;
    }
  }
  if (tooMany && !equal) {
    degraded = true;
    equal = true;
    if (num === undefined) count = 1;
  }
  if (count > Schema.MAX_COLUMNS) {
    degraded = true;
    count = Schema.MAX_COLUMNS;
  }

  const columns: Record<string, unknown> = { count };
  if (!equal && children.length !== count) {
    degraded = true; // fewer w:col than w:num: equal columns at w:num
    equal = true;
  }
  if (!equal && count > 1) {
    const widths = children.map((col) => twips(at(col, "w")));
    const gaps = children.slice(0, -1).map((col) => (at(col, "space") === undefined ? 0 : twips(at(col, "space"))));
    if (widths.some((w) => w === null || w < Schema.MIN_COLUMN_WIDTH * 20) || gaps.some((g) => g === null || g < 0)) {
      degraded = true;
      equal = true;
    } else {
      columns.widths = widths.map((w) => w! / 20);
      const spaces = gaps.map((g) => g! / 20);
      if (new Set(spaces).size > 1) columns.spaces = spaces;
      else if (spaces[0] !== Schema.COLUMN_SPACE_DEFAULT) columns.space = spaces[0];
    }
  }
  if (equal && count > 1) {
    const spaceAttr = at(cols, "space");
    let space = spaceAttr === undefined ? 720 : twips(spaceAttr);
    if (space === null || space < 0) {
      degraded = true;
      space = 720;
    }
    if (space !== 720) columns.space = space / 20;
  }
  if (count > 1) {
    const sep = at(cols, "sep");
    if (sep !== undefined && toggleOn(sep)) columns.separator = true;
  }
  return { columns: count > 1 ? columns : null, degraded };
}

/**
 * A page of the model with columns that fit it, as the repairer fits them, and no frame that
 * leaves no room inside it; and whether either had to change.
 */
function fitPage(given: Record<string, unknown>): { page: Record<string, unknown>; degraded: boolean } {
  const page = { ...given };
  let degraded = false;
  if (page.columns !== undefined) {
    const fitted = fitColumns(page.columns as Record<string, unknown>, textTwips({ page }));
    degraded = fitted !== page.columns;
    if (columnCount(fitted) > 1) page.columns = fitted;
    else delete page.columns;
  }
  const frame = Schema.pageFrame({ page });
  if (frame !== null && 2 * (frame.inset + frame.width) >= Math.min(...Schema.pageSize({ page }))) {
    delete page.border;
    degraded = true;
  }
  return { page, degraded };
}

/** `w:pgNumType w:start`: a first section starting at 1 changes nothing; any later start is a restart. */
function restarts(sectPr: XmlNode | undefined, later: boolean): boolean {
  const start = numAttr(el(sectPr, "pgNumType"), "start");
  return start !== null && (later || start !== 1);
}

/** Whether the section's paper is one the model names. No `w:pgSz` is the default, so it is. */
function paperKnown(sectPr: XmlNode | undefined): boolean {
  const pgSz = el(sectPr, "pgSz");
  if (!pgSz) return true;
  let w = numAttr(pgSz, "w") ?? 12240;
  let h = numAttr(pgSz, "h") ?? 15840;
  if (at(pgSz, "orient") === "landscape") [w, h] = [h, w];
  return Object.values(PAGE_SIZES).some((dims) => dims[0] === w && dims[1] === h);
}

/**
 * `w:background` and `w:pgBorders` as `page.background` / `page.border`. The writer's
 * defaults are not surfaced, and a frame whose four edges differ is not one the model can
 * hold, so it is not read. Mirrors PHP `parsePageDecoration()`.
 */
function pageDecoration(sectPr: XmlNode, document: XmlNode | null): Record<string, unknown> {
  const out: Record<string, unknown> = {};
  const color = at(el(document, "background"), "color");
  if (color !== undefined && /^[0-9A-Fa-f]{6}$/.test(color)) out.background = `#${color.toUpperCase()}`;

  const borders = el(sectPr, "pgBorders");
  if (!borders) return out;
  const edges = BOX_EDGES.map((edge) => el(borders, edge));
  if (edges.some((e) => e === undefined)) return out;
  const spec = (e: XmlNode | undefined) => ({
    val: at(e, "val") ?? "",
    sz: phpInt(at(e, "sz")),
    space: phpInt(at(e, "space")),
    color: (at(e, "color") ?? "").toUpperCase(),
  });
  const first = spec(edges[0]);
  if (edges.map(spec).some((e) => e.val !== first.val || e.sz !== first.sz || e.color !== first.color)) return out;
  if (!["single", "double", "dashed", "dotted"].includes(first.val) || first.sz < 1) return out;

  const width = ((first.val === "double" ? 3 : 1) * first.sz) / 8;
  const top = numAttr(el(sectPr, "pgMar"), "top") ?? 1440;
  const inset = at(borders, "offsetFrom") === "text" ? top / 20 - first.space - width : first.space;
  const num = (v: number): number => Math.round(v * 100) / 100;
  const border: Record<string, unknown> = {};
  if (first.val !== "single") border.style = first.val;
  if (Math.abs(width - 0.5) > 1e-9) border.width = num(width);
  if (/^[0-9A-F]{6}$/.test(first.color) && first.color !== "000000") border.color = `#${first.color}`;
  if (Math.abs(inset - Schema.PAGE_FRAME_INSET) > 1e-9 && inset >= 0) border.inset = num(inset);
  out.border = Object.keys(border).length === 0 ? { style: "single" } : border;
  return out;
}

/** Twips between the margins: page width less left and right. Mirrors PHP `contentWidthOf()`. */
function contentWidthOf(sectPr: XmlNode | undefined): number {
  if (!sectPr) return 9360;
  // Read as `readPage()` reads them, so columns are fitted to the page the model gets.
  const num = (node: XmlNode | undefined, name: string, d: number): number => Math.trunc(numAttr(node, name) ?? d);
  const w = num(el(sectPr, "pgSz"), "w", 12240);
  const pgMar = el(sectPr, "pgMar");
  const left = num(pgMar, "left", 1440);
  const right = num(pgMar, "right", 1440);
  return Math.max(1, w - left - right);
}

// ── helpers ─────────────────────────────────────────────────────────────────

/** A w:rPr as the model's run keys. */
function runPropsFrom(rPr: XmlNode | undefined): Record<string, unknown> {
  const run: Partial<Run> = {};
  if (onFlag(el(rPr, "b"))) run.bold = true;
  if (onFlag(el(rPr, "i"))) run.italic = true;
  if (onFlag(el(rPr, "strike"))) run.strike = true;

  const u = el(rPr, "u");
  if (u && (at(u, "val") ?? "single") !== "none") run.underline = true;

  if (onFlag(el(rPr, "smallCaps"))) run.smallCaps = true;

  const rStyle = at(el(rPr, "rStyle"), "val") ?? "";
  const ascii = at(el(rPr, "rFonts"), "ascii");
  const asciiFont = (ascii ?? "").toLowerCase();
  if (/^InlineCode$/i.test(rStyle) || MONO_FONTS.includes(asciiFont)) run.code = true;
  // A `code` run's Consolas came FROM `code`, so surfacing it as `font` too
  // would hand back a bigger model than went in — and the next write would
  // then differ from the one just read.
  else if (ascii !== undefined && ascii !== "") run.font = ascii;

  const sz = numAttr(el(rPr, "sz"), "val");
  if (sz !== null) run.size = sz / 2;

  // Tracking of zero is the writer's "absent", so a zero here would be a
  // property nobody asked for.
  const tracking = numAttr(el(rPr, "spacing"), "val");
  if (tracking !== null && tracking !== 0) run.letterSpacing = tracking / 20;

  const color = at(el(rPr, "color"), "val");
  if (color && color !== "auto") run.color = `#${color.toUpperCase()}`;

  const shdFill = at(el(rPr, "shd"), "fill");
  if (shdFill && shdFill !== "auto") {
    run.highlight = `#${shdFill.toUpperCase()}`;
  } else {
    const known = highlightHex(at(el(rPr, "highlight"), "val"));
    if (known !== "") run.highlight = `#${known}`;
  }

  return run;
}

/**
 * Paragraph properties back into the model — the same set `paragraph`,
 * `heading` and a list item all accept.
 */
function paragraphPropsFrom(pPr: XmlNode | undefined): Record<string, unknown> {
  const out: Record<string, unknown> = {};
  if (!pPr) return out;

  const align = alignFrom(at(el(pPr, "jc"), "val"));
  if (align !== undefined) out.align = align;

  const spacing = el(pPr, "spacing");
  const before = numAttr(spacing, "before");
  if (before !== null) out.spaceBefore = points(before);
  const after = numAttr(spacing, "after");
  if (after !== null) out.spaceAfter = points(after);
  const line = numAttr(spacing, "line");
  if (line !== null && (at(spacing, "lineRule") ?? "auto") === "auto") {
    out.lineHeight = Math.round((line / 240) * 1000) / 1000;
  }

  const ind = el(pPr, "ind");
  const left = numAttr(ind, "left");
  if (left !== null) out.indentLeft = points(left);
  const right = numAttr(ind, "right");
  if (right !== null) out.indentRight = points(right);

  if (onFlag(el(pPr, "keepNext"))) out.keepNext = true;

  const fill = at(el(pPr, "shd"), "fill");
  if (fill !== undefined && fill !== "auto") out.shading = `#${fill.toUpperCase()}`;

  const borders = bordersFrom(el(pPr, "pBdr"), BOX_EDGES);
  if (borders) out.borders = borders;

  return out;
}

/** A `w:jc` value as the model's `align`; undefined for left and anything else. */
function alignFrom(jc: string | undefined): string | undefined {
  if (jc === "center" || jc === "right") return jc;
  if (jc === "end") return "right";
  return jc === "both" || jc === "distribute" || jc === "justify" ? "justify" : undefined;
}

function styleIdOf(p: XmlNode): string | null {
  return at(el(el(p, "pPr"), "pStyle"), "val") ?? null;
}

/**
 * Which parts of its style a table turns on, from the attributes or the older bit mask:
 * `firstRow`, `lastRow`, `firstColumn`, `lastColumn`, `hBand`, `vBand`.
 */
function tableLook(node: XmlNode | undefined): TableLook {
  const out: TableLook = new Set();
  if (node === undefined) return out;
  const mask = at(node, "val") ?? "";
  const bits = /^[0-9A-Fa-f]{1,8}$/.test(mask) ? parseInt(mask, 16) : 0;
  for (const [name, bit] of [["firstRow", 0x20], ["lastRow", 0x40], ["firstColumn", 0x80], ["lastColumn", 0x100], ["noHBand", 0x200], ["noVBand", 0x400]] as const) {
    const said = at(node, name);
    const on = said !== undefined ? toggleOn(said) : (bits & bit) !== 0;
    if (name === "noHBand" || name === "noVBand") {
      if (!on) out.add(name === "noHBand" ? "hBand" : "vBand");
    } else if (on) out.add(name);
  }
  return out;
}

/**
 * What a table style brings to one cell: the whole table's, then its bands', its columns',
 * its rows' and its corner's, each over the one before.
 */
function tablePart(style: TableStyle, look: TableLook, row: number, rows: number, col: number, lastCol: boolean): CellStyle & { shd: string } {
  const first = look.has("firstRow") && row === 0;
  const last = look.has("lastRow") && row === rows - 1;
  const left = look.has("firstColumn") && col === 0;
  const right = look.has("lastColumn") && lastCol;
  const names: string[] = [];
  if (look.has("vBand") && !left && !right) names.push((col - (look.has("firstColumn") ? 1 : 0)) % 2 === 0 ? "band1Vert" : "band2Vert");
  if (look.has("hBand") && !first && !last) names.push(Math.floor((row - (look.has("firstRow") ? 1 : 0)) / style.band) % 2 === 0 ? "band1Horz" : "band2Horz");
  if (right) names.push("lastCol");
  if (left) names.push("firstCol");
  if (last) names.push("lastRow");
  if (first) names.push("firstRow");
  if (first || last) {
    if (right) names.push(first ? "neCell" : "seCell");
    if (left) names.push(first ? "nwCell" : "swCell");
  }
  let out = { key: style.id, p: style.p, r: style.r, shd: style.shd ?? "" };
  for (const name of names) {
    const part = style.regions.get(name);
    if (part !== undefined) out = { key: `${out.key}|${name}`, p: { ...out.p, ...part.p }, r: { ...out.r, ...part.r }, shd: part.shd ?? out.shd };
  }
  return out;
}

/** A paragraph carrying no runs and no properties — the adjacent-table pad. */
function isEmptyParagraph(block: Block | undefined): boolean {
  const b = block as Any;
  return (
    b?.type === "paragraph" &&
    Array.isArray(b.runs) &&
    b.runs.length === 0 &&
    Object.keys(b).length === 2
  );
}

/** The largest number read from an attribute, and what a larger one is read as: past it no measure means anything, and arithmetic on it can overflow. */
const MAX_NUMBER = 1e15;

/**
 * A field instruction as a band token (`Schema.fieldTokenOf()`): PAGE {page},
 * NUMPAGES {pages}, SECTIONPAGES {sectionpages}, `DATE \@ "d MMMM yyyy"`
 * {date:d MMMM yyyy} ... and '' for any other field. Mirrors PHP.
 */
function fieldToken(instr: string): string {
  return Schema.fieldTokenOf(instr) ?? "";
}

/** A WordprocessingML on/off value: on unless it says 0, false or off. */
function toggleOn(val: string | undefined): boolean {
  return val === undefined || !["0", "false", "none", "off"].includes(val.toLowerCase());
}

/** A numeric attribute, held to `MAX_NUMBER`, or null when absent or unparseable. */
function numAttr(node: XmlNode | undefined, name: string): number | null {
  const raw = at(node, name);
  if (raw === undefined) return null;
  const n = Number(raw);
  return Number.isFinite(n) ? Math.max(-MAX_NUMBER, Math.min(MAX_NUMBER, n)) : null;
}

/** Twips → points, kept exact for the halves the writer can emit. */
function points(twips: number): number {
  return Math.round((twips / 20) * 100) / 100;
}

/** 240ths of a line → the multiple of it. */
function lineMultiple(units: number): number {
  return Math.round((units / 240) * 1000) / 1000;
}

const BOX_EDGES = ["top", "right", "bottom", "left"] as const;
const TABLE_EDGES = [...BOX_EDGES, "insideH", "insideV"] as const;

/** The header-cell grey, shared with the writer and both sibling engines. */
const HEADER_FILL = "E7E7E7";

/**
 * Is this exactly what the writer emits for a table that asked for nothing?
 *
 * Not a tolerance and not a heuristic: the writer's defaults are a fixed set,
 * and anything differing from them by one edge or one twip is the author's and
 * must survive the read.
 */
function isDefaultTableBorders(borders: Record<string, unknown>): boolean {
  const edges = Object.keys(borders);
  if (edges.length !== TABLE_EDGES.length) return false;
  return TABLE_EDGES.every((edge) => {
    const b = borders[edge] as Record<string, unknown> | undefined;
    // The default edge is single / 0.5pt / auto, which reads back as width
    // alone — style and colour are both the omitted default.
    return b !== undefined && Object.keys(b).length === 1 && b.width === 0.5;
  });
}

function isDefaultCellMargins(sides: Record<string, number>): boolean {
  return (
    Object.keys(sides).length === 4 &&
    sides.top === 3 && sides.bottom === 3 && sides.left === 5.4 && sides.right === 5.4
  );
}

function sameGrid(a: number[], b: number[]): boolean {
  return a.length === b.length && a.every((v, i) => v === b[i]);
}

/**
 * One border edge back into the model.
 *
 * Defaults are NOT surfaced: `style` only when it is not `single`, `color`
 * only when it is not `auto`. Otherwise reading a document written from a
 * model returns a bigger model than went in, and writing that model back
 * produces a different file.
 */
function borderFrom(node: XmlNode | undefined): Record<string, unknown> | null {
  if (!node) return null;
  const val = at(node, "val") ?? "single";
  if (val === "nil" || val === "none") return { style: "none" };

  const out: Record<string, unknown> = {};
  if (val !== "single") out.style = val;
  const sz = numAttr(node, "sz");
  if (sz !== null) out.width = Math.round((sz / 8) * 1000) / 1000;
  const color = at(node, "color");
  if (color !== undefined && color !== "auto") out.color = `#${color.toUpperCase()}`;
  return out;
}

function bordersFrom(container: XmlNode | undefined, edges: readonly string[]): Record<string, unknown> | null {
  if (!container) return null;
  const out: Record<string, unknown> = {};
  for (const edge of edges) {
    const border = borderFrom(el(container, edge));
    if (border) out[edge] = border;
  }
  return Object.keys(out).length > 0 ? out : null;
}

function sidesFrom(container: XmlNode | undefined): Record<string, number> | null {
  if (!container) return null;
  const out: Record<string, number> = {};
  for (const side of BOX_EDGES) {
    const w = numAttr(el(container, side), "w");
    if (w !== null) out[side] = points(w);
  }
  return Object.keys(out).length > 0 ? out : null;
}

/** True when a toggle property element is present and not explicitly off. */
function onFlag(node: XmlNode | undefined): boolean {
  if (!node) return false;
  const val = node.attrs["val"];
  return val === undefined || !["0", "false", "none", "off"].includes(val);
}

/** Depth-first search for the first descendant with the given local name. */
function findFirst(node: XmlNode | undefined, name: string): XmlNode | undefined {
  if (!node) return undefined;
  for (const child of node.children) {
    if (child.name === name) return child;
    const nested = findFirst(child, name);
    if (nested) return nested;
  }
  return undefined;
}

/** Merge adjacent runs whose properties are identical (writer normalization). */
export function mergeRuns(runs: Run[]): Run[] {
  const out: Run[] = [];
  for (const run of runs) {
    if (run.text === "" && run.comments !== undefined && !isNoteRun(run)) {
      out.push({ ...run }); // a point comment: no text, still there
      continue;
    }
    // A footnote's or a field's run is never merged: two in a row are two. A bookmark or a
    // field with no text is still there.
    const alone = isNoteRun(run) || run.field !== undefined;
    if (run.text === "" && !alone && run.bookmark === undefined) continue;
    const prev = out[out.length - 1];
    if (prev && !alone && !isNoteRun(prev) && prev.field === undefined && sameProps(prev, run)) {
      prev.text += run.text;
    } else {
      out.push({ ...run });
    }
  }
  return out;
}

function isNoteRun(run: Run): boolean {
  return Object.prototype.hasOwnProperty.call(run, "footnote") && run.footnote !== undefined;
}

/** The target of the first non-external relationship whose type ends `/${type}`, or null. Mirrors PHP. */
function relTargetOfType(relsXml: string, type: string): string | null {
  const root = parseXml(relsXml);
  for (const rel of root?.children ?? []) {
    if (
      rel.name === "Relationship" &&
      (at(rel, "Type") ?? "").endsWith(`/${type}`) &&
      (at(rel, "TargetMode") ?? "").toLowerCase() !== "external" &&
      (at(rel, "Target") ?? "") !== ""
    ) {
      return at(rel, "Target")!;
    }
  }
  return null;
}

function sameProps(a: Run, b: Run): boolean {
  // Every property a run can carry. A key missing from this list makes two
  // differently-formatted runs merge into one, silently taking the first
  // one's formatting — so it grows whenever the run model does.
  const keys = [
    "bold", "italic", "underline", "strike", "code", "link", "color", "highlight",
    "smallCaps", "size", "font", "letterSpacing", "bookmark",
  ] as const;
  return keys.every((k) => (a[k] ?? undefined) === (b[k] ?? undefined)) && JSON.stringify([a.comments, a.revision]) === JSON.stringify([b.comments, b.revision]);
}

/** Build a nested ListItem tree from flat (ilvl-tagged) paragraphs. */
function buildTree(flat: FlatListItem[]): ListItem[] {
  const root: ListItem[] = [];
  const lastAtDepth: (ListItem | undefined)[] = [];

  for (const entry of flat) {
    const item: ListItem = { runs: entry.runs, ...entry.props, ...(entry.revision ? { revision: entry.revision } : {}) };
    let depth = Math.max(0, entry.ilvl);

    // Clamp orphan depths to the nearest existing parent.
    while (depth > 0 && lastAtDepth[depth - 1] === undefined) depth--;

    if (depth === 0) {
      root.push(item);
    } else {
      const parent = lastAtDepth[depth - 1]!;
      if (!parent.children) parent.children = [];
      parent.children.push(item);
    }
    lastAtDepth[depth] = item;
    lastAtDepth.length = depth + 1;
  }
  return root;
}
