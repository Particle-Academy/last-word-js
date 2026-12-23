/**
 * Public document types — the LastWord JSON document model. Inputs are loose
 * agent JSON, so most fields are optional and extra keys are tolerated; the
 * Validator is the gate. Mirrors PHP `particle-academy/last-word`.
 */

export type BlockType =
  | "heading"
  | "paragraph"
  | "list"
  | "table"
  | "code"
  | "quote"
  | "image"
  | "chart"
  | "pageBreak"
  | "hr"
  | "toc"
  | "columnBreak";

export type Align = "left" | "center" | "right" | "justify";
export type VAlign = "top" | "center" | "bottom";
export type BorderStyle = "single" | "double" | "dashed" | "dotted" | "none";
export type PageSize = "letter" | "legal" | "a4";
export type Orientation = "portrait" | "landscape";

/**
 * One border edge.
 *
 * `{ style: "none" }` REMOVES a border — a zero width is not it, and a white
 * one only hides it against a white page.
 */
export interface Border {
  style?: BorderStyle;
  /** Points. Defaults to 0.5 (a hairline). */
  width?: number;
  /** #RRGGBB. Defaults to the document's automatic colour. */
  color?: string;
}

/** Box edges. Anything omitted is left alone rather than reset. */
export interface BoxBorders {
  top?: Border;
  right?: Border;
  bottom?: Border;
  left?: Border;
}

/** Table edges — the box, plus the two inside directions. */
export interface TableBorders extends BoxBorders {
  insideH?: Border;
  insideV?: Border;
}

/** Box spacing in points. Anything omitted is left alone. */
export interface BoxSides {
  top?: number;
  right?: number;
  bottom?: number;
  left?: number;
}

/** Inline text span. Only `text` is required; all flags optional. */
export interface Run {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  code?: boolean;
  smallCaps?: boolean;
  /** A URL, or `#name` to jump to the run whose `bookmark` is `name`. */
  link?: string;
  /** #RRGGBB */
  color?: string;
  /** #RRGGBB */
  highlight?: string;
  /** Font size in points. Half-points are exactly representable. */
  size?: number;
  /** Font family name. */
  font?: string;
  /** Tracking in points; may be negative. Zero is the default and emits nothing. */
  letterSpacing?: number;
  /**
   * A footnote. The run carrying one has `text: ""` and sits where the
   * reference mark goes; Word numbers the marks 1, 2, 3 in document order, so
   * the model carries no number. Not in a header or footer, and never inside
   * another footnote.
   */
  footnote?: Footnote;
  /**
   * Names the place this run marks, so `link: "#name"` can jump to it. A letter, then
   * letters, digits or `_`, at most 40; unique in the document, ignoring case. A run with
   * `text: ""` marks a point. Body text only.
   */
  bookmark?: string;
  /**
   * One field token (`{page}`, `{date:yyyy-MM-dd}` ...) as a live Word field in body text;
   * `text` is what it shows until Word updates it. In a header or footer write the token in
   * the text instead.
   */
  field?: string;
  [key: string]: unknown;
}

/**
 * A footnote's content: the body's block vocabulary less `chart` and
 * `pageBreak`, at any depth.
 */
export interface Footnote {
  blocks: Block[];
}

/**
 * Properties every paragraph-shaped block accepts — `paragraph`, `heading` and
 * a list item alike. Lengths are POINTS; `lineHeight` is a multiple.
 */
export interface ParagraphProps {
  align?: Align;
  spaceBefore?: number;
  spaceAfter?: number;
  lineHeight?: number;
  indentLeft?: number;
  indentRight?: number;
  /** Keep this block on the same page as the one after it. */
  keepNext?: boolean;
  /** #RRGGBB band behind the paragraph. */
  shading?: string;
  borders?: BoxBorders;
}

export interface ListItem extends ParagraphProps {
  runs: Run[];
  children?: ListItem[];
  [key: string]: unknown;
}

export interface HeadingBlock extends ParagraphProps {
  type: "heading";
  level: 1 | 2 | 3 | 4 | 5 | 6;
  runs: Run[];
}

export interface ParagraphBlock extends ParagraphProps {
  type: "paragraph";
  runs: Run[];
}

export interface ListBlock {
  type: "list";
  ordered?: boolean;
  items: ListItem[];
}

export interface TableCell {
  blocks: Block[];
  /** #RRGGBB fill. */
  shading?: string;
  borders?: BoxBorders;
  /** Padding in points, overriding the table's `cellPadding`. */
  padding?: BoxSides;
  valign?: VAlign;
  /** Columns this cell covers. */
  colSpan?: number;
  /**
   * Rows this cell covers. Written HTML-style: the cell appears ONCE, and the
   * rows it covers list only their own remaining cells.
   */
  rowSpan?: number;
  [key: string]: unknown;
}

export interface TableRow {
  header?: boolean;
  cells: TableCell[];
  [key: string]: unknown;
}

export interface TableBlock {
  type: "table";
  rows: TableRow[];
  /**
   * Relative column weights — `[30, 40, 30]` and `[3, 4, 3]` are the same
   * table. Also fixes the layout, so Word honours them instead of re-fitting
   * columns to their content.
   */
  widths?: number[];
  /** Table width as a percentage of the text column. */
  width?: number;
  align?: "left" | "center" | "right";
  borders?: TableBorders;
  /** Padding in points applied to every cell that does not set its own. */
  cellPadding?: BoxSides;
}

export interface CodeBlock {
  type: "code";
  language?: string;
  text: string;
}

export interface QuoteBlock {
  type: "quote";
  blocks: Block[];
}

export interface ImageBlock {
  type: "image";
  /** data:image/png;base64,… or data:image/jpeg;base64,… */
  src: string;
  widthPx?: number;
  heightPx?: number;
  alt?: string;
}

/** One ECharts series, as a document chart reads it. */
export interface ChartSeries {
  /** bar (columns over a category xAxis, horizontal bars over a category yAxis), line or pie; bar when absent. */
  type?: "bar" | "line" | "pie";
  name?: string;
  /** Numbers, or `{value, itemStyle?}`; a pie's points are `{name, value, itemStyle?}`. */
  data: Array<number | { value: number; name?: string; itemStyle?: { color?: string } }>;
  itemStyle?: { color?: string };
  label?: { show?: boolean };
  smooth?: boolean;
  stack?: string;
  [key: string]: unknown;
}

export interface ChartAxis {
  type?: "category" | "value";
  data?: Array<string | number>;
  /** The axis title. */
  name?: string;
  [key: string]: unknown;
}

/**
 * The ECharts option a chart is drawn from -- the same field dark-slide's chart
 * element takes. Open to any other ECharts key; the writer reads the ones typed.
 */
export interface ChartOption {
  series: ChartSeries[] | ChartSeries;
  xAxis?: ChartAxis | ChartAxis[];
  yAxis?: ChartAxis | ChartAxis[];
  title?: { text?: string } | string;
  legend?: { show?: boolean };
  color?: string[];
  [key: string]: unknown;
}

/** A native Word chart, with its numbers in an embedded workbook. */
export interface ChartBlock {
  type: "chart";
  option: ChartOption;
  /** Px at 96 dpi; capped at the text column. */
  widthPx?: number;
  /** Px at 96 dpi; 0.6 of the width when absent. */
  heightPx?: number;
  /** Width as a percentage of the text column, when widthPx is absent. */
  width?: number;
  /** An Excel number format: "#,##0", "0.0%". */
  numberFormat?: string;
  alt?: string;
}

export interface PageBreakBlock {
  type: "pageBreak";
  /** Change the page from here on. Word: a section break. See `Schema.stretches()`. */
  page?: BreakPage;
}

/** A break's page: what changes from here on. `background` is the document's alone. */
export interface BreakPage extends Page {
  /**
   * `nextPage` (the default) starts a new page; `continuous` carries on down the same one,
   * and may change `columns` only. Never inherited by a later break.
   */
  start?: "nextPage" | "continuous";
}

/** Move on to the next text column. Top level of the body, where `page.columns` has two or more. */
export interface ColumnBreakBlock {
  type: "columnBreak";
}

/** A section's text columns (Word's `w:cols`). */
export interface Columns {
  /** 1 to 45. `{count: 1}`, alone, goes back to one column. */
  count: number;
  /** Points between columns, 36 by default. */
  space?: number;
  /** A line between the columns. */
  separator?: boolean;
  /** One width per column, in points, for unequal columns. */
  widths?: number[];
  /** With `widths`, instead of `space`: one gap per column but the last. */
  spaces?: number[];
}

/** A table of contents of the document's headings, filled in by Word when the file opens. Top level of the body. */
export interface TocBlock {
  type: "toc";
  /** Headings 1 to this level, 3 by default. */
  levels?: number;
}

export interface HrBlock {
  type: "hr";
}

export type Block =
  | HeadingBlock
  | ParagraphBlock
  | ListBlock
  | TableBlock
  | CodeBlock
  | QuoteBlock
  | ImageBlock
  | ChartBlock
  | PageBreakBlock
  | ColumnBreakBlock
  | TocBlock
  | HrBlock;

/**
 * Page margins in points, 72 (one inch) a side by default, and the header and
 * footer DISTANCES: points from the top edge of the page to the header and from
 * the bottom edge to the footer, 36 by default. `read()` omits any value equal
 * to its default; resolve them with `Schema.pageMargins()`.
 */
export interface PageMargins extends BoxSides {
  header?: number;
  footer?: number;
}

/** Every margin and both distances, defaults filled in: `Schema.pageMargins()`. */
export interface ResolvedPageMargins {
  top: number;
  right: number;
  bottom: number;
  left: number;
  header: number;
  footer: number;
}

/**
 * A running header or footer: one line with a left, a centre and a right slot.
 * Slot text carries live field tokens ({page}, {pages}, {date:yyyy-MM-dd} ...;
 * see `Schema.splitFieldTokens()`). Or `{blocks}` (PHP 0.14.0, last-word#6): the
 * body's blocks less chart and pageBreak, for a letterhead's logo and address --
 * never mixed with the slots. `{blocks: []}` is the empty band a first or even
 * variant uses to blank its page (and what read() returns for one). This engine's
 * reader does not yet return a band's blocks.
 */
export interface PageBand {
  left?: string;
  center?: string;
  right?: string;
  /** Points; 9 by default. */
  size?: number;
  /** #RRGGBB; #6B7280 by default. */
  color?: string;
  blocks?: Block[];
}

/**
 * A frame round every page, drawn over the margin: `inset` points from the page edge to
 * its outside, `width` points across. `Schema.pageFrame()` fills the defaults in.
 */
export interface PageFrame {
  /** `none` is no frame; `single` by default. */
  style?: BorderStyle;
  /** Points across the whole frame (a double is three equal parts); 0.5 by default. */
  width?: number;
  /** #RRGGBB; #000000 by default. */
  color?: string;
  /** Points from the page edge; 24 by default. */
  inset?: number;
}

/** Section geometry. Margins are POINTS. */
export interface Page {
  size?: PageSize;
  orientation?: Orientation;
  margins?: PageMargins;
  /** Every page; with a firstHeader every page but the first, with an evenHeader the odd pages. */
  header?: PageBand;
  footer?: PageBand;
  /** The first page only (Word's "Different first page"). */
  firstHeader?: PageBand;
  firstFooter?: PageBand;
  /** Even pages (Word's "Different odd and even pages"). */
  evenHeader?: PageBand;
  evenFooter?: PageBand;
  /** #RRGGBB page colour. One per document: refused on a `pageBreak.page`. */
  background?: string;
  /** A frame round every page. */
  border?: PageFrame;
  /** Text columns; inherited by later breaks. The gaps and columns must fit the text width. */
  columns?: Columns;
}

/**
 * Document properties beyond the title, which is the top-level `title`
 * (`dc:title`): there is deliberately no `meta.title`.
 */
export interface DocMeta {
  /** docProps/core.xml dc:creator: Word's Author, and what an {author} field shows. */
  author?: string;
}

/** One field token in header/footer text: `Schema.splitFieldTokens()`. */
export interface FieldToken {
  /** The token as written, e.g. `{date:yyyy-MM-dd}`. */
  token: string;
  /** Its name: page, pages, section, sectionpages, author, title, filename, date, time. */
  name: string;
  /** The Word field instruction without its surrounding spaces, e.g. `DATE \@ "yyyy-MM-dd"`. */
  instruction: string;
}

/**
 * What `read()` found in a file and could not represent: locations and counts
 * only, never document text. `where` is `/blocks`, `/page`, a break's place, or a band
 * (`/page/header`); `kind` is one of the kinds PHP's reader reports, such as `image`,
 * `nested-block`, `chart`, `shape` and `layout-not-preserved`.
 */
export interface UnrepresentedNote {
  where: string;
  kind: string;
  count: number;
}

export interface Doc {
  /** docProps/core.xml dc:title, and what a {title} field in a header or footer shows. */
  title?: string;
  meta?: DocMeta;
  /** Set by `read()` only; ignored on write. */
  unrepresented?: UnrepresentedNote[];
  blocks: Block[];
  page?: Page;
  /** Font every run inherits unless it names its own. */
  defaultFont?: string;
  /** Size in points every run inherits unless it names its own. */
  defaultSize?: number;
  [key: string]: unknown;
}

/** Structured validation error. Empty array = valid. */
export interface ValidationError {
  path: string;
  message: string;
  /** A stable code, where one is defined: `image_unknown` for a name no image is registered under. */
  code?: string;
}

export interface RepairResult {
  ok: boolean;
  schema: Doc;
  errors: ValidationError[];
}

export interface WriteResult {
  path: string;
  bytes: number;
  blocks: number;
}
