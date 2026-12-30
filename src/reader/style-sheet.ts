import { isNumeric } from "../util";
import { at, el, type XmlNode } from "./xml";

/** Run properties as a flat map: `sz` in half-points, `spacing` in twips, `color`, `hl` and `shd` as RRGGBB or "" for none. */
export interface RunLook {
  b?: boolean;
  i?: boolean;
  strike?: boolean;
  smallCaps?: boolean;
  caps?: boolean;
  vanish?: boolean;
  dstrike?: boolean;
  effect?: boolean;
  u?: string;
  color?: string;
  hl?: string;
  shd?: string;
  sz?: number;
  spacing?: number;
  position?: number;
  w?: number;
  vertAlign?: string;
  font?: string;
}

/** Paragraph properties as a flat map, lengths in twips; a border edge is the element that draws it. */
export interface ParagraphLook {
  before?: number;
  after?: number;
  line?: number;
  lineRule?: string;
  beforeAuto?: boolean;
  afterAuto?: boolean;
  left?: number;
  right?: number;
  first?: number;
  keepNext?: boolean;
  contextualSpacing?: boolean;
  pageBreakBefore?: boolean;
  shd?: string;
  jc?: string;
  outline?: number;
  numId?: number;
  ilvl?: number;
  tabs?: boolean;
  "edge.top"?: XmlNode;
  "edge.left"?: XmlNode;
  "edge.bottom"?: XmlNode;
  "edge.right"?: XmlNode;
}

/** What one part of a table style sets; `shd` is null when it says nothing. */
export interface TablePart {
  p: ParagraphLook;
  r: RunLook;
  shd: string | null;
}

/** A table style: the whole table's layer, and each part of it that has its own. */
export interface TableStyle extends TablePart {
  /** Names it in the keys of what is kept. */
  id: string;
  regions: Map<string, TablePart>;
  borders: Map<string, XmlNode>;
  margins: Partial<Record<Side, number>>;
  /** A part of the table draws lines of its own. */
  lines: boolean;
  /** Rows in one horizontal band. */
  band: number;
}

type Side = "top" | "left" | "bottom" | "right";

interface Style {
  /** Stands for the style in the keys of what is kept, as an id may be of any length. */
  n: number;
  type: string;
  name: string;
  base: string | undefined;
  link: string | undefined;
  r: RunLook;
  p: ParagraphLook;
  node: XmlNode;
}

/** Longest font name taken from a style: one name is repeated on every run it reaches. */
const MAX_FONT = 255;

const EDGES: Side[] = ["top", "left", "bottom", "right"];

/** The parts of a table a style can set, by `w:tblStylePr` type, and the edges it can draw. */
const PARTS = ["firstRow", "lastRow", "firstCol", "lastCol", "band1Vert", "band2Vert", "band1Horz", "band2Horz", "neCell", "nwCell", "seCell", "swCell"];
const TABLE_EDGES = [...EDGES, "insideH", "insideV"] as string[];

/** Run properties a second style layer flips rather than sets (ECMA-376 17.7.3). */
const TOGGLES = ["b", "i", "strike", "smallCaps", "caps", "vanish"] as const;

/** Named w:highlight values, as RRGGBB. */
const HIGHLIGHTS = new Map(Object.entries({
  yellow: "FFFF00",
  green: "00FF00",
  cyan: "00FFFF",
  magenta: "FF00FF",
  blue: "0000FF",
  red: "FF0000",
  darkBlue: "00008B",
  darkCyan: "008B8B",
  darkGreen: "006400",
  darkMagenta: "8B008B",
  darkRed: "8B0000",
  darkYellow: "808000",
  darkGray: "A9A9A9",
  lightGray: "D3D3D3",
  black: "000000",
  white: "FFFFFF",
}));

/** A `w:highlight` name as RRGGBB; "" for none and for a name that is not one. */
export const highlightHex = (name: string | undefined): string => HIGHLIGHTS.get(name ?? "") ?? "";

/**
 * `word/styles.xml` as the formatting a paragraph or a run ends up with: the document
 * defaults, then the table style, then the paragraph style with everything it is based on,
 * then the character style, then what the paragraph or run says itself.
 *
 * Properties are flat maps, so a later layer is one overlay on an earlier one. Lengths are
 * twips and sizes half-points, as in the file; nothing here is a model value yet. The same
 * class reads the writer's own styles, which is how the reader knows what need not be said.
 *
 * The part is untrusted: a style is resolved once and without recursion, and a `basedOn` that
 * comes back to itself ends where it does. Mirrors PHP `Reader\StyleSheet`.
 */
export class StyleSheet {
  /** What Word uses when neither the defaults nor a style say. */
  static readonly FONT = "Times New Roman";
  static readonly SIZE = 20;

  private styles = new Map<string, Style>();
  /** Resolved chains, by the style's `n`. */
  private chains = new Map<number, { r: RunLook; p: ParagraphLook }>();
  private baseR: RunLook = {};
  private baseP: ParagraphLook = {};
  private defaultStyle: string | null = null;
  private defaultTable: string | null = null;
  private tables = new Map<number, TableStyle>();
  private runs = new Map<string, RunLook>();

  /** `theme` holds the theme's Latin faces, which a style names as "minor" and "major". */
  constructor(root: XmlNode, private readonly theme: { minor?: string; major?: string } = {}) {
    let n = 0;
    for (const node of root.children) {
      const id = at(node, "styleId");
      if (node.name === "docDefaults") {
        this.baseR = this.rPr(el(el(node, "rPrDefault"), "rPr"));
        this.baseP = StyleSheet.pPr(el(el(node, "pPrDefault"), "pPr"));
      } else if (node.name === "style" && id !== undefined) {
        const type = at(node, "type") ?? "paragraph";
        this.styles.set(id, {
          n: ++n,
          type,
          name: val(node, "name") ?? "",
          base: val(node, "basedOn"),
          link: val(node, "link"),
          r: this.rPr(el(node, "rPr")),
          p: StyleSheet.pPr(el(node, "pPr")),
          node,
        });
        if (on(at(node, "default") ?? "0")) {
          if (type === "paragraph") this.defaultStyle = id;
          else if (type === "table") this.defaultTable = id;
        }
      }
    }
    // The one string an id is known by, so that looking a linked style up costs no more when the id is long.
    const ids = new Map([...this.styles.keys()].map((id) => [id, id]));
    for (const style of this.styles.values()) style.link = style.link === undefined ? undefined : ids.get(style.link);
  }

  /** The paragraph style that applies: the one named when it is one, else the default (null: none). */
  paragraphStyle(id: string | null): string | null {
    return id !== null && this.styles.get(id)?.type === "paragraph" ? id : this.defaultStyle;
  }

  /** The style of a type with this name, whatever its id and its letters' case, else the one with this id; null for neither. */
  find(type: string, name: string, id: string): string | null {
    for (const [key, style] of this.styles) if (style.type === type && style.name.toLowerCase() === name) return key;
    return this.styles.get(id)?.type === type ? id : null;
  }

  /** The heading level a style's name gives it ("heading 1", whatever its id), or null. */
  headingLevel(id: string | null): number | null {
    const match = /^heading ([1-9])$/i.exec(this.styles.get(id ?? "")?.name ?? "");
    return match !== null ? Number(match[1]) : null;
  }

  /**
   * A paragraph's properties: `numbering` is its list level's own, under what the paragraph
   * says and, when the list comes from the style, under that too.
   */
  paragraph(id: string | null, table: ParagraphLook, direct: ParagraphLook, numbering: ParagraphLook = {}, fromStyle = false): ParagraphLook {
    const style = this.chain(this.paragraphStyle(id), "paragraph").p;
    return fromStyle
      ? { ...this.baseP, ...table, ...numbering, ...style, ...direct }
      : { ...this.baseP, ...table, ...style, ...numbering, ...direct };
  }

  /** A run's properties. `key` names the table layer, for keeping the answer. */
  run(paragraph: string | null, character: string | null, table: RunLook = {}, key = "", direct: RunLook = {}): RunLook {
    const under = this.paragraphStyle(paragraph);
    // A style named on a run that is a paragraph style stands for the character style linked to it.
    let over = character;
    if (over !== null && this.styles.get(over)?.type === "paragraph") over = this.styles.get(over)!.link ?? null;
    if (over !== null && this.styles.get(over)?.type !== "character") over = null;
    const at = `${this.styles.get(under ?? "")?.n ?? 0} ${this.styles.get(over ?? "")?.n ?? 0} ${key}`;
    let out = this.runs.get(at);
    if (out === undefined) {
      const layers = [table, this.chain(under, "paragraph").r, this.chain(over, "character").r];
      out = Object.assign({}, this.baseR, ...layers) as RunLook;
      for (const toggle of TOGGLES) out[toggle] = layers.reduce((is, layer) => is !== (layer[toggle] ?? false), false) || (this.baseR[toggle] ?? false);
      this.runs.set(at, out);
    }
    return { ...out, ...direct };
  }

  /**
   * A table style's layers, the default table style's when the id names none. Each style is
   * resolved once, over the kept answer for the one it is based on.
   */
  table(named: string | undefined): TableStyle {
    const id = named !== undefined && this.styles.get(named)?.type === "table" ? named : (this.defaultTable ?? "");
    let out: TableStyle = { id: "t0", p: {}, r: {}, shd: null, regions: new Map(), borders: new Map(), margins: {}, lines: false, band: 1 };
    const todo: Style[] = [];
    for (const name of this.ancestry(id, "table", this.tables)) {
      const style = this.styles.get(name)!;
      const known = this.tables.get(style.n);
      if (known !== undefined) {
        out = known;
        break;
      }
      todo.push(style);
    }
    for (const style of todo.reverse()) {
      out = this.tableOver(out, style);
      this.tables.set(style.n, out);
    }
    return out;
  }

  /**
   * One table style over what it is based on. Only the parts and edges Word has are kept, so
   * an answer is no larger for what is under it.
   */
  private tableOver(under: TableStyle, { n, node, p, r }: Style): TableStyle {
    const tblPr = el(node, "tblPr");
    const band = StyleSheet.number(val(tblPr, "tblStyleRowBandSize"));
    const out: TableStyle = {
      id: `t${n}`,
      p: { ...under.p, ...p },
      r: { ...under.r, ...r },
      shd: fillOf(el(node, "tcPr")) ?? under.shd,
      regions: new Map(under.regions),
      borders: new Map(under.borders),
      margins: { ...under.margins, ...StyleSheet.margins(el(tblPr, "tblCellMar")) },
      lines: under.lines,
      band: band !== null ? Math.max(1, band) : under.band,
    };
    for (const edge of el(tblPr, "tblBorders")?.children ?? []) {
      const side = edge.name === "start" ? "left" : edge.name === "end" ? "right" : edge.name;
      if (TABLE_EDGES.includes(side)) out.borders.set(side, edge);
    }
    for (const part of node.children) {
      const type = at(part, "type");
      if (part.name !== "tblStylePr" || type === undefined) continue;
      const tcPr = el(part, "tcPr");
      out.lines ||= el(tcPr, "tcBorders") !== undefined;
      if (!PARTS.includes(type)) continue;
      const was = out.regions.get(type) ?? { p: {}, r: {}, shd: null };
      out.regions.set(type, {
        p: { ...was.p, ...StyleSheet.pPr(el(part, "pPr")) },
        r: { ...was.r, ...this.rPr(el(part, "rPr")) },
        shd: fillOf(tcPr) ?? was.shd,
      });
    }
    return out;
  }

  /** Cell margins in twips by side. */
  static margins(node: XmlNode | undefined): Partial<Record<Side, number>> {
    const out: Partial<Record<Side, number>> = {};
    for (const [name, side] of [["top", "top"], ["left", "left"], ["start", "left"], ["bottom", "bottom"], ["end", "right"], ["right", "right"]] as const) {
      const w = StyleSheet.number(at(el(node, name), "w"));
      if (w !== null) out[side] = w;
    }
    return out;
  }

  /** A `w:rPr` as a flat map. */
  rPr(rPr: XmlNode | undefined): RunLook {
    const out: RunLook = {};
    for (const node of rPr?.children ?? []) {
      const value = at(node, "val");
      switch (node.name) {
        case "b":
        case "i":
        case "strike":
        case "smallCaps":
        case "caps":
        case "vanish":
        case "dstrike":
          out[node.name] = on(value);
          break;
        case "outline":
        case "shadow":
        case "emboss":
        case "imprint":
          out.effect = on(value);
          break;
        case "u":
          out.u = value === "0" ? "none" : (value ?? "single");
          break;
        case "color":
          out.color = hex(value);
          break;
        case "highlight":
          out.hl = highlightHex(value);
          break;
        case "shd":
          out.shd = hex(at(node, "fill"));
          break;
        case "sz": {
          const n = StyleSheet.number(value);
          if (n !== null && n > 0) out.sz = n;
          break;
        }
        case "spacing":
        case "position":
        case "w": {
          const n = StyleSheet.number(value);
          if (n !== null) out[node.name] = n;
          break;
        }
        case "vertAlign":
          out.vertAlign = value ?? "baseline";
          break;
        case "rFonts": {
          const theme = at(node, "asciiTheme");
          const face = (theme !== undefined ? this.theme[theme.startsWith("major") ? "major" : "minor"] : undefined) ?? at(node, "ascii");
          if (face !== undefined && face !== "" && (face.length <= MAX_FONT || (face.length <= 2 * MAX_FONT && [...face].length <= MAX_FONT))) out.font = face;
          break;
        }
        default:
          break;
      }
    }
    return out;
  }

  /** A `w:pPr` as a flat map. */
  static pPr(pPr: XmlNode | undefined): ParagraphLook {
    const out: ParagraphLook = {};
    for (const node of pPr?.children ?? []) {
      switch (node.name) {
        case "spacing": {
          for (const key of ["before", "after", "line"] as const) {
            const n = StyleSheet.number(at(node, key));
            if (n === null) continue;
            out[key] = n;
            if (key === "line") out.lineRule = "auto";
            else out[`${key}Auto`] = false;
          }
          const rule = at(node, "lineRule");
          if (rule !== undefined && rule !== "" && rule !== "0") out.lineRule = rule;
          for (const key of ["before", "after"] as const) {
            const auto = at(node, `${key}Autospacing`);
            if (auto !== undefined) out[`${key}Auto`] = on(auto);
          }
          break;
        }
        case "ind":
          for (const [name, key] of [["left", "left"], ["start", "left"], ["right", "right"], ["end", "right"], ["firstLine", "first"], ["hanging", "first"]] as const) {
            const n = StyleSheet.number(at(node, name));
            if (n !== null) out[key] = name === "hanging" ? -n : n;
          }
          break;
        case "keepNext":
        case "contextualSpacing":
        case "pageBreakBefore":
          out[node.name] = on(at(node, "val"));
          break;
        case "shd":
          out.shd = hex(at(node, "fill"));
          break;
        case "jc":
          out.jc = at(node, "val") ?? "";
          break;
        case "outlineLvl": {
          const n = StyleSheet.number(at(node, "val"));
          if (n !== null) out.outline = Math.max(0, Math.min(9, n));
          break;
        }
        case "numPr":
          for (const key of ["numId", "ilvl"] as const) {
            const n = StyleSheet.number(val(node, key));
            if (n !== null) out[key] = n;
          }
          break;
        case "tabs":
          out.tabs = true;
          break;
        case "pBdr":
          for (const edge of EDGES) {
            const drawn = el(node, edge);
            if (drawn !== undefined) out[`edge.${edge}`] = drawn;
          }
          break;
        default:
          break;
      }
    }
    return out;
  }

  /** An attribute as a whole number, held to a range no document comes near the end of; null when it is not one. */
  static number(value: string | undefined): number | null {
    if (!isNumeric(value) || !Number.isFinite(Number(value))) return null;
    return Math.floor(Math.max(-1e7, Math.min(1e7, Number(value))) + 0.5) + 0;
  }

  /** A style's own chain, flattened: its ancestors under it. */
  private chain(id: string | null, type: string): { r: RunLook; p: ParagraphLook } {
    let out: { r: RunLook; p: ParagraphLook } = { r: {}, p: {} };
    if (id === null) return out;
    const todo: Style[] = [];
    for (const name of this.ancestry(id, type, this.chains)) {
      const style = this.styles.get(name)!;
      const known = this.chains.get(style.n);
      if (known !== undefined) {
        out = known;
        break;
      }
      todo.push(style);
    }
    for (const style of todo.reverse()) {
      out = { r: { ...out.r, ...style.r }, p: { ...out.p, ...style.p } };
      this.chains.set(style.n, out);
    }
    return out;
  }

  /**
   * A style and what it is based on, nearest first, up to one already resolved, one of another
   * kind, one that is missing or one already met.
   */
  private ancestry(id: string, type: string, known?: Map<number, unknown>): string[] {
    const met = new Set<string>();
    let next: string | undefined = id;
    while (next !== undefined && !met.has(next)) {
      const style: Style | undefined = this.styles.get(next);
      if (style?.type !== type) break;
      met.add(next);
      if (known?.has(style.n)) break;
      next = style.base;
    }
    return [...met];
  }
}

/** A `w:val` or fill as RRGGBB; "" for none, `auto` and anything else. */
function hex(value: string | undefined): string {
  return value !== undefined && /^[0-9A-Fa-f]{6}$/.test(value) ? value.toUpperCase() : "";
}

/** A container's shading; null when it has none, "" when it is clear. */
function fillOf(node: XmlNode | undefined): string | null {
  const shd = el(node, "shd");
  return shd !== undefined ? hex(at(shd, "fill")) : null;
}

/** The `w:val` of a named child. */
function val(parent: XmlNode | undefined, name: string): string | undefined {
  return at(el(parent, name), "val");
}

function on(value: string | undefined): boolean {
  return value === undefined || !["0", "false", "none", "off"].includes(value.toLowerCase());
}
