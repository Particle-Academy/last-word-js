/**
 * Shape markup, and the branch choice for `mc:AlternateContent`. DrawingML shapes
 * (`wps:wsp`) are read in full; VML ones approximately, and always say so. Mirrors PHP
 * `Reader\ShapeReader`.
 */
import { phpRound, phpRound2 } from "../util";
import { Anchor } from "../schema/anchor";
import { Shapes } from "../schema/shapes";
import type { DrawingAnchor, ShapeBlock, ShapeOutline, UnrepresentedNote } from "../schema/types";
import { NS_WPS } from "../writer/shape-xml";
import { at, el, namespaceOf, textOf, type XmlNode } from "./xml";

export const NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const NS_VML = "urn:schemas-microsoft-com:vml";

/** Namespaces whose `mc:Choice` this reader takes over the fallback. */
const UNDERSTOOD = [NS_WPS];

/** VML shape elements read as shapes, and the geometry each is. */
const VML_SHAPES = new Map([["rect", "rect"], ["roundrect", "roundRect"], ["oval", "ellipse"], ["line", "line"], ["shape", "rect"]]);

const EMU_PER_PX = 9525;

type Kind = UnrepresentedNote["kind"];

/** A shape as read: the block without its `blocks`, the `w:txbxContent` that holds them, and what was approximated. */
export interface ReadShape {
  shape: ShapeBlock;
  content: XmlNode | null;
  notes: Kind[];
}

/**
 * The one branch of an `mc:AlternateContent` to read, or null for none: the first
 * `mc:Choice` whose `Requires` names only namespaces this reader understands, else
 * `mc:Fallback`. Never both: the fallback is the same content again.
 */
export function branch(alternate: XmlNode): XmlNode | null {
  let fallback: XmlNode | null = null;
  for (const child of alternate.children) {
    if (child.name === "Choice") {
      const requires = (at(child, "Requires") ?? "").split(/\s/).filter((p) => p !== "");
      if (requires.length > 0 && requires.every((prefix) => UNDERSTOOD.includes(namespaceOf(child, prefix)))) return child;
    } else if (child.name === "Fallback") {
      fallback ??= child;
    }
  }
  return fallback;
}

/** The DrawingML shape a `w:drawing` holds, or null when it holds something else. */
export function readWsp(drawing: XmlNode): ReadShape | null {
  const frame = drawing.children.find((child) => child.name === "inline" || child.name === "anchor");
  const data = el(el(frame, "graphic"), "graphicData");
  if (frame === undefined || at(data, "uri") !== NS_WPS) return null;
  const wsp = el(data, "wsp");
  return wsp !== undefined && wsp.ns === NS_WPS ? fromWsp(frame, wsp) : null;
}

/** The first VML shape a `w:pict` holds, or null (a picture, a group, nothing). */
export function readVml(pict: XmlNode): ReadShape | null {
  const shape = pict.children.find((child) => child.ns === NS_VML && VML_SHAPES.has(child.name));
  // A v:shape holding v:imagedata and no text box is a picture, not a shape.
  return shape === undefined || (el(shape, "imagedata") && !el(shape, "textbox")) ? null : fromVml(shape);
}

function fromWsp(frame: XmlNode, wsp: XmlNode): ReadShape {
  const notes: Kind[] = [];
  const spPr = el(wsp, "spPr");
  const xfrm = el(spPr, "xfrm");
  const style = el(wsp, "style");

  // Geometry: a preset the model names, or a rectangle.
  const preset = el(spPr, "prstGeom");
  const known = Shapes.GEOMETRIES.includes(at(preset, "prst") ?? "");
  if (preset !== undefined ? !known : el(spPr, "custGeom") !== undefined) notes.push("format-approximated");
  const geometry = known ? at(preset, "prst")! : "rect";

  // Size: the frame's extent, else the shape's own, else the default.
  const [outer, inner] = [el(frame, "extent"), el(xfrm, "ext")];
  const size = (name: string): number | null => digits(at(outer, name)) ?? digits(at(inner, name));
  const shape = shapeOf(geometry, size("cx"), size("cy"), notes);

  const fill = fillOf(spPr);
  if (fill === "other" || (fill === null && refIndex(style, "fillRef") > 0)) notes.push("format-approximated"); // a gradient, a picture, the theme's
  else if (fill !== null && fill !== "none") shape.fill = fill;

  const ln = el(spPr, "ln");
  if (ln !== undefined) setOutline(shape, outlineOf(ln, notes));
  else if (refIndex(style, "lnRef") > 0) notes.push("format-approximated"); // a theme line: read as the default outline
  else shape.outline = { style: "none" };

  for (const flag of ["flipH", "flipV"] as const) if (isOn(at(xfrm, flag))) shape[flag] = true;
  if ((at(xfrm, "rot") || "0") !== "0") notes.push("format-approximated"); // rotation: not in the model
  if (frame.name === "anchor") shape.anchor = anchorOf(frame, notes);

  const box = el(wsp, "txbx");
  const content = el(box, "txbxContent") ?? null;
  // A box in a chain: its text is read in the chain's first box.
  if (box === undefined && el(wsp, "linkedTxbx") !== undefined) notes.push("layout-not-preserved");
  const align = at(el(wsp, "bodyPr"), "anchor");
  if (content !== null && (align === "ctr" || align === "b")) shape.verticalAlign = align === "b" ? "bottom" : "middle";
  const alt = at(el(frame, "docPr"), "descr");
  if (alt) shape.alt = alt;
  return { shape, content, notes };
}

function fromVml(node: XmlNode): ReadShape {
  const notes: Kind[] = ["format-approximated"];
  const geometry = VML_SHAPES.get(node.name)!;
  const css = cssOf(at(node, "style") ?? "");

  // A negative size is none.
  let size = [css.get("width"), css.get("height")].map((value) => points(value)).map((pt) => (pt !== null && pt < 0 ? null : pt));
  if (geometry === "line") {
    const [from, to] = [at(node, "from"), at(node, "to")].map((point) => (point || "0,0").split(",", 2));
    size = [0, 1].map((i) => {
      const [a, b] = [points(from![i] ?? "0"), points(to![i] ?? "0")];
      return a === null || b === null ? null : Math.abs(b - a);
    });
  }
  const [cx, cy] = size.map((pt) => (pt === null ? null : phpRound(Math.min(pt, 1e7) * Anchor.EMU_PER_PT)));
  const shape = shapeOf(geometry, cx!, cy!, notes);

  // VML fills white and strokes black by default.
  if (!isOff(at(node, "filled"))) shape.fill = vmlColor(at(node, "fillcolor")) ?? "#FFFFFF";
  if (isOff(at(node, "stroked"))) {
    shape.outline = { style: "none" };
  } else {
    const weight = points(at(node, "strokeweight"));
    setOutline(shape, { ...colorOf(vmlColor(at(node, "strokecolor"))), ...widthOf(weight) });
  }
  if (css.get("position")?.toLowerCase() === "absolute") shape.anchor = vmlAnchor(node, css, notes);

  const content = el(el(node, "textbox"), "txbxContent") ?? null;
  if (content !== null && Shapes.isLine(shape)) asBox(shape);
  const alt = at(node, "alt");
  if (alt) shape.alt = alt;
  return { shape, content, notes };
}

/** A line that holds a text box, as the rectangle it has to be: a line holds no text, and only a line may be 0 across. */
export function asBox(shape: ShapeBlock): void {
  delete shape.geometry;
  shape.widthPx = shape.widthPx || 1;
  shape.heightPx = shape.heightPx || 1;
}

function vmlAnchor(node: XmlNode, css: Map<string, string>, notes: Kind[]): DrawingAnchor {
  const word = (name: string): string => (css.get(name) ?? "").toLowerCase();
  const from = (axis: "horizontal" | "vertical"): string => {
    const relative = word(`mso-position-${axis}-relative`);
    if (relative === "char" && axis === "horizontal") return "character";
    if (relative === "line" && axis === "vertical") return "line";
    if (relative === "page") return "page";
    const margins = axis === "horizontal" ? ["margin", "left-margin-area", "right-margin-area"] : ["margin", "top-margin-area", "bottom-margin-area"];
    return margins.includes(relative) ? "margin" : Anchor.DEFAULT_FROM[axis];
  };
  const place = (axis: "horizontal" | "vertical", offset: number | null) => {
    const relativeTo = from(axis);
    const align = word(`mso-position-${axis}`);
    if (Anchor.ALIGN[axis].includes(align)) {
      if (!Anchor.alignFromParagraph(axis, { relativeTo })) return { relativeTo, align };
      notes.push("layout-not-preserved"); // Word aligns nothing to a paragraph: its offset instead
    }
    return { relativeTo, offset: phpRound2(Math.max(-Anchor.MAX_OFFSET, Math.min(Anchor.MAX_OFFSET, offset ?? 0))) };
  };
  const type = at(node.children.filter((child) => child.name === "wrap").pop(), "type") ?? "";
  const wrap = ["square", "tight", "through", "topAndBottom"].includes(type) ? type : /^-\d/.test(css.get("z-index") ?? "0") ? "behind" : "inFront";
  return Anchor.full({
    horizontal: place("horizontal", points(css.get("margin-left") ?? css.get("left"))),
    vertical: place("vertical", points(css.get("margin-top") ?? css.get("top"))),
    wrap,
    allowOverlap: !isOff(at(node, "allowoverlap")),
  });
}

const WRAPS = new Map([["wrapSquare", "square"], ["wrapTight", "tight"], ["wrapThrough", "through"], ["wrapTopAndBottom", "topAndBottom"]]);

/** An anchored frame's position and wrap, in full. */
function anchorOf(frame: XmlNode, notes: Kind[]): DrawingAnchor {
  const lose = (): void => void notes.push("layout-not-preserved");
  const place = (axis: "horizontal" | "vertical"): Record<string, unknown> => {
    if (isOn(at(frame, "simplePos"))) {
      return { relativeTo: "page", offset: offsetOf(at(el(frame, "simplePos"), axis === "horizontal" ? "x" : "y"), notes) };
    }
    const node = el(frame, axis === "horizontal" ? "positionH" : "positionV");
    if (node === undefined) {
      lose();
      return { relativeTo: Anchor.DEFAULT_FROM[axis], offset: 0 };
    }
    let relativeTo = at(node, "relativeFrom") ?? "";
    if (!Anchor.FROM[axis].includes(relativeTo)) {
      lose(); // leftMargin, insideMargin ...: the page instead
      relativeTo = "page";
    }
    const alternate = el(node, "AlternateContent");
    // Word 2010's percentage offset, and its fallback.
    const holder = !el(node, "align") && !el(node, "posOffset") && alternate ? (branch(alternate) ?? node) : node;
    const align = el(holder, "align");
    const side = align === undefined ? "" : textOf(align).trim();
    if (Anchor.ALIGN[axis].includes(side)) {
      if (!Anchor.alignFromParagraph(axis, { relativeTo })) return { relativeTo, align: side };
      lose(); // the schema allows it, Word cannot make it: the model refuses it
      return { relativeTo, offset: 0 };
    }
    const offset = el(holder, "posOffset");
    if (offset !== undefined) return { relativeTo, offset: offsetOf(textOf(offset), notes) };
    lose();
    return { relativeTo, offset: 0 };
  };

  if (isOn(at(frame, "simplePos"))) lose(); // positioned by wp:simplePos, from the page's corner
  const [horizontal, vertical] = [place("horizontal"), place("vertical")];
  let wrap: string | null = null;
  for (const child of frame.children) {
    if (child.name === "wrapNone") wrap = isOn(at(frame, "behindDoc")) ? "behind" : "inFront";
    else wrap = WRAPS.get(child.name) ?? wrap;
  }
  if (wrap === null) lose();
  return Anchor.full({ horizontal, vertical, wrap: wrap ?? "inFront", allowOverlap: !["0", "false"].includes(at(frame, "allowOverlap") ?? "") });
}

/** An EMU offset as points, clamped to the model's range. */
function offsetOf(value: string | undefined, notes: Kind[]): number {
  const emu = digits(value, true);
  const pt = (emu ?? 0) / Anchor.EMU_PER_PT;
  const kept = Math.max(-Anchor.MAX_OFFSET, Math.min(Anchor.MAX_OFFSET, pt));
  if (emu === null || kept !== pt) notes.push("layout-not-preserved");
  return phpRound2(kept);
}

/** A shape of a geometry and two EMU extents: in range, and never 0 across unless it is a line. */
function shapeOf(geometry: string, cx: number | null, cy: number | null, notes: Kind[]): ShapeBlock {
  const lose = (): void => void notes.push("layout-not-preserved");
  const px = (emu: number | null, fallback: number): number => {
    if (emu === null) {
      lose();
      return fallback;
    }
    if (emu / EMU_PER_PX > Shapes.MAX_EXTENT_PX) lose();
    return phpRound2(Math.min(emu / EMU_PER_PX, Shapes.MAX_EXTENT_PX));
  };
  let [widthPx, heightPx] = [px(cx, Shapes.DEFAULT_WIDTH_PX), px(cy, Shapes.DEFAULT_HEIGHT_PX)];
  if (Shapes.LINES.includes(geometry)) {
    if (widthPx === 0 && heightPx === 0) {
      lose();
      widthPx = 1;
    }
  } else if (widthPx === 0 || heightPx === 0) {
    lose();
    [widthPx, heightPx] = [widthPx || 1, heightPx || 1];
  }
  return { type: "shape", ...(geometry !== "rect" ? { geometry } : {}), widthPx, heightPx } as ShapeBlock;
}

/** The fill a `wps:spPr` names: a hex colour, "none", "other" for one the model cannot hold, or null when it names none. */
function fillOf(spPr: XmlNode | undefined): string | null {
  for (const child of spPr?.children ?? []) {
    if (child.name === "noFill") return "none";
    if (child.name === "solidFill") return colorIn(child) ?? "other";
    if (["gradFill", "pattFill", "blipFill", "grpFill"].includes(child.name)) return "other";
  }
  return null;
}

/** An `a:ln` as the model's outline, defaults left out. */
function outlineOf(ln: XmlNode, notes: Kind[]): ShapeOutline {
  const outline: ShapeOutline = {};
  let color: string | null = null;
  for (const child of ln.children) {
    switch (child.name) {
      case "noFill":
        return { style: "none" };
      case "solidFill":
        color = colorIn(child);
        if (color === null) notes.push("format-approximated");
        break;
      case "gradFill":
      case "pattFill":
        notes.push("format-approximated");
        break;
      case "prstDash": {
        const dash = at(child, "val") ?? "";
        if (dash === "dot" || dash === "sysDot") outline.style = "dotted";
        else if (dash !== "solid" && dash !== "") outline.style = "dashed";
        break;
      }
      case "headEnd":
      case "tailEnd": {
        const type = at(child, "type") ?? "";
        if (type !== "none" && Shapes.LINE_ENDS.includes(type)) outline[child.name] = type as ShapeOutline["headEnd"];
        break;
      }
    }
  }
  const width = at(ln, "w") === undefined ? null : digits(at(ln, "w"));
  if (at(ln, "w") !== undefined && (!width || width / Anchor.EMU_PER_PT > Shapes.MAX_OUTLINE_WIDTH)) notes.push("format-approximated");
  return { ...colorOf(color), ...widthOf(width === null ? null : width / Anchor.EMU_PER_PT), ...outline };
}

function setOutline(shape: ShapeBlock, outline: ShapeOutline): void {
  if (Object.keys(outline).length > 0) shape.outline = outline;
}

function colorOf(color: string | null): ShapeOutline {
  return color === null || color === Shapes.DEFAULT_OUTLINE_COLOR ? {} : { color };
}

function widthOf(points: number | null): ShapeOutline {
  const width = points === null ? 0 : phpRound2(Math.min(points, Shapes.MAX_OUTLINE_WIDTH));
  return width <= 0 || width === Shapes.DEFAULT_OUTLINE_WIDTH ? {} : { width };
}

/** `a:srgbClr` (six hex digits) or the preset black and white, as #RRGGBB; null for any other colour. */
function colorIn(fill: XmlNode): string | null {
  const child = fill.children[0];
  const val = at(child, "val") ?? "";
  if (child?.name === "srgbClr" && /^[0-9A-Fa-f]{6}$/.test(val)) return `#${val.toUpperCase()}`;
  if (child?.name === "prstClr" && (val === "black" || val === "white")) return val === "black" ? "#000000" : "#FFFFFF";
  return null;
}

function refIndex(style: XmlNode | undefined, name: string): number {
  return digits(at(el(style, name), "idx")) ?? 0;
}

function vmlColor(value: string | undefined): string | null {
  const hex = /^#([0-9A-Fa-f]{3}|[0-9A-Fa-f]{6})$/.exec((value ?? "").trim())?.[1]?.toUpperCase();
  if (hex === undefined) return null;
  return `#${hex.length === 6 ? hex : [...hex].map((c) => c + c).join("")}`;
}

/** A VML `style` attribute as lower-cased property => value. At most 64 declarations are looked at. */
function cssOf(style: string): Map<string, string> {
  const out = new Map<string, string>();
  for (const declaration of style.split(";", 64)) {
    const colon = declaration.indexOf(":");
    if (colon >= 0) out.set(declaration.slice(0, colon).trim().toLowerCase(), declaration.slice(colon + 1).trim());
  }
  return out;
}

const POINTS_PER: Record<string, number> = { pt: 1, in: 72, cm: 72 / 2.54, mm: 72 / 25.4, pc: 12, emu: 1 / 12700, px: 0.75, "": 0.75 };

/** A CSS or VML length in points; a bare number is px, as VML takes it. Null when it is not one. */
function points(value: string | undefined): number | null {
  const m = /^(-?\d{1,9}(?:\.\d{1,6})?)\s*(pt|in|px|cm|mm|pc|emu)?$/i.exec((value ?? "").trim());
  return m === null ? null : Number(m[1]) * POINTS_PER[(m[2] ?? "").toLowerCase()]!;
}

/** An integer of at most 15 digits, or null. */
export function digits(value: string | undefined, signed = false): number | null {
  const text = (value ?? "").trim();
  return (signed ? /^-?\d{1,15}$/ : /^\d{1,15}$/).test(text) ? Number(text) : null;
}

function isOn(value: string | undefined): boolean {
  return value === "1" || value === "true";
}

/** VML's "f" / "false". */
function isOff(value: string | undefined): boolean {
  return ["f", "false"].includes((value ?? "").toLowerCase());
}
