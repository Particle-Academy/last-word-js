/**
 * The WordprocessingML of one `shape` block: a `w:drawing` holding a `wps:wsp` inside
 * `wp:inline` or, with an anchor, `wp:anchor`. The text box's content arrives already
 * rendered. Mirrors PHP `Writer\ShapeXml`, byte for byte.
 *
 * Every value written is a number computed from the model's, an enum value the model allows,
 * or escaped text. No VML fallback is written: Word 2010 and later, and LibreOffice, read
 * `wps:wsp` itself.
 */
import { Xml } from "../helpers/xml";
import { phpRound } from "../util";
import { Anchor, isNumber } from "../schema/anchor";
import { Shapes } from "../schema/shapes";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

export const NS_WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";

const EMU_PER_PX = 9525;

/** Word's default text box insets: 0.1 inch left and right, 0.05 inch top and bottom. */
const INSET_LR = 91440;
const INSET_TB = 45720;

/** Left and right gap to wrapped text: 0.125 inch, Word's default for a floating object. */
const WRAP_GAP = 114300;

const DASH: Record<string, string> = { dashed: "dash", dotted: "sysDot" };

/** A text box's inner width in twips, for laying out its tables: the box less the insets. */
export function innerTwips(shape: Any): number {
  const px = isNumber(shape.widthPx) ? shape.widthPx : Shapes.DEFAULT_WIDTH_PX;
  return Math.max(1, phpRound(px * 15) - 2 * (INSET_LR / 635));
}

/**
 * `content` is the text box's rendered blocks, or null for a shape without text; `docPrId` the
 * package-unique drawing id; `n` the shape's number (its name, and its stacking order).
 */
export function shapeDrawing(shape: Any, content: string | null, docPrId: number, n: number): string {
  const geometry = Shapes.GEOMETRIES.includes(shape.geometry) ? shape.geometry : "rect";
  const cx = emu(shape.widthPx ?? Shapes.DEFAULT_WIDTH_PX);
  const cy = emu(shape.heightPx ?? Shapes.DEFAULT_HEIGHT_PX);
  const alt = typeof shape.alt === "string" && shape.alt !== "" ? ` descr="${Xml.attr(shape.alt)}"` : "";
  const docPr = `<wp:docPr id="${docPrId}" name="${content !== null ? "Text Box" : "Shape"} ${n}"${alt}/>`;

  const flip = (shape.flipH === true ? ' flipH="1"' : "") + (shape.flipV === true ? ' flipV="1"' : "");
  const spPr =
    "<wps:spPr>" +
    `<a:xfrm${flip}><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
    `<a:prstGeom prst="${geometry}"><a:avLst/></a:prstGeom>` +
    (Shapes.isHex(shape.fill) ? solidFill(shape.fill) : "<a:noFill/>") +
    outlineXml(shape.outline ?? {}) +
    "</wps:spPr>";
  const align = shape.verticalAlign === "middle" ? "ctr" : shape.verticalAlign === "bottom" ? "b" : "t";
  const text =
    content === null
      ? "<wps:bodyPr/>"
      : `<wps:txbx><w:txbxContent>${content}</w:txbxContent></wps:txbx>` +
        `<wps:bodyPr rot="0" vert="horz" wrap="square" lIns="${INSET_LR}" tIns="${INSET_TB}" rIns="${INSET_LR}" bIns="${INSET_TB}" anchor="${align}" anchorCtr="0"><a:noAutofit/></wps:bodyPr>`;
  const wsp = `<wps:wsp xmlns:wps="${NS_WPS}"><wps:cNvSpPr${content !== null ? ' txBox="1"' : ""}/>${spPr}${text}</wps:wsp>`;
  const graphic = `<a:graphic><a:graphicData uri="${NS_WPS}">${wsp}</a:graphicData></a:graphic>`;
  const extent = `<wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>`;
  const named = `${docPr}<wp:cNvGraphicFramePr/>${graphic}`;

  if (typeof shape.anchor !== "object" || shape.anchor === null) {
    return `<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">${extent}${named}</wp:inline></w:drawing>`;
  }
  const anchor = Anchor.full(shape.anchor);
  const gap = ["square", "tight", "through"].includes(anchor.wrap) ? WRAP_GAP : 0;
  return (
    `<w:drawing><wp:anchor distT="0" distB="0" distL="${gap}" distR="${gap}" simplePos="0"` +
    ` relativeHeight="${n}" behindDoc="${anchor.wrap === "behind" ? "1" : "0"}" locked="0" layoutInCell="1" allowOverlap="${anchor.allowOverlap ? "1" : "0"}">` +
    '<wp:simplePos x="0" y="0"/>' +
    position("horizontal", anchor.horizontal) +
    position("vertical", anchor.vertical) +
    extent +
    wrapXml(anchor.wrap) +
    named +
    "</wp:anchor></w:drawing>"
  );
}

/** Validation has already refused anything else; these checks keep the markup closed for a caller that skipped it. */
function position(axis: "horizontal" | "vertical", value: Any): string {
  const tag = axis === "horizontal" ? "wp:positionH" : "wp:positionV";
  const from = Anchor.FROM[axis].includes(value.relativeTo) ? value.relativeTo : Anchor.DEFAULT_FROM[axis];
  const offset = isNumber(value.offset) ? Math.max(-Anchor.MAX_OFFSET, Math.min(Anchor.MAX_OFFSET, value.offset)) : 0;
  const inner = Anchor.ALIGN[axis].includes(value.align)
    ? `<wp:align>${value.align}</wp:align>`
    : `<wp:posOffset>${phpRound(offset * Anchor.EMU_PER_PT) + 0}</wp:posOffset>`;
  return `<${tag} relativeFrom="${from}">${inner}</${tag}>`;
}

function wrapXml(wrap: string): string {
  // The drawing's own rectangle, in the 21600-unit square Word writes.
  const polygon =
    '<wp:wrapPolygon edited="0"><wp:start x="0" y="0"/><wp:lineTo x="0" y="21600"/>' +
    '<wp:lineTo x="21600" y="21600"/><wp:lineTo x="21600" y="0"/><wp:lineTo x="0" y="0"/></wp:wrapPolygon>';
  switch (wrap) {
    case "tight":
      return `<wp:wrapTight wrapText="bothSides">${polygon}</wp:wrapTight>`;
    case "through":
      return `<wp:wrapThrough wrapText="bothSides">${polygon}</wp:wrapThrough>`;
    case "topAndBottom":
      return "<wp:wrapTopAndBottom/>";
    case "behind":
    case "inFront":
      return "<wp:wrapNone/>";
    default:
      return '<wp:wrapSquare wrapText="bothSides"/>';
  }
}

function outlineXml(outline: Any): string {
  if (outline.style === "none") return "<a:ln><a:noFill/></a:ln>";
  const width = isNumber(outline.width) ? outline.width : Shapes.DEFAULT_OUTLINE_WIDTH;
  const color = Shapes.isHex(outline.color) ? outline.color : Shapes.DEFAULT_OUTLINE_COLOR;
  const dash = DASH[outline.style];
  const ends = ["headEnd", "tailEnd"].map((end) => {
    const type = outline[end];
    return Shapes.LINE_ENDS.includes(type) && type !== "none" ? `<a:${end} type="${type}"/>` : "";
  });
  return `<a:ln w="${Math.max(1, phpRound(width * Anchor.EMU_PER_PT))}">${solidFill(color)}${dash !== undefined ? `<a:prstDash val="${dash}"/>` : ""}${ends.join("")}</a:ln>`;
}

function solidFill(hex: string): string {
  return `<a:solidFill><a:srgbClr val="${hex.slice(1).toUpperCase()}"/></a:solidFill>`;
}

function emu(px: unknown): number {
  return isNumber(px) ? Math.max(0, phpRound(Math.min(Shapes.MAX_EXTENT_PX, px) * EMU_PER_PX)) : 0;
}
