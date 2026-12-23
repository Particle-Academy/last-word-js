import { append, isNumeric, isPlainObject } from "../util";
import type { AnchorPosition, DrawingAnchor, ValidationError } from "./types";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

type Axis = "horizontal" | "vertical";

/**
 * Where a floating drawing sits and how text flows round it: `wp:anchor`. Without one a
 * drawing is inline. Mirrors PHP `Schema\Anchor`, messages and codes included.
 *
 * A renderer that cannot place a floating drawing draws it inline at its paragraph and
 * reports `layout-not-preserved`; it never drops it. Everything here is closed: an unknown
 * key is refused (repair drops it), and no message repeats a key the document made up.
 */
export const Anchor = {
  FROM: { horizontal: ["page", "margin", "column", "character"], vertical: ["page", "margin", "paragraph", "line"] },
  ALIGN: { horizontal: ["left", "center", "right", "inside", "outside"], vertical: ["top", "center", "bottom", "inside", "outside"] },
  /** What a vertical `align` may be relative to: not the paragraph, which Word only offsets from. */
  VERTICAL_ALIGN_FROM: ["page", "margin", "line"],
  WRAPS: ["square", "tight", "through", "topAndBottom", "behind", "inFront"],
  DEFAULT_FROM: { horizontal: "column", vertical: "paragraph" },
  DEFAULT_WRAP: "square",
  /** The furthest an offset may go, either way, in points: 22 inches, this package's cap. */
  MAX_OFFSET: 1584,
  /** EMUs per point (DrawingML's unit: 914400 to the inch). */
  EMU_PER_PT: 12700,

  /** Errors for one `anchor` value, at `path`. */
  validate(value: Any, path: string): ValidationError[] {
    const anchor = objectOf(value);
    if (anchor === null) return [error(path, "anchor must be an object ({horizontal?, vertical?, wrap?}); leave it out for an inline drawing")];
    const errors: ValidationError[] = [];
    const unknown = unknownKeys(anchor, KEYS);
    if (unknown > 0) errors.push(error(path, `anchor takes horizontal, vertical, wrap and allowOverlap only (${unknown} other key${plural(unknown)})`));
    for (const axis of AXES) if (has(anchor, axis)) append(errors, validateAxis(anchor[axis], `${path}/${axis}`, axis));
    if (has(anchor, "wrap") && !Anchor.WRAPS.includes(anchor.wrap)) {
      errors.push(error(`${path}/wrap`, `anchor wrap must be one of: ${Anchor.WRAPS.join(", ")}`, "anchor_wrap_invalid"));
    }
    if (has(anchor, "allowOverlap") && typeof anchor.allowOverlap !== "boolean") {
      errors.push(error(`${path}/allowOverlap`, "anchor allowOverlap must be a boolean", "anchor_overlap_invalid"));
    }
    return errors;
  },

  /** The nearest valid anchor, or null (inline) when the value is not an object at all. Each change is a note. */
  repair(value: Any, path: string, notes: ValidationError[]): Record<string, unknown> | null {
    const note = (at: string, message: string): void => void notes.push({ path: at, message });
    const anchor = objectOf(value);
    if (anchor === null) {
      note(path, "removed an anchor that is not an object: the drawing is inline");
      return null;
    }
    const out: Record<string, unknown> = {};
    const unknown = unknownKeys(anchor, KEYS);
    if (unknown > 0) note(path, `dropped ${unknown} unknown anchor key${plural(unknown)}`);
    for (const axis of AXES) if (has(anchor, axis)) out[axis] = repairAxis(anchor[axis], `${path}/${axis}`, axis, note);
    if (has(anchor, "wrap")) {
      if (!Anchor.WRAPS.includes(anchor.wrap)) note(`${path}/wrap`, `set wrap to square: it must be one of ${Anchor.WRAPS.join(", ")}`);
      out.wrap = Anchor.WRAPS.includes(anchor.wrap) ? anchor.wrap : Anchor.DEFAULT_WRAP;
    }
    if (has(anchor, "allowOverlap")) {
      if (typeof anchor.allowOverlap === "boolean") out.allowOverlap = anchor.allowOverlap;
      else note(`${path}/allowOverlap`, "dropped allowOverlap: it must be a boolean (true by default)");
    }
    return out;
  },

  /** A valid anchor with every default filled in: the form the reader returns, so what it reads writes the same bytes. */
  full(anchor: Any): Required<DrawingAnchor> {
    const axis = (name: Axis): AnchorPosition => {
      const value = objectOf(anchor[name]) ?? {};
      const relativeTo = value.relativeTo ?? Anchor.DEFAULT_FROM[name];
      return has(value, "align") && !has(value, "offset") ? { relativeTo, align: value.align } : { relativeTo, offset: value.offset ?? 0 };
    };
    return {
      horizontal: axis("horizontal"),
      vertical: axis("vertical"),
      wrap: typeof anchor.wrap === "string" ? anchor.wrap : Anchor.DEFAULT_WRAP,
      allowOverlap: typeof anchor.allowOverlap === "boolean" ? anchor.allowOverlap : true,
    } as Required<DrawingAnchor>;
  },

  /**
   * Whether a vertical position aligns to the paragraph (named, or the default). The format's
   * schema allows it, but Word offers no such position, so the model refuses it and the
   * reader reads it as offset 0 and reports `layout-not-preserved`.
   */
  alignFromParagraph(axis: Axis, value: Any): boolean {
    return axis === "vertical" && (value.relativeTo ?? Anchor.DEFAULT_FROM.vertical) === "paragraph";
  },
};

const KEYS = ["horizontal", "vertical", "wrap", "allowOverlap"];
const AXES: Axis[] = ["horizontal", "vertical"];
const AXIS_KEYS = ["relativeTo", "offset", "align"];

function validateAxis(input: Any, path: string, axis: Axis): ValidationError[] {
  const value = objectOf(input);
  if (value === null) return [error(path, `anchor ${axis} must be an object ({relativeTo?, offset?} or {relativeTo?, align})`)];
  const errors: ValidationError[] = [];
  const unknown = unknownKeys(value, AXIS_KEYS);
  if (unknown > 0) errors.push(error(path, `anchor ${axis} takes relativeTo, offset and align only (${unknown} other key${plural(unknown)})`));
  if (has(value, "relativeTo") && !Anchor.FROM[axis].includes(value.relativeTo)) {
    errors.push(error(`${path}/relativeTo`, `anchor ${axis} relativeTo must be one of: ${Anchor.FROM[axis].join(", ")}`));
  }
  if (has(value, "offset") && has(value, "align")) errors.push(error(path, `anchor ${axis} takes offset or align, not both`));
  if (has(value, "align") && !Anchor.ALIGN[axis].includes(value.align)) {
    errors.push(error(`${path}/align`, `anchor ${axis} align must be one of: ${Anchor.ALIGN[axis].join(", ")}`));
  } else if (has(value, "align") && !has(value, "offset") && Anchor.alignFromParagraph(axis, value)) {
    errors.push(error(`${path}/align`, `anchor vertical align needs relativeTo ${Anchor.VERTICAL_ALIGN_FROM.join(", ")}: Word aligns nothing to a paragraph (use offset)`));
  }
  if (has(value, "offset")) {
    if (!isNumber(value.offset)) {
      errors.push(error(`${path}/offset`, `anchor ${axis} offset must be a number of points`, "anchor_offset_invalid"));
    } else if (Math.abs(value.offset) > Anchor.MAX_OFFSET) {
      errors.push(error(`${path}/offset`, `anchor ${axis} offset must be between -${Anchor.MAX_OFFSET} and ${Anchor.MAX_OFFSET} points`, "anchor_offset_invalid"));
    }
  }
  return errors;
}

function repairAxis(input: Any, path: string, axis: Axis, note: (at: string, message: string) => void): Record<string, unknown> {
  const from = Anchor.DEFAULT_FROM[axis];
  const value = objectOf(input);
  if (value === null) {
    note(path, `reset the anchor's ${axis} position to its default: it was not an object`);
    return { relativeTo: from, offset: 0 };
  }
  const out: Record<string, unknown> = {};
  if (has(value, "relativeTo")) {
    const known = Anchor.FROM[axis].includes(value.relativeTo);
    if (!known) note(`${path}/relativeTo`, `reset relativeTo to ${from}: it must be one of ${Anchor.FROM[axis].join(", ")}`);
    out.relativeTo = known ? value.relativeTo : from;
  }
  if (has(value, "offset")) {
    let offset = typeof value.offset === "string" && isNumeric(value.offset) ? Number(value.offset) : value.offset;
    if (!isNumber(offset)) {
      note(`${path}/offset`, "set the offset to 0: it must be a number of points");
      offset = 0;
    }
    if (Math.abs(offset) > Anchor.MAX_OFFSET) {
      note(`${path}/offset`, `clamped the offset to ${Anchor.MAX_OFFSET} points either way`);
      offset = offset < 0 ? -Anchor.MAX_OFFSET : Anchor.MAX_OFFSET;
    }
    out.offset = offset;
    if (has(value, "align")) note(`${path}/align`, "dropped align: the position has an offset");
  } else if (has(value, "align")) {
    if (Anchor.alignFromParagraph(axis, out)) {
      note(`${path}/align`, "set the offset to 0: Word aligns nothing vertically to a paragraph");
      out.offset = 0;
    } else if (Anchor.ALIGN[axis].includes(value.align)) {
      out.align = value.align;
    } else {
      note(`${path}/align`, `set the offset to 0: align must be one of ${Anchor.ALIGN[axis].join(", ")}`);
      out.offset = 0;
    }
  }
  const dropped = unknownKeys(value, AXIS_KEYS);
  if (dropped > 0) note(path, `dropped ${dropped} unknown ${axis} key${plural(dropped)}`);
  return out;
}

/** An object as PHP sees one: `{}` and an empty JSON array are the same empty object; null for anything else. */
export function objectOf(value: unknown): Record<string, Any> | null {
  if (isPlainObject(value)) return value;
  return Array.isArray(value) && value.length === 0 ? {} : null;
}

export function has(value: Any, key: string): boolean {
  return value[key] !== undefined;
}

export function isNumber(value: unknown): value is number {
  return typeof value === "number" && Number.isFinite(value);
}

export function unknownKeys(value: Record<string, unknown>, known: readonly string[]): number {
  return Object.keys(value).filter((key) => value[key] !== undefined && !known.includes(key)).length;
}

export function plural(n: number): string {
  return n === 1 ? "" : "s";
}

function error(path: string, message: string, code = "anchor_invalid"): ValidationError {
  return { path, message, code };
}
