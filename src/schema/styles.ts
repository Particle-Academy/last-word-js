import { isPlainObject, phpRound } from "../util";
import { isNum } from "./checks";
import type { DocStyles, DocStylesInForce, ValidationError } from "./types";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

export type StyleKey = keyof DocStyles;
export type StyleProperty = "size" | "spaceBefore" | "spaceAfter" | "lineHeight" | "indentLeft" | "indentRight";
export type StyleValues = Partial<Record<StyleProperty, number>>;

const heading = (size: number) => ({ size, spaceBefore: 12, spaceAfter: 6, lineHeight: 1.079 });

/** How many of the file's units one point is: half-points, twips, and 240ths of a line. */
const UNITS: Record<StyleProperty, number> = { size: 2, spaceBefore: 20, spaceAfter: 20, lineHeight: 240, indentLeft: 20, indentRight: 20 };

const has = (value: object, key: string): boolean => Object.prototype.hasOwnProperty.call(value, key);

/** An object, or the empty list a PHP app's empty object is in JSON. */
const isObject = (value: unknown): value is Record<string, unknown> => isPlainObject(value) || (Array.isArray(value) && value.length === 0);

/**
 * The sizes and spacing of a document: what it is written with when it says nothing, and what
 * its `styles` object may say instead. Mirrors PHP `Schema\Styles`.
 *
 * This is the only place these numbers stand. The writer makes its style definitions from them,
 * the validator takes the names and ranges from here, and an app reads them through
 * `Agent.styles()`. The PHP and Python packages hold the same table; test/fixtures/doc-styles.json,
 * shared with them byte for byte, fails in all three when one moves.
 */
export const Styles = {
  /** `defaultSize` when a document has none, in points. */
  DEFAULT_SIZE: 11,

  /**
   * By style, in points (`lineHeight` is a multiple). A list or a quote whose size is null is
   * set in the document's `defaultSize`, and a null space or line is the `paragraph`'s. A
   * list's `indentLeft` is the first level's; each level below adds as much again.
   */
  DEFAULTS: {
    title: { size: 28, spaceBefore: 0, spaceAfter: 12, lineHeight: 1.079 },
    heading1: heading(18),
    heading2: heading(16),
    heading3: heading(14),
    heading4: heading(13),
    heading5: heading(12),
    heading6: heading(11),
    paragraph: { spaceBefore: 0, spaceAfter: 8, lineHeight: 1.079 },
    list: { size: null, spaceBefore: 0, spaceAfter: 0, lineHeight: null, indentLeft: 36 },
    quote: { size: null, spaceBefore: null, spaceAfter: null, lineHeight: null, indentLeft: 36, indentRight: 0 },
    codeBlock: { size: 10, spaceBefore: 0, spaceAfter: 0, lineHeight: 1, indentLeft: 0, indentRight: 0 },
    inlineCode: { size: 10 },
    footnote: { size: 10, spaceBefore: 0, spaceAfter: 0, lineHeight: 1 },
  } as Readonly<Record<StyleKey, Readonly<Partial<Record<StyleProperty, number | null>>>>>,

  /** The least and the most each property may be: what Word itself takes. */
  LIMITS: {
    size: [1, 1638],
    spaceBefore: [0, 1584],
    spaceAfter: [0, 1584],
    lineHeight: [0.06, 132],
    indentLeft: [0, 1584],
    indentRight: [0, 1584],
  } as Readonly<Record<StyleProperty, readonly [number, number]>>,

  /** Every style, in the table's order. */
  keys(): StyleKey[] {
    return Object.keys(this.DEFAULTS) as StyleKey[];
  },

  /** The properties a style takes. */
  properties(style: StyleKey): StyleProperty[] {
    return Object.keys(this.DEFAULTS[style]) as StyleProperty[];
  },

  /** Whether a property may have this value. */
  allowed(property: StyleProperty, value: unknown): value is number {
    const [least, most] = this.LIMITS[property];
    return isNum(value) && (value as number) >= least && (value as number) <= most;
  },

  /** A value in the units the file holds it in: half-points for a size, 240ths for a line, else twips. */
  units(property: StyleProperty, value: number): number {
    // Held to what a 32-bit field takes: `defaultSize` has no upper limit.
    return Math.min(2147483647, phpRound(value * UNITS[property]));
  },

  /** What a document's `styles` say that can be used: known names, in range. */
  given(doc: Any): Partial<Record<StyleKey, StyleValues>> {
    const styles = isPlainObject(doc?.styles) ? doc.styles : {};
    const out: Partial<Record<StyleKey, StyleValues>> = {};
    for (const style of this.keys()) {
      const entry: unknown = has(styles, style) ? styles[style] : null;
      if (!isPlainObject(entry)) continue;
      const said: StyleValues = {};
      for (const property of this.properties(style)) {
        const value: unknown = has(entry, property) ? entry[property] : null;
        if (this.allowed(property, value)) said[property] = value;
      }
      if (Object.keys(said).length > 0) out[style] = said;
    }
    return out;
  },

  /**
   * Every size and space a document is written with: its own `styles` over the defaults.
   * Given back as `styles`, it changes nothing.
   */
  effective(doc: Any): DocStylesInForce {
    const said = this.given(doc);
    const size = isNum(doc?.defaultSize) && doc.defaultSize > 0 ? doc.defaultSize : this.DEFAULT_SIZE;
    const paragraph: StyleValues = { ...this.DEFAULTS.paragraph, ...said.paragraph } as StyleValues;
    const out: Record<string, StyleValues> = {};
    for (const style of this.keys()) {
      const values: StyleValues = {};
      for (const property of this.properties(style)) {
        values[property] = said[style]?.[property] ?? this.DEFAULTS[style][property] ?? (property === "size" ? size : paragraph[property]);
      }
      out[style] = values;
    }
    return out as unknown as DocStylesInForce;
  },

  /** What is wrong with a `styles` value, each with the keys that lead to it. */
  problems(styles: unknown): { at: string[]; message: string }[] {
    if (!isObject(styles)) return [{ at: [], message: "Doc `styles` must be an object ({heading1?, paragraph?, list?, ...})." }];
    const out: { at: string[]; message: string }[] = [];
    for (const [style, entry] of Object.entries(styles)) {
      if (!has(this.DEFAULTS, style)) {
        out.push({ at: [style], message: `There is no such style; use ${this.keys().join(", ")}.` });
        continue;
      }
      const names = this.properties(style as StyleKey);
      if (!isObject(entry)) {
        out.push({ at: [style], message: `\`${style}\` must be an object with any of ${names.join(", ")}.` });
        continue;
      }
      for (const [property, value] of Object.entries(entry)) {
        if (!(names as string[]).includes(property)) {
          const bodySize = style === "paragraph" && property === "size";
          const message = bodySize ? "The size of body text is the document's `defaultSize`." : `\`${style}\` takes ${names.join(", ")}.`;
          out.push({ at: [style, property], message });
        } else if (!this.allowed(property as StyleProperty, value)) {
          const [least, most] = this.LIMITS[property as StyleProperty];
          out.push({ at: [style, property], message: `\`${property}\` must be a number from ${least} to ${most}.` });
        }
      }
    }
    return out;
  },

  /** Where a problem is, as this package writes a path. */
  pathOf(at: string[]): string {
    return `/${["styles", ...at].join("/")}`;
  },

  /** `styles` without what validation refuses, and a note for each. Null when it is not an object. */
  repair(styles: unknown, notes: ValidationError[]): Record<string, unknown> | null {
    const wrong = this.problems(styles);
    for (const { at, message } of wrong) notes.push({ path: this.pathOf(at), message: `Dropped: ${message}` });
    if (!isObject(styles)) return null;
    const dropped = new Set(wrong.map(({ at }) => JSON.stringify(at)));
    const out: Record<string, unknown> = {};
    for (const [style, entry] of Object.entries(styles)) {
      if (dropped.has(JSON.stringify([style]))) continue;
      out[style] = Object.fromEntries(Object.entries(entry as object).filter(([property]) => !dropped.has(JSON.stringify([style, property]))));
    }
    return out;
  },

  /** One line for `describe()`, or null when the document sets none. */
  describe(doc: Any): string | null {
    const parts = Object.entries(this.given(doc)).map(
      ([style, values]) => `${style} (${Object.entries(values).map(([property, value]) => `${property} ${value}`).join(", ")})`,
    );
    return parts.length > 0 ? `Styles: ${parts.join(", ")}` : null;
  },
};
