import { ByText } from "../helpers/by-text";
import { isPlainObject } from "../util";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

/**
 * Content a file holds once and refers to many times -- a header many sections show, a
 * footnote marked twice, a chart drawn twice -- as the model needs it: a copy at each place,
 * so changing one never changes another. The first use of each is free: it is what the file
 * holds. Every other is charged its size as compact JSON against one budget, so a small file
 * cannot become a model of any size.
 */
export class Repeats {
  /** The budget unless the caller sets one: bytes of JSON, UTF-8, the bytes of images left out. */
  static readonly DEFAULT_MAX_BYTES = 20000000;

  private spent = 0;
  private sizes = new WeakMap<object, number>();
  private used = new WeakSet<object>();
  private texts = new ByText<number>();

  constructor(private readonly most: number = Repeats.DEFAULT_MAX_BYTES) {}

  /** Additional derived text shares the existing model-copy budget. */
  chargeBytes(bytes: number): boolean {
    if (bytes > this.most - this.spent) return false;
    this.spent += bytes;
    return true;
  }

  /** The content for one more place: itself the first time, then a copy, or null when that would be past the budget. */
  take<T extends object>(content: T): T | null {
    if (this.used.has(content)) return this.again(content);
    this.used.add(content);
    return content;
  }

  /** A copy, charged even if it is the first: null when it would be past the budget. `more` is what goes around it. */
  again<T extends object>(content: T, more = 0): T | null {
    let size = this.sizes.get(content);
    if (size === undefined) this.sizes.set(content, (size = jsonBytes(content, this.texts)));
    if (this.spent + size + more > this.most) return null;
    this.spent += size + more;
    return copyOf(content);
  }
}

/** A text at least this long is not repeated in the JSON of a header or a footnote: thousands of runs may share it. */
export const SHARED_TEXT = 256;

/**
 * The UTF-8 length of a value as compact JSON, without the bytes of any image in it: repeats
 * share those. A long text is measured once, in `texts`, and never in the JSON built here:
 * thousands of runs may share one link target, and all of them together fit in no string.
 */
export function jsonBytes(value: unknown, texts = new ByText<number>()): number {
  let long = 0;
  const json = JSON.stringify(value, function (this: Any, key, one) {
    if (key === "src" && this.type === "image") return "";
    if (typeof one !== "string" || one.length < SHARED_TEXT) return one;
    let size = texts.get(one);
    if (size === undefined) texts.add(one, (size = utf8(JSON.stringify(one)) - 2)); // its quotes are in the JSON
    long += size;
    return "";
  });
  return long + utf8(json);
}

function utf8(json: string): number {
  let bytes = 0;
  for (let i = 0; i < json.length; i++) {
    const code = json.charCodeAt(i);
    // A character past U+FFFF is a surrogate pair here, two code units, and four bytes.
    bytes += code < 0x80 ? 1 : code < 0x800 || (code >= 0xd800 && code <= 0xdfff) ? 2 : 3;
  }
  return bytes;
}

function copyOf<T>(value: T): T {
  if (Array.isArray(value)) return value.map(copyOf) as T;
  if (!isPlainObject(value)) return value;
  const out: Any = {};
  for (const key of Object.keys(value)) out[key] = copyOf((value as Any)[key]);
  return out;
}
