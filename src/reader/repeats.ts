import { isPlainObject } from "../util";
import { MEDIA_TOTAL_LIMIT } from "../writer/template-section";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

/**
 * Content a file holds once and refers to many times -- a header many sections show, a
 * footnote marked twice -- as the model needs it: a copy at each place, so changing one never
 * changes another. The copies share their strings, and there is a most they may add up to,
 * so a small file cannot become a model of any size. The first use of each is free of that
 * limit: it is what the file holds.
 */
export class Repeats {
  /** Objects, arrays and values the copies may hold in all, and characters of text. */
  static readonly MAX_VALUES = 2000000;
  static readonly MAX_CHARS = 33554432;

  private values = 0;
  private chars = 0;
  /** Image bytes of headers and footers, over every use: validation counts each, the first too. */
  private media = 0;
  private known = new Map<object, { size: Size; used: boolean }>();

  /** The content for one more place, or null when it would be past the limit. */
  take<T extends object>(content: T, band: boolean): T | null {
    let entry = this.known.get(content);
    if (entry === undefined) this.known.set(content, (entry = { size: sizeOf(content), used: false }));
    const { size, used } = entry;
    if (band && this.media + size.media > MEDIA_TOTAL_LIMIT) return null;
    if (used && (this.values + size.values > Repeats.MAX_VALUES || this.chars + size.chars > Repeats.MAX_CHARS)) return null;
    if (band) this.media += size.media;
    entry.used = true;
    if (!used) return content;
    this.values += size.values;
    this.chars += size.chars;
    return copyOf(content);
  }
}

interface Size {
  values: number;
  chars: number;
  media: number;
}

function sizeOf(content: object): Size {
  const size = { values: 0, chars: 0, media: 0 };
  const stack: unknown[] = [content];
  while (stack.length > 0) {
    const value = stack.pop();
    size.values++;
    if (typeof value === "string") size.chars += value.length;
    else if (Array.isArray(value)) for (const one of value) stack.push(one);
    else if (isPlainObject(value)) {
      if ((value as Any).type === "image") size.media += bytesOf((value as Any).src);
      for (const one of Object.values(value)) stack.push(one);
    }
  }
  return size;
}

/** The bytes a base64 data URL holds. */
function bytesOf(src: string): number {
  const length = src.length - src.indexOf(",") - 1;
  return (length / 4) * 3 - (src.endsWith("==") ? 2 : src.endsWith("=") ? 1 : 0);
}

function copyOf<T>(value: T): T {
  if (Array.isArray(value)) return value.map(copyOf) as T;
  if (!isPlainObject(value)) return value;
  const out: Any = {};
  for (const key of Object.keys(value)) out[key] = copyOf((value as Any)[key]);
  return out;
}
