/** Shared helpers mirroring PHP loose semantics. */

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

// eslint-disable-next-line @typescript-eslint/no-explicit-any
export function isPlainObject(value: unknown): value is Record<string, any> {
  return typeof value === "object" && value !== null && !Array.isArray(value);
}

/** PHP `is_numeric` (approx): number, or numeric string with optional leading ws. */
export function isNumeric(v: unknown): boolean {
  if (typeof v === "number") return Number.isFinite(v);
  if (typeof v !== "string") return false;
  return /^\s*[+-]?(\d+(\.\d+)?|\.\d+)([eE][+-]?\d+)?$/.test(v);
}

/** PHP's `(bool)` cast, which differs from JavaScript's on `"0"` and an empty list. */
export function phpTruthy(v: unknown): boolean {
  return Boolean(v) && v !== "0" && !(typeof v === "object" && Object.keys(v as object).length === 0);
}

/** PHP's `(int) round()`: halves go away from zero, where `Math.round` sends them up. */
export function phpRound(v: number): number {
  return v < 0 ? -Math.round(-v) : Math.round(v);
}

/** PHP's `round($v, 2)`, whose halves are judged on the decimal the double prints as; never -0. */
export function phpRound2(v: number): number {
  return phpRound(Number((v * 100).toPrecision(15))) / 100 + 0;
}

/** Adds every item of a list to another. Not `push(...items)`: that passes each one as an argument, and a long list overflows the stack. */
export function append<T>(list: T[], items: Iterable<T>): void {
  for (const item of items) list.push(item);
}

/** Any value as text: "" for what has none, such as an object whose own `toString` is not a function. */
export function asText(v: unknown): string {
  try {
    return String(v ?? "");
  } catch {
    return "";
  }
}

/**
 * PHP `trim()` with its default characters: space, tab, LF, CR, NUL and vertical tab, not
 * JavaScript's wider white space. A loop and not a pattern: `[...]+$` starts again at every
 * character of a long run of spaces that something follows, so 80 KB of them in a file held
 * a read for eight seconds.
 */
export function phpTrim(s: string): string {
  return trimEndOf(trimStartOf(s, PHP_SPACE), PHP_SPACE);
}

const PHP_SPACE = " \t\n\r\0\x0B";

/** PHP `ltrim($s, $chars)`, in one pass. */
export function trimStartOf(s: string, chars: string): string {
  let start = 0;
  while (start < s.length && chars.includes(s[start]!)) start++;
  return s.slice(start);
}

/** PHP `rtrim($s, $chars)`, in one pass. */
export function trimEndOf(s: string, chars: string): string {
  let end = s.length;
  while (end > 0 && chars.includes(s[end - 1]!)) end--;
  return s.slice(0, end);
}

/** A deep copy that shares its strings with the original: structuredClone() copies one for each place it is in. */
export function clone<T>(v: T, copies = new Map<unknown, unknown>()): T {
  if (typeof v !== "object" || v === null) {
    if (typeof v === "function" || typeof v === "symbol") structuredClone(v); // throws, as for any value that is no data
    return v;
  }
  const known = copies.get(v);
  if (known !== undefined) return known as T;
  // A Date, a Map or the like, which no document holds.
  if (!Array.isArray(v) && ![Object.prototype, null].includes(Object.getPrototypeOf(v))) return structuredClone(v);
  const out: Any = Array.isArray(v) ? [] : {};
  copies.set(v, out);
  if (Array.isArray(v)) for (const one of v) out.push(clone(one, copies));
  else for (const key of Object.keys(v)) put(out, key, clone((v as Any)[key], copies));
  return out;
}

/** Set a key as data: `__proto__` too, which a plain assignment would take for the prototype. */
function put(out: Any, key: string, value: unknown): void {
  if (key === "__proto__") Object.defineProperty(out, key, { value, enumerable: true, configurable: true, writable: true });
  else out[key] = value;
}
