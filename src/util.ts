/** Shared helpers mirroring PHP loose semantics. */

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

/** structuredClone with JSON fallback. */
export function clone<T>(v: T): T {
  return typeof structuredClone === "function"
    ? structuredClone(v)
    : (JSON.parse(JSON.stringify(v)) as T);
}
