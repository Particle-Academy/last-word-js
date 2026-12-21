import { type Any, entriesOf, get, has, isArr, isDigits, isList, phpInt, valuesOf, withKey, withoutKey } from "./php";
import type { DocOpKind } from "./types";

/**
 * Apply `DocOpSchema` ops to a Last Word document, returning a new document.
 * Mirrors PHP `LastWord\Ops\DocReducer` as of 0.6.3, op for op (pinned against
 * the PHP package by `tests/doc-ops-parity.test.ts`).
 *
 * Pure: the input is never modified. An op whose `path` does not reach a list of
 * the kind it edits, or whose index is out of range, is skipped, so a replayed
 * history degrades rather than throws. Unchanged parts of the input are shared
 * with the result rather than copied, as in any immutable reducer: nothing here
 * mutates either, but a caller that mutates a result in place reaches into the
 * input too.
 *
 * ## Paths
 *
 * A list op names the LIST it edits with a JSON Pointer, and the item by index
 * in it:
 *
 * | op | path ends in | e.g. |
 * |---|---|---|
 * | `blocks.*` | `blocks` | `/blocks`, `/blocks/4/blocks` (a quote), `/blocks/2/rows/1/cells/0/blocks` |
 * | `items.*` | `items` or `children` | `/blocks/3/items`, `/blocks/3/items/0/children` |
 * | `rows.*` | `rows` | `/blocks/2/rows` |
 * | `cells.*` | `cells` | `/blocks/2/rows/1/cells` |
 *
 * Each kind has `insert {path, index, <value>}`, `remove {path, index}`,
 * `move {path, from, to}` and `replace {path, index, <value>}`, where the value
 * key is `block`, `item`, `row` or `cell`. Inserting into a `children` list that
 * is not there yet creates it.
 *
 * A position (`index`, `from`, `to`) is an integer or a string of digits; an op
 * carrying anything else is skipped rather than read as 0. An `op`, `path` or
 * `doc.set` `key` that is not a string skips the op too.
 */
export const DocReducer = {
  /** List kind => [the value key its ops carry, the path tokens a list of that kind ends in]. */
  KINDS: {
    blocks: ["block", ["blocks"]],
    items: ["item", ["items", "children"]],
    rows: ["row", ["rows"]],
    cells: ["cell", ["cells"]],
  } as const satisfies Record<DocOpKind, readonly [string, readonly string[]]>,

  /**
   * Why an op was skipped: the closed list of codes `applyAllWithReport()`
   * reports, each with what it means. PHP `DocReducer::SKIP_CODES`, word for word.
   */
  SKIP_CODES: {
    "unknown-op": "`op` is not a string naming an op in the op schema",
    "invalid-doc": "a doc.replace whose `doc` is not an object",
    "invalid-key": "a doc.set whose `key` is not a non-empty string, or is `blocks`",
    "invalid-path": "`path` is not a string holding a JSON Pointer",
    "wrong-list-kind": "`path` ends in a list of another kind than the op edits (an items op at /blocks)",
    "path-unresolved": "`path` leads nowhere in the document, or to a list that is not there for an op other than insert",
    "not-a-list": "`path` leads to a value that is not a list",
    "missing-value": "the op does not carry its value under the key its kind uses (`block`, `item`, `row`, `cell`)",
    "invalid-index": "`index`, `from` or `to` is missing where required, or not a 0-based integer",
    "index-out-of-range": "`index` or `from` is an integer outside the list",
  } as const satisfies Record<string, string>,

  applyAll(doc: Any, ops: readonly Any[]): Any {
    return DocReducer.applyAllWithReport(doc, ops).document;
  },

  /**
   * `applyAll()`, plus each op it skipped: `{index, op, code, reason}`, where
   * `index` is the op's position in `ops`, `op` its name (null when not a
   * string), `code` one of `SKIP_CODES` and `reason` a message. The same
   * decision skips the op and writes the entry, so the document is always the
   * one `applyAll()` returns. Mirrors PHP `DocReducer::applyAllWithReport()`.
   */
  applyAllWithReport(doc: Any, ops: readonly Any[]): { document: Any; skipped: SkippedOp[] } {
    const skipped: SkippedOp[] = [];

    ops.forEach((op, index) => {
      const [next, skip] = step(doc, op);
      doc = next;

      if (skip !== null) {
        skipped.push({ index, op: typeof get(op, "op") === "string" ? (op.op as string) : null, code: skip[0], reason: skip[1] });
      }
    });

    return { document: doc, skipped };
  },

  apply(doc: Any, op: Any): Any {
    return step(doc, op)[0];
  },

  /** RFC 6901 JSON Pointer tokens, or null for a pointer that is not one. */
  tokens(pointer: string): string[] | null {
    if (pointer === "" || pointer[0] !== "/") {
      return null;
    }

    return pointer
      .slice(1)
      .split("/")
      .map((token) => token.split("~1").join("/").split("~0").join("~"));
  },
};

const ACTIONS = ["insert", "remove", "move", "replace"];

/** A skip code. */
export type SkipCode = keyof typeof DocReducer.SKIP_CODES;

/** One op `applyAllWithReport()` / `Agent.reduceWithReport()` skipped. */
export interface SkippedOp {
  /** The op's position in the list (0 for a single op). */
  index: number;
  /** The op's name, or null when `op` is not a string. */
  op: string | null;
  code: SkipCode;
  /** A message for a person; the same words PHP gives. */
  reason: string;
}

/** Why an op was skipped, as `[code, reason]`. */
type Skip = [SkipCode, string];

/** A mutable slot the walk writes the reason into. */
type SkipSlot = { skip: Skip | null };

const UNRESOLVED: Skip = ["path-unresolved", "The path does not lead to a list in this document."];

/**
 * Apply one op: the document, and null or why the op was skipped. A skipped op
 * leaves the document as it was. PHP `DocReducer::step()`.
 */
function step(doc: Any, op: Any): [Any, Skip | null] {
  // Strings only: PHP casting an array to string gives "Array" and a warning.
  const name = typeof get(op, "op") === "string" ? (op.op as string) : "";

  if (name === "doc.replace") {
    return isArr(get(op, "doc")) ? [op.doc, null] : [doc, ["invalid-doc", "doc.replace needs a `doc` object."]];
  }

  if (name === "doc.set") {
    // A string key only: PHP's `(string) true` is "1", which set a key "1".
    const key = typeof get(op, "key") === "string" ? (op.key as string) : "";

    if (key === "" || key === "blocks") {
      return [doc, ["invalid-key", "doc.set needs a string `key` other than `blocks`."]];
    }

    if (get(op, "value") === null) {
      return [withoutKey(doc, key), null];
    }

    return [withKey(doc, key, op.value), null];
  }

  const dot = name.indexOf(".");
  const kind = dot === -1 ? name : name.slice(0, dot);
  const action = dot === -1 ? "" : name.slice(dot + 1);

  if (!Object.prototype.hasOwnProperty.call(DocReducer.KINDS, kind) || !ACTIONS.includes(action)) {
    return [doc, ["unknown-op", "Not an op in the op schema."]];
  }

  const [valueKey, ends] = DocReducer.KINDS[kind as DocOpKind];
  const tokens = typeof get(op, "path") === "string" ? DocReducer.tokens(op.path) : null;

  if (tokens === null || tokens.length === 0) {
    return [doc, ["invalid-path", "`path` is not a JSON Pointer."]];
  }

  if (!(ends as readonly string[]).includes(tokens[tokens.length - 1]!)) {
    const list = (ends as readonly string[]).map((end) => `/${end}`).join(" or ");
    return [doc, ["wrong-list-kind", `${kind} ops edit a list whose path ends in ${list}.`]];
  }

  const slot: SkipSlot = { skip: null };
  const edited = edit(doc, tokens, (list) => editList(list, name, action, op, valueKey, slot), slot);

  return slot.skip === null ? [edited, null] : [doc, slot.skip];
}

/**
 * Walk to the list at `tokens` and replace it with `change(list)`. A null
 * result (or an unreachable path) leaves the document as it was, and puts why
 * in `slot`.
 *
 * A list is reached by position only. A token that is not digits on a non-empty
 * list (the `blocks` in `/blocks/blocks`) does not resolve, and the op is
 * skipped; before PHP 0.6.3 the insert turned the blocks list into a map. An
 * EMPTY list still takes a name, as in PHP, which cannot tell `[]` from `{}`.
 */
function edit(node: Any, tokens: readonly string[], change: (list: Any[] | null) => Any[] | null, slot: SkipSlot): Any {
  const [token, ...rest] = tokens as [string, ...string[]];

  if (isList(node) && !isDigits(token) && entriesOf(node).length > 0) {
    slot.skip = UNRESOLVED;
    return node;
  }

  const key = isList(node) && isDigits(token) ? String(phpInt(token)) : token;

  if (rest.length === 0) {
    const current = get(node, key);

    if (current !== null && (!isArr(current) || !isList(current))) {
      slot.skip = ["not-a-list", "The path leads to something that is not a list."];
      return node;
    }

    const changed = change(current === null ? null : valuesOf(current));

    return changed !== null ? withKey(node, key, changed) : node;
  }

  const next = get(node, key);

  if (!isArr(next)) {
    slot.skip = UNRESOLVED;
    return node;
  }

  const edited = edit(next, rest, change, slot);

  return edited === next ? node : withKey(node, key, edited);
}

/** The edited list, or null with `slot.skip` set to why the op cannot apply. */
function editList(list: Any[] | null, name: string, action: string, op: Any, valueKey: string, slot: SkipSlot): Any[] | null {
  if (list === null && action !== "insert") {
    slot.skip = UNRESOLVED;
    return null;
  }

  const out = list === null ? [] : list.slice();
  const count = out.length;
  const noValue: Skip = ["missing-value", `${name} carries its value under \`${valueKey}\`.`];

  switch (action) {
    case "insert": {
      if (!has(op, valueKey)) {
        slot.skip = noValue;
        return null;
      }
      // A missing index appends; one that is present but not a position skips.
      const index = has(op, "index") ? position(op.index) : count;
      if (index === null) {
        slot.skip = notAPosition("index");
        return null;
      }
      out.splice(Math.max(0, Math.min(count, index)), 0, op[valueKey]);

      return out;
    }

    case "remove": {
      const index = position(get(op, "index"));
      if ((slot.skip = outside("index", index, count)) !== null) {
        return null;
      }
      out.splice(index!, 1);

      return out;
    }

    case "replace": {
      const index = position(get(op, "index"));
      if ((slot.skip = outside("index", index, count)) !== null) {
        return null;
      }
      if (!has(op, valueKey)) {
        slot.skip = noValue;
        return null;
      }
      out[index!] = op[valueKey];

      return out;
    }

    case "move": {
      const from = position(get(op, "from"));
      if ((slot.skip = outside("from", from, count)) !== null) {
        return null;
      }
      // A missing `to` stays put; one that is present but not a position skips.
      const to = has(op, "to") ? position(op.to) : from;
      if (to === null) {
        slot.skip = notAPosition("to");
        return null;
      }
      const [moved] = out.splice(from!, 1);
      out.splice(Math.max(0, Math.min(out.length, to)), 0, moved);

      return out;
    }
  }

  // Unreachable: step() only passes the four actions.
  slot.skip = ["unknown-op", "Not an op in the op schema."];
  return null;
}

/** Null when `value` is an index into a list of `count`, else why not. */
function outside(field: string, value: number | null, count: number): Skip | null {
  if (value === null) {
    return notAPosition(field);
  }

  return value < 0 || value >= count ? ["index-out-of-range", `\`${field}\` ${value} is outside a list of ${count}.`] : null;
}

function notAPosition(field: string): Skip {
  return ["invalid-index", `\`${field}\` is not a 0-based integer.`];
}

/**
 * PHP `DocReducer::position()`: an int, or a string of digits. Anything else is
 * null, so an op carrying one is skipped — PHP's `(int) "abc"` is 0, which
 * edited the first item before 0.6.2.
 *
 * PHP's `is_int` sees the JSON literal `2.0` as a float and skips it; a JS
 * number cannot say how it was written, so `2.0` is the integer 2 here. A JSON
 * integer past 2^63 is a float to PHP and is skipped by both.
 */
function position(value: unknown): number | null {
  if (typeof value === "number") {
    return Number.isInteger(value) && Math.abs(value) < 2 ** 63 ? value : null;
  }

  return typeof value === "string" && isDigits(value) ? phpInt(value) : null;
}
