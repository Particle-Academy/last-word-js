import { isPlainObject } from "../util";
import { xmlChars } from "../helpers/xml";
import { plural } from "./anchor";
import { allRuns, mapRuns, type RunWhere } from "./run-walk";
import type { ValidationError } from "./types";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

const KEYS = ["id", "author", "initials", "date", "text", "replyTo", "done"];

/**
 * Refused anywhere in an author or initials: C0 and C1 controls, bidi marks, embeddings,
 * overrides and isolates (one can make a name display as another), zero-width characters and
 * joiners, the byte-order mark, line and paragraph separators, and the two noncharacters.
 * Written as code points, so nobody has to read an invisible character in this file.
 */
const NAME_REFUSED: [number, number][] = [
  [0x0000, 0x001f], [0x007f, 0x009f], [0x061c, 0x061c], [0x180e, 0x180e], [0x200b, 0x200f],
  [0x2028, 0x202e], [0x2060, 0x2069], [0xfeff, 0xfeff], [0xfffe, 0xffff],
];

/** Space characters refused at either end of an author or initials (inside, they are fine). */
const EDGE_SPACE: [number, number][] = [
  [0x0020, 0x0020], [0x00a0, 0x00a0], [0x1680, 0x1680], [0x2000, 0x200a], [0x202f, 0x202f], [0x205f, 0x205f], [0x3000, 0x3000],
];

/** Refused in a comment's text: what XML 1.0 cannot carry. Tab, LF and CR are fine. */
const TEXT_REFUSED: [number, number][] = [[0x0000, 0x0008], [0x000b, 0x000c], [0x000e, 0x001f], [0xfffe, 0xffff]];

/** Half of a surrogate pair on its own: not text. */
const LONE_SURROGATE: [number, number][] = [[0xd800, 0xdfff]];

const isIn = (ranges: [number, number][], char: string | undefined): boolean => {
  const code = char?.codePointAt(0);
  return code !== undefined && ranges.some(([from, to]) => code >= from && code <= to);
};

/**
 * Word review comments: the rules, in one place, for the validator, the repairer, the writer
 * and the reader. Mirrors PHP `Schema\Comments`, messages and codes included.
 *
 * A comment lives in the document's top-level `comments` list. The text it is about is the
 * BODY runs whose `comments` list names its id, consecutive in reading order, so a range may
 * cross paragraphs, list items and table cells, and comments may overlap. A run with
 * `text: ""` that names an id is a point. A reply names the first comment of its thread and
 * is anchored by nothing of its own.
 *
 * `author` and `initials` are display text a person or a file chose, never an identity.
 */
export const Comments = {
  MAX_COMMENTS: 10000,
  /** Comments one run may carry: how deep ranges may overlap. */
  MAX_PER_RUN: 32,
  /** Characters (code points) in one comment's text. */
  MAX_TEXT: 32768,
  MAX_AUTHOR: 255,
  MAX_INITIALS: 16,

  isId: (id: unknown): id is string => typeof id === "string" && /^[A-Za-z0-9][A-Za-z0-9_.-]{0,63}$/.test(id),

  /** An author (cap `MAX_AUTHOR`) or initials (cap `MAX_INITIALS`). */
  isName(name: unknown, cap: number): name is string {
    if (typeof name !== "string" || name === "" || name.length > 2 * cap) return false;
    const chars = [...name];
    if (chars.length > cap || chars.some((c) => isIn(NAME_REFUSED, c) || isIn(LONE_SURROGATE, c))) return false;
    return !isIn(EDGE_SPACE, chars[0]) && !isIn(EDGE_SPACE, chars[chars.length - 1]);
  },

  /** A name cleaned into one `isName()` accepts, or "" when nothing is left. */
  cleanName(name: string, cap: number): string {
    const chars = trimSpace([...name].filter((c) => !isIn(NAME_REFUSED, c) && !isIn(LONE_SURROGATE, c)));
    return (chars.length > cap ? trimSpace(chars.slice(0, cap)) : chars).join("");
  },

  /** An ISO 8601 date-time that exists, as `w:date` (xsd:dateTime) holds it. */
  isDate(date: unknown): date is string {
    const m = typeof date === "string" ? /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})(?:\.\d{1,7})?(?:Z|[+-](\d{2}):(\d{2}))?$/.exec(date) : null;
    if (m === null) return false;
    const [year, month, day, hour, minute, second, zoneHour, zoneMinute] = m.slice(1).map((v) => Number(v ?? 0)) as [number, number, number, number, number, number, number, number];
    const leap = (year % 4 === 0 && year % 100 !== 0) || year % 400 === 0;
    const days = [31, leap ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31][month - 1] ?? 0;
    return year >= 1 && day >= 1 && day <= days && hour <= 23 && minute <= 59 && second <= 59 && zoneHour <= 14 && zoneMinute <= 59;
  },

  /** Null when the text is fine, else the error code. */
  textProblem(text: unknown): "comment_text_invalid" | "comment_text_too_long" | null {
    if (typeof text !== "string") return "comment_text_invalid";
    let length = 0;
    for (const c of text) {
      if (isIn(TEXT_REFUSED, c) || isIn(LONE_SURROGATE, c)) return "comment_text_invalid";
      length++;
    }
    return length > Comments.MAX_TEXT ? "comment_text_too_long" : null;
  },

  /** Text cleaned for the model: what XML cannot carry removed, line ends as "\n". */
  cleanText(text: string): string {
    return [...xmlChars(text.split("\r\n").join("\n").split("\r").join("\n"))].filter((c) => !isIn(LONE_SURROGATE, c)).join("");
  },

  /** The document's comments, by id, for the ones well-formed enough to anchor to. First wins on a duplicate. */
  index(doc: Any): Map<string, { index: number; reply: boolean }> {
    const out = new Map<string, { index: number; reply: boolean }>();
    (listOf(doc.comments) ?? []).forEach((comment, i) => {
      if (isPlainObject(comment) && Comments.isId(comment.id) && !out.has(comment.id)) out.set(comment.id, { index: i, reply: comment.replyTo !== undefined });
    });
    return out;
  },

  /**
   * Every error the comments make: the list, each comment, each anchor, and what only the
   * whole document can say (every thread anchored, every range unbroken).
   */
  validate(doc: Any): ValidationError[] {
    const errors: ValidationError[] = [];
    const bad = (path: string, message: string, code: string): void => void errors.push({ path, message, code });
    const list = doc.comments === undefined ? [] : listOf(doc.comments);
    if (list === null) bad("/comments", "comments must be a list of {id, author, text, ...} objects", "comment_invalid");
    const comments = list ?? [];
    if (comments.length > Comments.MAX_COMMENTS) bad("/comments", `a document holds at most ${Comments.MAX_COMMENTS} comments`, "comment_count_exceeded");

    const ids = new Map<string, number>();
    comments.forEach((comment, i) => {
      const at = `/comments/${i}`;
      if (!isPlainObject(comment) || Object.keys(comment).length === 0) {
        bad(at, 'a comment must be an object: {"id": "c1", "author": "Ann", "text": "..."}', "comment_invalid");
        return;
      }
      for (const key of Object.keys(comment)) {
        if (!KEYS.includes(key) && comment[key] !== undefined) bad(`${at}/${key}`, `a comment has no "${key}"; it takes ${KEYS.join(", ")}`, "comment_invalid");
      }
      const { id, author, initials, date, text, done } = comment;
      if (!Comments.isId(id)) {
        bad(`${at}/id`, 'comment id must be a letter or digit, then up to 63 letters, digits, "_", "." or "-" (ASCII)', "comment_id_invalid");
      } else if (ids.has(id)) {
        bad(`${at}/id`, `comment id "${id}" is already used by /comments/${ids.get(id)}`, "comment_id_duplicate");
      } else {
        ids.set(id, i);
      }
      if (!Comments.isName(author, Comments.MAX_AUTHOR)) {
        bad(`${at}/author`, `comment author must be 1-${Comments.MAX_AUTHOR} characters of text, with no control, bidi or zero-width characters and no space at either end`, "comment_author_invalid");
      }
      if (initials !== undefined && !Comments.isName(initials, Comments.MAX_INITIALS)) {
        bad(`${at}/initials`, `comment initials must be 1-${Comments.MAX_INITIALS} characters, with the same rules as author (or omitted)`, "comment_initials_invalid");
      }
      if (date !== undefined && !Comments.isDate(date)) {
        bad(`${at}/date`, 'comment date must be an ISO 8601 date-time such as "2026-11-21T09:30:00Z" (or omitted)', "comment_date_invalid");
      }
      const problem = Comments.textProblem(text);
      if (problem === "comment_text_too_long") bad(`${at}/text`, `comment text is at most ${Comments.MAX_TEXT} characters`, problem);
      else if (problem !== null) bad(`${at}/text`, 'comment requires "text": UTF-8 text without control characters other than tab and newline', problem);
      if (done !== undefined && typeof done !== "boolean") bad(`${at}/done`, "comment done must be a boolean", "comment_invalid");
    });

    // Threads: a reply names a comment that exists, is not itself, and is not a reply.
    const index = Comments.index(doc);
    comments.forEach((comment, i) => {
      if (!isPlainObject(comment) || comment.replyTo === undefined) return;
      const root = index.get(comment.replyTo);
      if (root === undefined || comment.replyTo === comment.id || root.reply) {
        bad(`/comments/${i}/replyTo`, "replyTo must name the first comment of a thread: an existing comment that is not itself a reply", "comment_reply_invalid");
      }
    });

    // Anchors, in body order.
    const last = new Map<string, number>(); // id => body ordinal of the last run that named it
    let ordinal = 0;
    for (const { run, path, where } of allRuns(doc)) {
      const mine = where === "body" ? ordinal++ : -1;
      if (run.comments === undefined) continue;
      const at = `${path}/comments`;
      if (where !== "body") {
        bad(at, OUTSIDE_BODY[where], "comment_outside_body");
        continue;
      }
      const names = listOf(run.comments);
      if (names === null || names.some((name) => typeof name !== "string") || new Set(names).size !== names.length) {
        bad(at, 'run comments must be a list of distinct comment ids, e.g. ["c1"]', "comment_anchor_invalid");
        continue;
      }
      if (names.length > Comments.MAX_PER_RUN) {
        bad(at, `a run is part of at most ${Comments.MAX_PER_RUN} comments`, "comment_overlap_exceeded");
        continue;
      }
      for (const name of names as string[]) {
        const entry = index.get(name);
        if (entry === undefined) {
          // Never echo an arbitrary string back.
          bad(at, Comments.isId(name) ? `no comment has the id "${name}"` : "an anchor names something that is not a comment id", "comment_unknown");
          continue;
        }
        if (entry.reply) {
          bad(at, `comment "${name}" is a reply: it is anchored by its thread, so name the thread's first comment instead`, "comment_reply_anchored");
          continue;
        }
        if ((last.get(name) ?? mine - 1) !== mine - 1) {
          bad(at, `comment "${name}" covers runs that are not consecutive: a range has no gaps; split it into two comments`, "comment_range_broken");
        }
        last.set(name, mine);
      }
    }
    for (const [id, entry] of index) {
      if (entry.reply || last.has(id)) continue;
      const message = `comment "${id}" is anchored by no run: put "${id}" in the comments of the runs it is about (or a run with text "" for a point)`;
      bad(`/comments/${entry.index}`, message, "comment_unanchored");
    }
    return errors;
  },

  /**
   * Repair what can be repaired without guessing: an author's or initials' refused characters
   * go; an anchor outside body text goes; an id that names no comment, a reply or a duplicate
   * leaves the run; a range keeps its first unbroken stretch; and a comment nothing anchors
   * goes, with its replies. An author with nothing left is NOT invented: that stays an error.
   */
  repair(input: Any, notes: ValidationError[]): Any {
    let doc = input;
    const note = (path: string, message: string): void => void notes.push({ path, message });
    if (Array.isArray(doc.comments)) {
      const comments = doc.comments.map((comment: Any, i: number) => {
        if (!isPlainObject(comment)) return comment;
        const out: Any = { ...comment };
        for (const [key, cap] of [["author", Comments.MAX_AUTHOR], ["initials", Comments.MAX_INITIALS]] as const) {
          if (typeof out[key] !== "string" || Comments.isName(out[key], cap)) continue;
          const clean = Comments.cleanName(out[key], cap);
          if (clean !== "") {
            out[key] = clean;
            note(`/comments/${i}/${key}`, `removed control, bidi and zero-width characters and edge spaces from the ${key}`);
          } else if (key === "initials") {
            delete out.initials;
            note(`/comments/${i}/initials`, "dropped initials with no usable characters");
          }
        }
        return out;
      });
      doc = { ...doc, comments };
    }

    const index = Comments.index(doc);
    const last = new Map<string, number>();
    const closed = new Set<string>();
    let ordinal = 0;
    doc = mapRuns(doc, (run, path, where) => {
      const mine = where === "body" ? ordinal++ : -1;
      if (run.comments === undefined) return run;
      const { comments, ...rest } = run;
      if (where !== "body" || typeof comments !== "object" || comments === null) {
        note(`${path}/comments`, where === "body" ? "dropped run comments that are not a list" : "dropped comments outside body text");
        return rest;
      }
      const kept: string[] = [];
      for (const name of Object.values(comments) as Any[]) {
        const entry = typeof name === "string" ? index.get(name) : undefined;
        let ok = entry !== undefined && !entry.reply && !kept.includes(name) && !closed.has(name) && kept.length < Comments.MAX_PER_RUN;
        if (ok && (last.get(name) ?? mine - 1) !== mine - 1) {
          closed.add(name); // the range broke: keep its first stretch
          ok = false;
        }
        if (!ok) {
          note(`${path}/comments`, `dropped ${Comments.isId(name) ? `"${name}"` : "a non-id"} from the run: no such comment, a reply, a repeat, past a broken range or over the cap`);
          continue;
        }
        kept.push(name);
        last.set(name, mine);
      }
      return kept.length === 0 ? rest : { ...rest, comments: kept };
    });

    if (!Array.isArray(doc.comments)) return doc;
    const comments = doc.comments.filter((comment: Any, i: number) => {
      const root = isPlainObject(comment) ? (comment.replyTo !== undefined ? comment.replyTo : comment.id) : null;
      const entry = typeof root === "string" ? index.get(root) : undefined;
      if (entry === undefined || entry.reply || last.has(root)) return true;
      note(`/comments/${i}`, `dropped a comment that no run anchors${root !== comment.id ? " (a reply to one)" : ""}`);
      return false;
    });
    return { ...doc, comments };
  },

  /** What describe() says: "Comments: 7 (1 reply, 1 done)", or null without any. */
  describe(doc: Any): string | null {
    const comments: Any[] = Array.isArray(doc?.comments) ? doc.comments : [];
    if (comments.length === 0) return null;
    const replies = comments.filter((c) => isPlainObject(c) && c.replyTo !== undefined).length;
    const done = comments.filter((c) => isPlainObject(c) && c.done === true).length;
    const parts = [replies > 0 ? `${replies} repl${replies === 1 ? "y" : "ies"}` : "", done > 0 ? `${done} done` : ""].filter((part) => part !== "");
    return `Comments: ${comments.length}${parts.length > 0 ? ` (${parts.join(", ")})` : ""}`;
  },
};

const OUTSIDE_BODY: Record<Exclude<RunWhere, "body">, string> = {
  band: "a header or footer cannot hold a comment (Word allows comments in body text only)",
  textbox: "a text box cannot hold a comment here; comment on body text beside it instead",
  footnote: "a footnote cannot hold a comment here; comment on the footnote mark in the body instead",
};

/** Whether text a person reads to tell whose or what this is holds no refused character. */
export function isDisplayText(text: string): boolean {
  return ![...text].some((c) => isIn(NAME_REFUSED, c) || isIn(LONE_SURROGATE, c));
}

/** A list as PHP sees one: an empty object is the same empty list; null for anything else. */
function listOf(value: unknown): Any[] | null {
  if (Array.isArray(value)) return value;
  return isPlainObject(value) && Object.keys(value).length === 0 ? [] : null;
}

function trimSpace(chars: string[]): string[] {
  let [from, to] = [0, chars.length];
  while (from < to && isIn(EDGE_SPACE, chars[from])) from++;
  while (to > from && isIn(EDGE_SPACE, chars[to - 1])) to--;
  return chars.slice(from, to);
}
