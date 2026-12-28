import { asText, isPlainObject } from "../util";
import { has, objectOf } from "./anchor";
import { BOX_EDGES, HEX, checkBorders, cleanBorders } from "./checks";
import { Comments, isDisplayText } from "./comments";
import { MAX_WALK_DEPTH, mapOwners } from "./run-walk";
import type { Block, ValidationError } from "./types";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

/** Set on an owner whose mark is deleted, while a list of blocks is being accepted. */
const MARK_GONE = Symbol("mark deleted");
/** Marks a run `fromRead()` accepted away, for the sweep that removes it. */
const GONE = Symbol("revision gone");

/**
 * Word tracked changes (revisions) in the model: the rules the validator holds them to, what
 * accepting them leaves, and the read-side normalisation that keeps whatever a file holds
 * inside those rules. Mirrors PHP `Schema\Revisions`, messages and codes included.
 *
 * A run's `revision` has up to five entries: `insert`, `delete` (its text is still here),
 * `moveFrom` / `moveTo` (tied by `name`) and `format` (`from` is the formatting before). A
 * paragraph's or heading's holds `insert` and `delete` (its MARK's) and `format`; a list
 * item's the first two. Runs that carry the same id are ONE revision. Body text and
 * footnotes only; a move is body text only.
 *
 * `author` is display text a person or a file chose, never an identity.
 */
export const Revisions = {
  /** Revisions in one document: distinct ids, every kind together. */
  MAX_REVISIONS: 10000,
  MAX_AUTHOR: Comments.MAX_AUTHOR,
  /** What `read()` calls an author it could not keep. */
  UNKNOWN_AUTHOR: "Unknown",

  /** The kinds a run may carry, in the order `read()` writes them. */
  RUN_KINDS: ["insert", "delete", "moveFrom", "moveTo", "format"],
  PARAGRAPH_KINDS: ["insert", "delete", "format"],
  ITEM_KINDS: ["insert", "delete"],

  /** What a run's `format.from` may hold: the run's formatting keys, less `link`. */
  RUN_FORMAT_KEYS: ["bold", "italic", "underline", "strike", "code", "smallCaps", "color", "highlight", "size", "font", "letterSpacing"],
  PARAGRAPH_FORMAT_KEYS: ["align", "spaceBefore", "spaceAfter", "lineHeight", "indentLeft", "indentRight", "keepNext", "shading", "borders"],

  /** Every rule a revision is held to. Linear: each id and move name is looked up, never searched for. */
  validate(doc: Any): ValidationError[] {
    const errors: ValidationError[] = [];
    const bad = (path: string, message: string, code: string): void => void errors.push({ path, message, code });
    const ids = new Map<string, { sig: string; owner: string; index: number; link: string | null; arrival: string | null; run: boolean }>();
    interface End {
      at: number;
      path: string;
      text: string[];
    }
    const moves = new Map<string, { from: End | null; to: End | null; broken: boolean }>();
    let ordinal = 0; // body runs in reading order: what a move range is consecutive in

    const seeId = (id: string, sig: string, owner: string, index: number, link: string | null, arrival: string | null, run: boolean, path: string): void => {
      const seen = ids.get(id);
      if (seen === undefined) {
        ids.set(id, { sig, owner, index, link, arrival, run });
        return;
      }
      if (seen.sig !== sig || !run || !seen.run || sig.startsWith("format|")) {
        bad(path, `revision id "${id}" is used by another revision; every revision needs its own id`, "revision_id_duplicate");
        return;
      }
      if (seen.owner !== owner || seen.index !== index - 1 || seen.link !== link || seen.arrival !== arrival) {
        bad(path, `the runs of revision "${id}" must be consecutive runs of one paragraph with the same link (and, for a deletion, the same insertion); give this run its own id`, "revision_range_broken");
        seen.owner = ""; // report a break once, not once per run after it
        return;
      }
      seen.index = index;
    };

    mapOwners(
      doc,
      (owner, path, where, kind) => {
        if (!has(owner, "revision")) return owner;
        const at = `${path}/revision`;
        if (where === "band") {
          bad(at, "a header or footer cannot carry tracked changes", "revision_in_band");
          return owner;
        }
        const item = kind === "item";
        const rev = objectOf(owner.revision);
        if (rev === null) {
          bad(at, `revision must be an object: {insert?, delete?${item ? "" : ", format?"}}`, "revision_invalid");
          return owner;
        }
        for (const [key, entry] of entriesOf(rev)) {
          if (!(item ? Revisions.ITEM_KINDS : Revisions.PARAGRAPH_KINDS).includes(key)) {
            bad(`${at}/${key}`, item ? "a list item's revision holds insert and delete only" : "a paragraph's revision holds insert, delete and format only", "revision_invalid");
          } else if (entryErrors(entry, `${at}/${key}`, key, Revisions.PARAGRAPH_FORMAT_KEYS, bad)) {
            seeId(entry.id, "owner", path, -1, null, null, false, `${at}/${key}/id`);
          }
        }
        if (!hasText(owner)) bad(at, "a paragraph with a tracked change needs text: an empty one is not read back", "revision_text_empty");
        return owner;
      },
      (run, path, where, ownerPath, index) => {
        if (where === "body") ordinal++;
        if (!has(run, "revision")) return run;
        const at = `${path}/revision`;
        if (where === "band") {
          bad(at, "a header or footer cannot carry tracked changes", "revision_in_band");
          return run;
        }
        const rev = objectOf(run.revision);
        if (rev === null || entriesOf(rev).length === 0) {
          bad(at, "revision must be an object with at least one of insert, delete, moveFrom, moveTo, format", "revision_invalid");
          return run;
        }
        const isNote = has(run, "footnote");
        const link = typeof run.link === "string" && run.link !== "" ? run.link : null;
        const valid: [string, Any][] = [];
        for (const [key, entry] of entriesOf(rev)) {
          if (!Revisions.RUN_KINDS.includes(key)) bad(`${at}/${key}`, "a run's revision holds insert, delete, moveFrom, moveTo and format only", "revision_invalid");
          else if (entryErrors(entry, `${at}/${key}`, key, Revisions.RUN_FORMAT_KEYS, bad)) valid.push([key, entry]);
        }
        const problem = combinationProblem(rev, isNote, has(run, "field"));
        if (problem !== null) bad(at, problem, "revision_combination_invalid");
        if (!isNote && run.text === "") bad(at, "a run with a tracked change needs text: an empty one is not read back", "revision_text_empty");
        if ((has(rev, "moveFrom") || has(rev, "moveTo")) && where !== "body") bad(at, "a move is body text only, not a footnote", "revision_move_outside_body");

        const sound = Object.fromEntries(valid);
        const arrival: string | null = (sound.insert ?? sound.moveTo)?.id ?? null;
        for (const [key, entry] of valid) {
          const departure = key === "delete" || key === "moveFrom";
          const sig = `${key}|${JSON.stringify([entry.author, entry.date ?? null, entry.name ?? null])}`;
          seeId(entry.id, sig, ownerPath, index, link, departure ? arrival : null, true, `${at}/${key}/id`);
          if ((key !== "moveFrom" && key !== "moveTo") || where !== "body") continue;
          const dir = key === "moveFrom" ? "from" : "to";
          const move = moves.get(entry.name) ?? { from: null, to: null, broken: false };
          moves.set(entry.name, move);
          const last = move[dir];
          if (last !== null && last.at !== ordinal - 1 && last.at !== ordinal && !move.broken) {
            bad(`${at}/${key}/name`, `the runs moved as "${entry.name}" must be consecutive in reading order; use another move`, "revision_range_broken");
            move.broken = true;
          }
          const text = last?.text ?? [];
          if (typeof run.text === "string") text.push(run.text);
          move[dir] = { at: ordinal, path: `${at}/${key}`, text };
        }
        return run;
      },
    );

    for (const [name, { from, to }] of moves) {
      if (from === null || to === null) {
        bad(`${(from ?? to)!.path}/name`, `move "${name}" needs both a moveFrom and a moveTo`, "revision_move_unpaired");
      } else if (from.text.join("") !== to.text.join("")) {
        // A move is one passage in two places: different text is a deletion and an insertion.
        bad(`${to.path}/name`, `move "${name}" arrives with different text than it left with; use a delete and an insert`, "revision_move_mismatch");
      }
    }
    if (ids.size > Revisions.MAX_REVISIONS) {
      bad("/blocks", `a document holds at most ${Revisions.MAX_REVISIONS} tracked changes; this one has ${ids.size}`, "revision_count_exceeded");
    }
    return errors;
  },

  /**
   * What is safe to repair, and nothing else: an author's refused characters stripped, a bad
   * date dropped, unknown keys dropped, a missing id given a fresh one. Never a revision
   * dropped: dropping a delete would make deleted text live, so anything else stays an error.
   */
  repair(doc: Any, notes: ValidationError[]): Any {
    const used = new Set<string>();
    const collect = (carrier: Any): Any => {
      for (const [, entry] of entriesOf(objectOf(carrier.revision) ?? {})) if (Comments.isId(entry?.id)) used.add(entry.id);
      return carrier;
    };
    mapOwners(doc, collect, collect);
    let next = 0;
    const fresh = (): string => {
      do next++;
      while (used.has(`r${next}`));
      used.add(`r${next}`);
      return `r${next}`;
    };
    const fix = (carrier: Any, path: string, formatKeys: string[]): Any => {
      if (!isPlainObject(carrier.revision) || Object.keys(carrier.revision).length === 0) return carrier;
      const revision: Any = {};
      for (const [kind, entry] of Object.entries(carrier.revision as Record<string, Any>)) {
        const at = `${path}/revision/${kind}`;
        const note = (key: string, message: string): void => void notes.push({ path: `${at}/${key}`, message });
        const known = keyed(entry);
        if (known === null) {
          revision[kind] = entry;
          continue;
        }
        let out: Any = {};
        for (const key of Object.keys(known)) {
          if (keysOf(kind).includes(key)) out[key] = known[key];
          else note(key, `dropped unknown revision key "${key}"`);
        }
        if (!has(out, "id")) {
          out = { ...out, id: fresh() };
          note("id", "gave the revision an id");
        }
        if (typeof out.author === "string" && !Comments.isName(out.author, Revisions.MAX_AUTHOR)) {
          const clean = Comments.cleanName(out.author, Revisions.MAX_AUTHOR);
          if (clean !== "") {
            out.author = clean;
            note("author", "removed control, bidi, zero-width or edge-space characters from the author");
          }
        }
        if (has(out, "date") && !Comments.isDate(out.date)) {
          delete out.date;
          note("date", "dropped a date that is not an ISO 8601 date-time");
        }
        const from = kind === "format" ? keyed(out.from) : null;
        if (from !== null) {
          out.from = {};
          for (const [key, value] of Object.entries(from)) {
            if (formatKeys.includes(key) && fromValueOk(key, value)) out.from[key] = value;
            else note(`from/${key}`, "dropped a from key that is not valid formatting");
          }
        }
        revision[kind] = out;
      }
      return { ...carrier, revision };
    };
    return mapOwners(
      doc,
      (owner, path) => fix(owner, path, Revisions.PARAGRAPH_FORMAT_KEYS),
      (run, path) => fix(run, path, Revisions.RUN_FORMAT_KEYS),
    );
  },

  /**
   * Blocks with every tracked change accepted, as Word's "Accept All" leaves them: what every
   * reader of the model that has no notion of revisions (markdown, describe, the default read)
   * must see, so deleted text never reads as live text.
   *
   * A deleted or moved-away run goes; every other run loses `revision`. A paragraph, heading or
   * list item whose MARK is deleted joins the one after it, and the joined paragraph has the
   * FOLLOWING one's properties: only its mark survives. With nothing to join it stays, or goes
   * when accepting left it no runs. A list item with nested items keeps its place.
   *
   * Same positions out as in: a block joined into the next is null. Also how many revisions
   * each block carried.
   */
  acceptBlocks(blocks: Any[]): { blocks: (Any | null)[]; counts: number[] } {
    const counts = blocks.map((block) => {
      const ids = new Set<string>();
      const count = (carrier: Any): Any => {
        for (const [kind, entry] of entriesOf(objectOf(carrier.revision) ?? {})) {
          const id = entry?.id;
          ids.add(`${kind}|${["string", "number", "boolean"].includes(typeof id) ? id : `#${ids.size}`}`); // no usable id: counted on its own
        }
        return carrier;
      };
      if (isPlainObject(block)) mapOwners({ blocks: [block] }, count, count);
      return ids.size;
    });
    return { blocks: acceptList(blocks, 0), counts };
  },

  /** Blocks with every tracked change accepted, the ones that joined the next gone. */
  accepted<T = Block>(blocks: T[]): T[] {
    return kept(acceptList(blocks, 0));
  },

  /** Runs accepted: deleted/moved-away text gone, its bookmark kept as a point, `revision` off the rest. */
  acceptRuns<T>(runs: T[]): T[] {
    return (runs as Any[]).flatMap((run) => {
      if (!isPlainObject(run) || !has(run, "revision")) return [run];
      if (isGone(run)) return typeof run.bookmark === "string" ? [{ text: "", bookmark: run.bookmark }] : [];
      const { revision: _revision, ...rest } = run;
      return [rest];
    });
  },

  /** Formatting as `format.from` may hold it, a border losing only what is wrong with it; and whether anything went. */
  cleanFormat(from: Record<string, unknown>): { from: Record<string, unknown>; dropped: boolean } {
    let dropped = false;
    const out: Record<string, unknown> = {};
    for (const [key, value] of Object.entries(from)) {
      const clean = key === "borders" && isPlainObject(value) ? cleanBorders(value) : { borders: value, dropped: 0 };
      if (fromValueOk(key, clean.borders)) out[key] = clean.borders;
      dropped ||= clean.dropped > 0 || !(key in out);
    }
    return { from: out, dropped };
  },

  /** Whether an owner of runs has anything a tracked change can be about: text, or a footnote mark. */
  hasText,

  /** Whether a run is deleted or moved away from here. */
  isGone,

  /** True when the document carries any `revision`. */
  present(doc: Any): boolean {
    let found = false;
    const look = (carrier: Any): Any => {
      found ||= has(carrier, "revision");
      return carrier;
    };
    mapOwners(doc, look, look);
    return found;
  },

  /** "Tracked changes: 4 (2 insertions, 1 deletion, 1 move)", a move counted once per name; null without any. */
  describe(doc: Any): string | null {
    const seen: Record<string, Set<string>> = { insert: new Set(), delete: new Set(), move: new Set(), format: new Set() };
    const count = (carrier: Any): Any => {
      for (const [kind, entry] of entriesOf(objectOf(carrier.revision) ?? {})) {
        if (objectOf(entry) === null) continue;
        if (kind === "moveFrom" || kind === "moveTo") seen.move!.add(asText(entry.name));
        else seen[kind]?.add(asText(entry.id));
      }
      return carrier;
    };
    mapOwners(doc, count, count);
    const counts = { insertion: seen.insert!.size, deletion: seen.delete!.size, move: seen.move!.size, "formatting change": seen.format!.size };
    const total = Object.values(counts).reduce((a, b) => a + b, 0);
    if (total === 0) return null;
    const parts = Object.entries(counts).filter(([, n]) => n > 0).map(([name, n]) => `${n} ${name}${n === 1 ? "" : "s"}`);
    return `Tracked changes: ${total} (${parts.join(", ")})`;
  },

  /**
   * What the reader built, brought inside the rules: run once over the whole document, so ids
   * and move names can be judged across paragraphs. Nothing here drops text a revision carries.
   *
   * - A move whose source or destination is missing, broken up or in a footnote, whose source
   *   was itself inserted or moved there, or whose two texts differ, becomes what it is on its own: a deletion or an insertion.
   * - Past the cap, revisions are accepted, as the default read accepts every one.
   * - Ids become r1, r2 ... in reading order. A move keeps its file name when that is a valid
   *   one used by one move, else becomes move1, move2 ...
   *
   * Also how many revisions were changed or accepted here.
   */
  fromRead(input: Any): { doc: Any; unkept: number } {
    // 1. Moves: which names have a sound source and destination.
    const moves = new Map<string, { from: number | null; to: number | null; ok: boolean; text: { from: string[]; to: string[] } }>();
    let ordinal = 0;
    mapOwners(input, undefined, (run, _path, where) => {
      if (where === "body") ordinal++;
      for (const [kind, dir] of [["moveFrom", "from"], ["moveTo", "to"]] as const) {
        const entry = run.revision?.[kind];
        if (!isPlainObject(entry)) continue;
        const name = String(entry.name ?? "");
        const move = moves.get(name) ?? { from: null, to: null, ok: true, text: { from: [], to: [] } };
        moves.set(name, move);
        if (typeof run.text === "string") move.text[dir].push(run.text);
        const last = move[dir];
        // Text that arrived here and then moved away again is an arrival and a deletion.
        const passing = kind === "moveFrom" && (has(run.revision, "insert") || has(run.revision, "moveTo"));
        if (where !== "body" || passing || has(run, "footnote") || (last !== null && last !== ordinal - 1)) move.ok = false;
        move[dir] = ordinal;
      }
      return run;
    });
    const paired = new Set(
      [...moves].filter(([name, m]) => name !== "" && m.ok && m.from !== null && m.to !== null && m.text.from.join("") === m.text.to.join("")).map(([name]) => name),
    );
    const degraded = new Set<string>();
    let doc = mapOwners(input, undefined, (run) => {
      let out = run;
      for (const [kind, alone] of [["moveFrom", "delete"], ["moveTo", "insert"]] as const) {
        const entry = out.revision?.[kind];
        if (!isPlainObject(entry) || paired.has(String(entry.name ?? ""))) continue;
        const { [kind]: _moved, ...revision } = out.revision;
        const { name: _name, ...plain } = entry;
        degraded.add(`${kind}|${entry.id}`);
        out = { ...out, revision: { ...revision, [alone]: revision[alone] ?? plain } };
      }
      return out;
    });

    // 2. Canonical ids, names and key order; the cap.
    const canon = new Map<string, { id: string; owner: string; index: number; link: string | null; arrival: string | null }>();
    const nameMap = new Map<string, string>();
    const names = new Set<string>();
    const over = new Set<string>();
    let [total, nextName, fields] = [0, 1, 0];
    const assign = (temp: string, owner: string, index: number, link: string | null, arrival: string | null): string | null => {
      const seen = canon.get(temp);
      if (seen !== undefined && index >= 0 && seen.owner === owner && seen.index === index - 1 && seen.link === link && seen.arrival === arrival) {
        seen.index = index;
        return seen.id;
      }
      if (total >= Revisions.MAX_REVISIONS) return null;
      const id = `r${++total}`;
      canon.set(temp, { id, owner, index, link, arrival });
      return id;
    };
    const nameOf = (file: string): string => {
      const known = nameMap.get(file);
      if (known !== undefined) return known;
      let model = Comments.isId(file) && !names.has(file) ? file : null;
      while (model === null) {
        const candidate = `move${nextName++}`;
        if (!names.has(candidate)) model = candidate;
      }
      nameMap.set(file, model);
      names.add(model);
      return model;
    };
    const order = (entry: Any, kind: string, id: string): Any => ({
      id,
      author: entry.author,
      ...(entry.date !== undefined ? { date: entry.date } : {}),
      ...(kind === "moveFrom" || kind === "moveTo" ? { name: nameOf(entry.name) } : {}),
      ...(kind === "format" ? { from: entry.from } : {}),
    });

    doc = mapOwners(
      doc,
      (owner, path) => {
        if (!isPlainObject(owner.revision)) return owner;
        const { revision, ...rest } = owner;
        const out: Any = {};
        for (const kind of Revisions.PARAGRAPH_KINDS) {
          const entry = revision[kind];
          if (!isPlainObject(entry)) continue;
          const id = assign(`${path}|${kind}|${entry.id}`, path, -1, null, null);
          if (id === null) over.add(`${kind}|${path}|${entry.id}`);
          else out[kind] = order(entry, kind, id);
        }
        return Object.keys(out).length > 0 ? { ...rest, revision: out } : rest;
      },
      (run, path, _where, ownerPath, index) => {
        if (!isPlainObject(run.revision)) return run;
        const { revision, ...rest } = run;
        const link = typeof run.link === "string" ? run.link : null;
        const arrival: string | null = revision.insert?.id ?? revision.moveTo?.id ?? null;
        const out: Any = {};
        for (const kind of Revisions.RUN_KINDS) {
          const entry = revision[kind];
          if (!isPlainObject(entry)) continue;
          const departure = kind === "delete" || kind === "moveFrom";
          const temp = `${kind}|${entry.id}`;
          const id = kind === "format" ? assign(`${temp}|${path}`, ownerPath, -1, null, null) : assign(temp, ownerPath, index, link, departure ? arrival : null);
          if (id === null) over.add(temp);
          else out[kind] = order(entry, kind, id);
        }
        // A deletion past the cap is accepted, so its run goes; any other revision past it, so the run stays.
        if ((revision.delete !== undefined && out.delete === undefined) || (revision.moveFrom !== undefined && out.moveFrom === undefined)) return { text: "", [GONE]: true };
        if (Object.keys(out).length === 0) return rest;
        if (rest.field !== undefined && (out.delete !== undefined || out.moveFrom !== undefined)) {
          delete rest.field; // a deleted field: its shown text is kept, as deleted text
          fields++;
        }
        return { ...rest, revision: out };
      },
    );
    if (over.size > 0) {
      doc = mapOwners(doc, (owner, path) => {
        if (!Array.isArray(owner.runs)) return owner;
        const { revision, ...rest } = { ...owner, runs: owner.runs.filter((run: Any) => run?.[GONE] !== true) };
        if (revision === undefined || hasText(rest)) return revision === undefined ? rest : { ...rest, revision };
        for (const kind of Object.keys(revision)) over.add(`${kind}|${path}`); // nothing left for it to be about
        return rest;
      });
    }
    return { doc, unkept: degraded.size + over.size + fields };
  },
};

function isGone(run: Any): boolean {
  const rev = objectOf(run?.revision);
  return rev !== null && (has(rev, "delete") || has(rev, "moveFrom"));
}

/** An object or a list by its keys, as PHP's one array is, so a list's entries are unknown keys. */
function keyed(value: unknown): Record<string, Any> | null {
  return isPlainObject(value) || Array.isArray(value) ? { ...(value as Any) } : null;
}

function entriesOf(rev: Record<string, Any>): [string, Any][] {
  return Object.entries(rev).filter(([, entry]) => entry !== undefined);
}

function keysOf(kind: string): string[] {
  return ["id", "author", "date", ...(kind === "moveFrom" || kind === "moveTo" ? ["name"] : []), ...(kind === "format" ? ["from"] : [])];
}

function combinationProblem(rev: Any, isNote: boolean, isField: boolean): string | null {
  const [insert, gone, from, to, format] = ["insert", "delete", "moveFrom", "moveTo", "format"].map((kind) => has(rev, kind));
  if (insert && to) return "a run cannot be both inserted and moved here";
  if (gone && from) return "a run cannot be both deleted and moved away";
  if (from && (insert || to)) return "moved-away text is already gone: moveFrom goes with nothing but format";
  if (isNote && (from || to || format)) return "a footnote mark takes insert and delete only";
  if (isField && (gone || from)) return "a field cannot be tracked as deleted or moved away: Word keeps a deleted field's code as w:delInstrText, which this package does not write";
  return null;
}

/** Checks one entry; true when it is sound enough to group by id. */
function entryErrors(value: Any, at: string, kind: string, formatKeys: string[], bad: (path: string, message: string, code: string) => void): boolean {
  const entry = objectOf(value);
  const isMove = kind === "moveFrom" || kind === "moveTo";
  if (entry === null) {
    bad(at, `${kind} must be an object: {id, author, date?${kind === "format" ? ", from" : isMove ? ", name" : ""}}`, "revision_invalid");
    return false;
  }
  const keys = keysOf(kind);
  for (const [key] of entriesOf(entry)) if (!keys.includes(key)) bad(`${at}/${key}`, `${kind} takes ${keys.join(", ")} only`, "revision_invalid");
  let ok = true;
  if (!Comments.isId(entry.id)) {
    bad(`${at}/id`, 'a revision id is 1-64 ASCII letters, digits, "_", "." or "-", starting with a letter or digit', "revision_id_invalid");
    ok = false;
  }
  if (!Comments.isName(entry.author, Revisions.MAX_AUTHOR)) {
    bad(`${at}/author`, `author is required: 1-${Revisions.MAX_AUTHOR} characters, with no control, bidi or zero-width characters and no space at either end`, "revision_author_invalid");
    ok = false;
  }
  if (has(entry, "date") && !Comments.isDate(entry.date)) bad(`${at}/date`, 'date is an ISO 8601 date-time, e.g. "2026-11-21T09:30:00Z"', "revision_date_invalid");
  if (isMove && !Comments.isId(entry.name)) {
    bad(`${at}/name`, 'a move name is 1-64 ASCII letters, digits, "_", "." or "-", starting with a letter or digit, and the same on the moveFrom and the moveTo', "revision_name_invalid");
    ok = false;
  }
  if (kind === "format") {
    const problem = fromProblem(entry.from, formatKeys);
    if (problem !== null) bad(`${at}/from`, problem, "revision_from_invalid");
  }
  return ok;
}

function fromProblem(value: Any, keys: string[]): string | null {
  const from = objectOf(value);
  if (from === null) return "from is required: an object of the formatting before the change, {} for none";
  for (const [key, setting] of entriesOf(from)) {
    if (!keys.includes(key)) return `from holds formatting keys only (${keys.join(", ")}), not "${key}"`;
    if (!fromValueOk(key, setting)) return `from.${key} is not a valid ${key}`;
  }
  return null;
}

function fromValueOk(key: string, value: Any): boolean {
  const number = typeof value === "number" && Number.isFinite(value);
  switch (key) {
    case "bold":
    case "italic":
    case "underline":
    case "strike":
    case "code":
    case "smallCaps":
    case "keepNext":
      return typeof value === "boolean";
    case "color":
    case "highlight":
    case "shading":
      return typeof value === "string" && HEX.test(value);
    case "size":
    case "lineHeight":
      return number && value > 0;
    case "font":
      return typeof value === "string" && value !== "" && isDisplayText(value) && [...value].length <= 255;
    case "letterSpacing":
    case "spaceAfter":
      return number;
    case "spaceBefore":
    case "indentLeft":
    case "indentRight":
      return number && value >= 0;
    case "align":
      return ["left", "center", "right", "justify"].includes(value);
    case "borders":
      return value !== undefined && checkBorders(value, "", "", BOX_EDGES).length === 0;
    default:
      return false;
  }
}

/** Whether an owner has anything to show: text, or a footnote mark. */
function hasText(owner: Any): boolean {
  return Array.isArray(owner.runs) && owner.runs.some((run: Any) => isPlainObject(run) && (has(run, "footnote") || (typeof run.text === "string" && run.text !== "")));
}

function kept<T>(blocks: (T | null)[]): T[] {
  return blocks.filter((block): block is T => block !== null);
}

const isPara = (block: Any): boolean => block?.type === "paragraph" || block?.type === "heading";
const runsOf = (owner: Any): Any[] => (Array.isArray(owner?.runs) ? owner.runs : []);
const unmark = ({ [MARK_GONE]: _gone, ...rest }: Any): Any => rest;

/** Deeper than any file nests, nothing is returned: text this walk never reached could be deleted text. */
function acceptList(input: Any[], depth: number): (Any | null)[] {
  if (depth > MAX_WALK_DEPTH) return [];
  const blocks: (Any | null)[] = input.map((block) => (isPlainObject(block) ? acceptOne(block, depth) : block));
  blocks.forEach((block, i) => {
    if (!isPlainObject(block)) return;
    const next = isPlainObject(blocks[i + 1]) ? blocks[i + 1] : null;
    if (isPara(block) && MARK_GONE in block) {
      const runs = runsOf(block);
      const first = next?.type === "list" && Array.isArray(next.items) && isPlainObject(next.items[0]) ? next.items[0] : null;
      if (isPara(next)) {
        blocks[i + 1] = { ...next, runs: joinRuns(runs, runsOf(next)) };
        blocks[i] = null;
      } else if (first !== null) {
        blocks[i + 1] = { ...next, items: [{ ...first, runs: joinRuns(runs, runsOf(first)) }, ...next.items.slice(1)] };
        blocks[i] = null;
      } else {
        blocks[i] = runs.length === 0 ? null : unmark(block);
      }
      return;
    }
    if (block.type !== "list" || !Array.isArray(block.items) || block.items.length === 0) return;
    const items: Any[] = [...block.items];
    const item = items[items.length - 1];
    if (!isPlainObject(item) || !(MARK_GONE in item)) return;
    items.pop();
    if (isPara(next)) blocks[i + 1] = { ...next, runs: joinRuns(runsOf(item), runsOf(next)) };
    else if (runsOf(item).length > 0) items.push(unmark(item));
    blocks[i] = items.length === 0 ? null : { ...block, items };
  });
  return blocks;
}

function acceptOne(block: Any, depth: number): Any {
  switch (block.type) {
    case "paragraph":
    case "heading":
      return acceptOwner(block, depth);
    case "list":
      return Array.isArray(block.items) ? { ...block, items: acceptItems(block.items, depth, true) } : block;
    case "quote":
      return Array.isArray(block.blocks) ? { ...block, blocks: kept(acceptList(block.blocks, depth + 1)) } : block;
    case "table":
      if (!Array.isArray(block.rows)) return block;
      return {
        ...block,
        rows: block.rows.map((row: Any) =>
          Array.isArray(row?.cells)
            ? { ...row, cells: row.cells.map((cell: Any) => (Array.isArray(cell?.blocks) ? { ...cell, blocks: kept(acceptList(cell.blocks, depth + 1)) } : cell)) }
            : row,
        ),
      };
    default:
      return block;
  }
}

/** A paragraph, heading or list item: its runs accepted (a footnote's blocks too), its `revision` gone, `MARK_GONE` when its mark was deleted. */
function acceptOwner(owner: Any, depth: number): Any {
  let out = owner;
  if (Array.isArray(owner.runs)) {
    const runs = Revisions.acceptRuns(owner.runs as Any[]).map((run) =>
      Array.isArray(run?.footnote?.blocks) ? { ...run, footnote: { ...run.footnote, blocks: kept(acceptList(run.footnote.blocks, depth + 1)) } } : run,
    );
    out = { ...out, runs };
  }
  if (!has(owner, "revision")) return out;
  const { revision, ...rest } = out;
  return isPlainObject(revision) && has(revision, "delete") ? { ...rest, [MARK_GONE]: true } : rest;
}

/**
 * List items accepted, each joined to the next sibling when its mark is deleted. The last one
 * keeps the flag at the top level, where the caller may join it to the paragraph after the list.
 */
function acceptItems(input: Any[], depth: number, top: boolean): Any[] {
  if (depth > MAX_WALK_DEPTH) return [];
  const items = input.map((one) => {
    if (!isPlainObject(one)) return one;
    const item = acceptOwner(one, depth);
    if (!Array.isArray(item.children)) return item;
    const { children, ...rest } = item;
    const accepted = acceptItems(children, depth + 1, false);
    return accepted.length === 0 ? rest : { ...rest, children: accepted };
  });
  const out: Any[] = [];
  items.forEach((item, k) => {
    if (!isPlainObject(item) || !(MARK_GONE in item)) out.push(item);
    else if (item.children !== undefined) out.push(unmark(item)); // keeps its place: see acceptBlocks()
    else if (isPlainObject(items[k + 1])) items[k + 1] = { ...items[k + 1], runs: joinRuns(runsOf(item), runsOf(items[k + 1])) };
    else if (top) out.push(item);
    else if (runsOf(item).length > 0) out.push(unmark(item));
  });
  return out;
}

/**
 * Two run lists as one paragraph's: where they meet, two runs with the same formatting become
 * one, as the reader merges them. Appends to `a`, which acceptOwner() made, so a hostile chain
 * of thousands of joined paragraphs is linear.
 */
function joinRuns(a: Any[], b: Any[]): Any[] {
  const [last, first] = [a[a.length - 1], b[0]];
  const merge =
    typeof last?.text === "string" && typeof first?.text === "string" && !has(last, "footnote") && !has(first, "footnote") &&
    canonical({ ...last, text: "" }) === canonical({ ...first, text: "" });
  if (merge) a[a.length - 1] = { ...last, text: last.text + first.text };
  for (const run of merge ? b.slice(1) : b) a.push(run);
  return a;
}

/** JSON with every object's keys in one order. */
function canonical(value: Any): string {
  return JSON.stringify(value, (_key, v: Any) => (isPlainObject(v) ? Object.fromEntries(Object.entries(v).sort(([x], [y]) => (x < y ? -1 : 1))) : v));
}
