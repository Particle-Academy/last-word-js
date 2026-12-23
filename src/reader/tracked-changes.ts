import { Comments } from "../schema/comments";
import { Revisions } from "../schema/revisions";
import type { Revision, RevisionEntry, TrackedChangeCounts } from "../schema/types";
import { at, descendants, el, type XmlNode } from "./xml";

/** WordprocessingML elements that are revisions, by the kind they count as. Moves are counted by passage instead. */
const COUNTED = new Map<string, "insertions" | "deletions" | "formatChanges">([
  ["ins", "insertions"],
  ["cellIns", "insertions"],
  ["del", "deletions"],
  ["cellDel", "deletions"],
  ...["rPrChange", "pPrChange", "sectPrChange", "tblPrChange", "tblPrExChange", "tblGridChange", "trPrChange", "tcPrChange", "numberingChange", "cellMerge"].map(
    (name) => [name, "formatChanges"] as [string, "formatChanges"],
  ),
]);

/** Revision markup the model has no slot for: a table's, a row's, a cell's, a section's, numbering. */
const UNKEPT = ["cellIns", "cellDel", "cellMerge", "tblPrChange", "tblPrExChange", "tblGridChange", "trPrChange", "tcPrChange", "sectPrChange", "numberingChange"];

const isWord = (node: XmlNode): boolean => node.ns.includes("wordprocessingml");

/** The markers of a move's source and destination ranges. */
export const MOVE_RANGES = ["moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart", "moveToRangeEnd"];

/** Whether a part's text could hold a revision: most hold none, and are not parsed to count them. */
export function mayHoldRevisions(xml: string): boolean {
  return /[<:](?:ins|del|cell(?:Ins|Del|Merge)|move(?:From|To))[ \t\r\n/>]/.test(xml) || /Change[ \t\r\n/>]/.test(xml);
}

/** How many revision elements are under a node, every kind, range markers not counted. */
export function revisionElements(root: XmlNode): number {
  let n = 0;
  for (const node of descendants(root)) if (isWord(node) && (COUNTED.has(node.name) || node.name === "moveFrom" || node.name === "moveTo")) n++;
  return n;
}

/**
 * Add one part's revisions to the counts. A move is one passage however many runs it spans:
 * counted by the names that tie its ranges together or, in a file without range markers, by
 * the larger of its source and destination element counts.
 */
export function countInto(counts: TrackedChangeCounts, root: XmlNode): void {
  const names = new Set<string>();
  let [from, to] = [0, 0];
  for (const node of descendants(root)) {
    if (!isWord(node)) continue;
    const kind = COUNTED.get(node.name);
    if (kind !== undefined) counts[kind]++;
    else if (node.name === "moveFromRangeStart" || node.name === "moveToRangeStart") names.add(at(node, "name") ?? "");
    else if (node.name === "moveFrom") from++;
    else if (node.name === "moveTo") to++;
  }
  counts.moves += names.size > 0 ? names.size : Math.max(from, to);
}

/** How many revision elements in a part the model has no slot for (they are accepted). */
export function unkeptElements(node: XmlNode, parent = ""): number {
  let n = 0;
  for (const child of node.children) {
    const slotless =
      UNKEPT.includes(child.name) ||
      (node.name === "trPr" && (child.name === "ins" || child.name === "del")) ||
      (child.name === "rPrChange" && node.name === "rPr" && parent === "pPr"); // a paragraph mark's formatting
    if (slotless && isWord(child)) n++;
    n += unkeptElements(child, node.name);
  }
  return n;
}

/** Whether a paragraph's mark is deleted (or moved away). */
export function markDeleted(pPr: XmlNode | undefined): boolean {
  const mark = el(pPr, "rPr");
  return el(mark, "del") !== undefined || el(mark, "moveFrom") !== undefined;
}

type Kind = "insert" | "delete" | "moveFrom" | "moveTo";
type Entry = RevisionEntry & { name?: string };

/** The move ranges open in one direction, by id. Every call is constant time, taken over a file's worth of them. */
class OpenRanges {
  private byId = new Map<string, { name: string; open: boolean }>();
  private stack: { name: string; open: boolean }[] = [];

  /** Opens a range; one already open under the same id ends, so a reused id is the innermost. */
  start(id: string, name: string): void {
    this.end(id);
    const range = { name, open: true };
    this.byId.set(id, range);
    this.stack.push(range);
  }

  end(id: string): void {
    const range = this.byId.get(id);
    if (range !== undefined) range.open = false;
    this.byId.delete(id);
  }

  /** The name of the range opened last that is still open. */
  innermost(): string | undefined {
    while (this.stack.length > 0 && !this.stack[this.stack.length - 1]!.open) this.stack.pop();
    return this.stack[this.stack.length - 1]?.name;
  }
}

type PropsOf = (node: XmlNode | undefined) => Record<string, unknown>;

/**
 * Where a preserving read is among a file's revisions: the insertion and the deletion it is
 * inside, the run's formatting change, the open move ranges, and how much the model could not
 * keep. Ids are temporary; `Revisions.fromRead()` gives the final ones.
 */
export class RevisionState {
  unkept = 0;
  private seq = 0;
  private arrival: [Kind, Entry] | null = null;
  private departure: [Kind, Entry] | null = null;
  private format: Revision["format"] | null = null;
  private openMoves = { from: new OpenRanges(), to: new OpenRanges() };

  /** Inside a deletion or a moved-away passage. */
  get deleted(): boolean {
    return this.departure !== null;
  }

  /**
   * Read what a w:ins, w:del, w:moveFrom or w:moveTo holds, each run carrying it. A second
   * insertion inside an insertion (or deletion inside a deletion) has no slot: the outer one
   * is kept, the inner counted, its text read.
   */
  within<T>(node: XmlNode, read: () => T): T {
    const kind = ({ ins: "insert", del: "delete", moveFrom: "moveFrom", moveTo: "moveTo" } as Record<string, Kind>)[node.name]!;
    const slot = kind === "insert" || kind === "moveTo" ? "arrival" : "departure";
    if (this[slot] !== null) {
      this.unkept++;
      return read();
    }
    const entry: Entry = this.entry(node);
    const open = kind === "moveFrom" ? this.openMoves.from : kind === "moveTo" ? this.openMoves.to : null;
    // The innermost open range names the move; with none open it stands alone.
    const name = open?.innermost();
    if (name !== undefined) entry.name = name;
    this[slot] = [kind, entry];
    try {
      return read();
    } finally {
      this[slot] = null;
    }
  }

  /** Read a story of its own -- a text box, or a footnote with move ranges of its own -- outside every open revision. */
  aside<T>(ownMoves: boolean, read: () => T): T {
    const saved = [this.arrival, this.departure, this.format, this.openMoves] as const;
    [this.arrival, this.departure, this.format] = [null, null, null];
    if (ownMoves) this.openMoves = { from: new OpenRanges(), to: new OpenRanges() };
    try {
      return read();
    } finally {
      [this.arrival, this.departure, this.format, this.openMoves] = saved;
    }
  }

  /** A move range's start or end: which name a moveFrom or moveTo inside it belongs to. */
  moveRange(node: XmlNode): void {
    const open = node.name.startsWith("moveFrom") ? this.openMoves.from : this.openMoves.to;
    const id = at(node, "id") ?? "";
    if (node.name.endsWith("Start")) open.start(id, at(node, "name") ?? "");
    else open.end(id);
  }

  /** The formatting change of the w:r being read, or none: `from` holds the old properties as run keys. */
  startRun(rPr: XmlNode | undefined, propsOf: PropsOf): void {
    const change = el(rPr, "rPrChange");
    this.format = null;
    if (change === undefined) return;
    this.format = { ...this.entry(change), from: this.from(propsOf(el(change, "rPr"))) };
  }

  /** What a run read now carries. A footnote mark takes no formatting change. */
  current(withFormat: boolean): { revision?: Revision } {
    const revision: Revision = {};
    for (const slot of [this.arrival, this.departure]) if (slot !== null) (revision as Record<string, Entry>)[slot[0]] = slot[1];
    if (withFormat && this.format !== null) revision.format = this.format!;
    return Object.keys(revision).length > 0 ? { revision } : {};
  }

  /**
   * A paragraph's own revision: its mark's insertion or deletion, and its w:pPrChange. A moved
   * mark has no slot and reads as an insertion or a deletion; a style or numbering change has
   * none either and is counted.
   */
  ofParagraph(pPr: XmlNode | undefined, propsOf: PropsOf): Revision | null {
    if (pPr === undefined) return null;
    const revision: Revision = {};
    const mark = el(pPr, "rPr");
    for (const [name, kind] of [["ins", "insert"], ["moveTo", "insert"], ["del", "delete"], ["moveFrom", "delete"]] as const) {
      const node = el(mark, name);
      if (node === undefined) continue;
      if (revision[kind] !== undefined || name === "moveTo" || name === "moveFrom") this.unkept++;
      revision[kind] ??= this.entry(node);
    }
    const change = el(pPr, "pPrChange");
    if (change !== undefined) {
      const old = el(change, "pPr");
      const styleOf = (node: XmlNode | undefined): string | undefined => at(el(node, "pStyle"), "val");
      if (styleOf(old) !== styleOf(pPr) || (el(old, "numPr") === undefined) !== (el(pPr, "numPr") === undefined)) this.unkept++;
      revision.format = { ...this.entry(change), from: this.from(propsOf(old)) };
    }
    return Object.keys(revision).length > 0 ? revision : null;
  }

  /** Runs for a place the model holds as plain text (a code block): every revision accepted there, and counted. */
  flatten<T>(runs: T[], revision: Revision | null): T[] {
    this.unkept += Revisions.acceptBlocks([{ type: "paragraph", runs, ...(revision !== null ? { revision } : {}) }]).counts[0]!;
    return Revisions.acceptRuns(runs);
  }

  /** The formatting before a change, less what the model does not take (a size of 0): counted. */
  private from(old: Record<string, unknown>): Record<string, unknown> {
    const { from, dropped } = Revisions.cleanFormat(old);
    if (dropped) this.unkept++;
    return from;
  }

  /** An entry from an element's attributes, its author and date held to what the model allows. Anything changed is counted. */
  private entry(node: XmlNode): RevisionEntry {
    const raw = at(node, "author") ?? "";
    const author = Comments.cleanName(raw, Revisions.MAX_AUTHOR);
    if (author !== raw || author === "") this.unkept++;
    const date = at(node, "date");
    const good = date !== undefined && Comments.isDate(date);
    if (date !== undefined && !good) this.unkept++;
    return { id: `t${++this.seq}`, author: author !== "" ? author : Revisions.UNKNOWN_AUTHOR, ...(good ? { date } : {}) };
  }
}
