import { Comments } from "../schema/comments";
import type { DocComment, UnrepresentedNote } from "../schema/types";
import { NS_W } from "./shape-reader";
import { at, descendants, textOf, type XmlNode } from "./xml";

const NS_W15 = "http://schemas.microsoft.com/office/word/2012/wordml";

interface FileComment {
  author: string;
  initials: string;
  date: string | undefined;
  text: string;
  truncated: boolean;
  done: boolean;
}

/**
 * Word review comments, read back into the model. Model ids are `c` and the comment's
 * position in its part, from 1. Mirrors PHP `Reader\DocxComments`.
 *
 * Anchors are worked out before the body is read, in one pass in document order, so a range
 * may open and close at any depth. A comment's range is from its first `w:commentRangeStart`
 * to the first `w:commentRangeEnd` after it; without one, to the first `w:commentReference`
 * after it; without either it never closes, and the comment is dropped rather than stretched
 * to the end of the document. A comment with no start, or whose range holds no text the model
 * keeps, is a point at its reference.
 *
 * Every limit is the writer's, and authors, initials and dates are cleaned to what validation
 * accepts, so what is read always validates. Everything dropped or truncated is reported, by
 * count and location, never by text.
 */
export class DocxComments {
  private comments: FileComment[] = [];
  /** `w:id` => position. */
  private byFileId = new Map<string, number>();
  /** A reply's position => its thread's first comment's. */
  private rootOf = new Map<number, number>();
  /** How many `w:comment` elements the part holds, kept or not. */
  private inPart = 0;
  /** A `w:r` => the ranges it is in; a `w:commentReference` => the comments it is the point of. */
  private runs = new Map<XmlNode, number[]>();
  private points = new Map<XmlNode, number[]>();
  /** Comments some model run carries, and the ones dropped for overlapping too deep. */
  private anchored = new Set<number>();
  private dropped = new Set<number>();

  /** From the parts the document's `comments` and `commentsExtended` relationships name. */
  constructor(part: XmlNode, extended: XmlNode | null) {
    const byParaId = new Map<string, number>();
    for (const node of part.children) {
      if (node.name !== "comment" || node.ns !== NS_W) continue;
      this.inPart++;
      const id = at(node, "id") ?? "";
      if (id === "" || this.byFileId.has(id) || this.comments.length >= Comments.MAX_COMMENTS) continue;
      const { text, paraId } = bodyOf(node);
      const chars = [...Comments.cleanText(text)];
      const position = this.comments.length;
      this.byFileId.set(id, position);
      if (paraId !== null && !byParaId.has(paraId)) byParaId.set(paraId, position);
      this.comments.push({
        author: Comments.cleanName(at(node, "author") ?? "", Comments.MAX_AUTHOR) || "Unknown",
        initials: Comments.cleanName(at(node, "initials") ?? "", Comments.MAX_INITIALS),
        date: at(node, "date"),
        text: chars.slice(0, Comments.MAX_TEXT).join(""),
        truncated: chars.length > Comments.MAX_TEXT,
        done: false,
      });
    }
    if (extended !== null) this.readThreads(extended, byParaId);
  }

  /** Work out every anchor in the body, before it is read. */
  index(body: XmlNode): void {
    const elements = [...descendants(body)].filter((node) => node.ns === NS_W);
    const starts = new Map<number, number>();
    const [ends, references] = [new Map<number, number[]>(), new Map<number, number[]>()];
    elements.forEach((node, i) => {
      if (!["commentRangeStart", "commentRangeEnd", "commentReference"].includes(node.name)) return;
      const position = this.byFileId.get(at(node, "id") ?? "");
      if (position === undefined || this.rootOf.has(position)) return; // an orphan, or a reply: anchored by its thread
      if (node.name !== "commentRangeStart") add(node.name === "commentRangeEnd" ? ends : references, position, i);
      else if (!starts.has(position)) starts.set(position, i);
    });

    const [openAt, closeAt] = [new Map<number, number[]>(), new Map<number, number[]>()];
    for (const position of this.comments.keys()) {
      const start = starts.get(position);
      const after = (list: number[] | undefined): number | undefined => list?.find((i) => start === undefined || i > start);
      const reference = after(references.get(position));
      if (reference !== undefined) add(this.points, elements[reference]!, position);
      const end = after(ends.get(position)) ?? reference;
      if (start === undefined || end === undefined) continue;
      add(openAt, start, position);
      add(closeAt, end, position);
    }
    if (openAt.size === 0) return;

    const open = new Set<number>();
    elements.forEach((node, i) => {
      for (const position of openAt.get(i) ?? []) {
        if (open.size >= Comments.MAX_PER_RUN) this.dropped.add(position);
        else open.add(position);
      }
      for (const position of closeAt.get(i) ?? []) open.delete(position);
      if (open.size > 0 && node.name === "r") this.runs.set(node, [...open].sort((a, b) => a - b));
    });
  }

  /** The ids a run read from this `w:r` carries, or null. Recorded as anchored: ask only for a run the model keeps. */
  idsFor(r: XmlNode): string[] | null {
    const positions = this.runs.get(r);
    if (positions === undefined) return null;
    for (const position of positions) this.anchored.add(position);
    return positions.map(idOf);
  }

  /** The ids a `w:commentReference` is the point of: comments whose range kept no text, or that had none. */
  pointAt(reference: XmlNode): string[] | null {
    const positions = (this.points.get(reference) ?? []).filter((position) => !this.anchored.has(position) && !this.dropped.has(position));
    for (const position of positions) this.anchored.add(position);
    return positions.length > 0 ? positions.map(idOf) : null;
  }

  /** The model's `comments` once the body is read, in the part's order; and what was dropped or cut short. */
  finish(): { comments: DocComment[]; unrepresented: UnrepresentedNote[] } {
    const comments: DocComment[] = [];
    const cut: UnrepresentedNote[] = [];
    this.comments.forEach((c, position) => {
      const root = this.rootOf.get(position);
      if (!this.anchored.has(root ?? position)) return;
      if (c.truncated) cut.push({ where: `/comments/${comments.length}/text`, kind: "comment", count: 1 });
      comments.push({
        id: idOf(position),
        author: c.author,
        ...(c.initials !== "" ? { initials: c.initials } : {}),
        ...(Comments.isDate(c.date) ? { date: c.date } : {}),
        text: c.text,
        ...(root !== undefined ? { replyTo: idOf(root) } : {}),
        ...(c.done ? { done: true } : {}),
      });
    });
    const lost = this.inPart - comments.length;
    return { comments, unrepresented: [...(lost > 0 ? [{ where: "/comments", kind: "comment", count: lost }] : []), ...cut] };
  }

  /**
   * Threads and done state: a comment whose parent chain reaches a comment with no parent
   * replies to THAT one (Word threads are one level); a chain that loops, or names a paragraph
   * no comment ends with, is no thread. Each chain is walked once, so a hostile one is linear.
   */
  private readThreads(extended: XmlNode, byParaId: Map<string, number>): void {
    const parent = new Map<number, number>();
    for (const node of extended.children) {
      if (node.name !== "commentEx" || node.ns !== NS_W15) continue;
      const position = byParaId.get((at(node, "paraId") ?? "").toUpperCase());
      if (position === undefined) continue;
      this.comments[position]!.done = ["1", "true"].includes(at(node, "done") ?? "");
      const to = at(node, "paraIdParent");
      if (to !== undefined) parent.set(position, byParaId.get(to.toUpperCase()) ?? -1);
    }
    const root = new Map<number, number>(); // position => the thread's first comment, or -1 for no thread
    for (const position of parent.keys()) {
      const chain = new Set<number>();
      let p = position;
      while (parent.has(p) && !root.has(p) && !chain.has(p)) {
        chain.add(p);
        p = parent.get(p)!;
      }
      const found = root.get(p) ?? (chain.has(p) ? -1 : p);
      for (const one of chain) root.set(one, found);
    }
    for (const [position, first] of root) if (first >= 0 && first !== position) this.rootOf.set(position, first);
  }
}

const idOf = (position: number): string => `c${position + 1}`;

function add<K>(map: Map<K, number[]>, key: K, value: number): void {
  const list = map.get(key);
  if (list === undefined) map.set(key, [value]);
  else list.push(value);
}

/** A comment's text, one line per paragraph, and its last paragraph's w14:paraId. */
function bodyOf(comment: XmlNode): { text: string; paraId: string | null } {
  const lines: string[] = [];
  let paraId: string | null = null;
  for (const p of descendants(comment)) {
    if (p.name !== "p" || p.ns !== NS_W) continue;
    let line = "";
    for (const node of descendants(p)) {
      if (node.ns !== NS_W) continue;
      if (node.name === "t") line += textOf(node);
      else if (node.name === "tab") line += "\t";
      else if (node.name === "br" || node.name === "cr") line += "\n";
    }
    lines.push(line);
    paraId = at(p, "paraId")?.toUpperCase() || null;
  }
  return { text: lines.join("\n"), paraId };
}
