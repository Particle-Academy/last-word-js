import { Xml } from "../helpers/xml";
import { Comments } from "../schema/comments";
import { allRuns } from "../schema/run-walk";
import type { DocComment, Run } from "../schema/types";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

/** What a comment's range marker carries in a run list: markup to emit as it is. A symbol, so no document can forge one. */
export const RAW = Symbol("raw markup");
export type Marked = Run & { [RAW]?: string };

/**
 * A document's review comments as Word writes them: range markers round each range in
 * document.xml, a reference run after it, each comment in word/comments.xml, and -- only when
 * a comment is a reply or done -- word/commentsExtended.xml, which ties a reply to its thread
 * by paragraph id. Mirrors PHP `Writer\CommentsPart`, byte for byte.
 *
 * `w:id` is the comment's position in the model's list, from 0. A reply opens and closes with
 * its thread's first comment, the way Word anchors one. Nothing here adds a timestamp.
 *
 * Built from a validated document. Unvalidated, an anchor that names no comment, a reply or a
 * comment outside the body is not written.
 */
export class CommentsPart {
  private comments: DocComment[] = [];
  /** id => `w:id`. */
  private wId = new Map<string, number>();
  /** A thread's first comment => its replies, in list order; and each reply => that comment. */
  private replies = new Map<string, string[]>();
  private threadOf = new Map<string, string>();
  /** A thread's first comment => how many body runs name it that are still to be written, and whether any has been. */
  private left = new Map<string, number>();
  private open = new Set<string>();
  private extended = false;

  constructor(doc: Any) {
    const index = Comments.index(doc);
    for (const { index: i } of index.values()) {
      const comment = doc.comments[i];
      this.wId.set(comment.id, this.comments.length);
      this.comments.push(comment);
    }
    for (const { id, replyTo, done } of this.comments) {
      const root = replyTo === undefined ? undefined : index.get(replyTo);
      if (root !== undefined && !root.reply) {
        this.threadOf.set(id, replyTo!);
        this.replies.set(replyTo!, [...(this.replies.get(replyTo!) ?? []), id]);
      }
      if (replyTo !== undefined || done === true) this.extended = true;
    }
    for (const { run, where } of this.comments.length > 0 ? allRuns(doc) : []) {
      if (where !== "body") continue;
      for (const id of idsOf(run)) if (index.get(id)?.reply === false) this.left.set(id, (this.left.get(id) ?? 0) + 1);
    }
  }

  has(): boolean {
    return this.comments.length > 0;
  }

  hasExtended(): boolean {
    return this.extended;
  }

  /**
   * A body run list with each range's markers in place: a start before the first run that names
   * a comment, the end and the reference after the last. A point (a run whose text is "" and
   * that carries nothing else Word draws) leaves only its markers.
   */
  marks(runs: Run[]): Marked[] {
    if (this.left.size === 0) return runs;
    return runs.flatMap((run) => {
      let [starts, ends, references] = ["", "", ""];
      for (const id of idsOf(run)) {
        const left = this.left.get(id);
        if (left === undefined) continue;
        this.left.set(id, left - 1);
        const thread = [id, ...(this.replies.get(id) ?? [])].map((one) => this.wId.get(one)!);
        if (!this.open.has(id)) for (const n of thread) starts += `<w:commentRangeStart w:id="${n}"/>`;
        this.open.add(id);
        if (left > 1) continue;
        for (const n of thread) {
          ends += `<w:commentRangeEnd w:id="${n}"/>`;
          references += `<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="${n}"/></w:r>`;
        }
      }
      const isPoint = Array.isArray(run?.comments) && run.text === "" && run.footnote === undefined && run.bookmark === undefined && run.field === undefined;
      return [...markup(starts), ...(isPoint ? [] : [run]), ...markup(ends + references)];
    });
  }

  commentsXml(): string {
    const extended = this.extended
      ? ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14"'
      : "";
    const comments = this.comments.map((comment, n) => {
      const attribute = (name: string, value: unknown): string => (typeof value === "string" ? ` w:${name}="${Xml.attr(value)}"` : "");
      const lines = String(comment.text ?? "").split("\r\n").join("\n").split("\r").join("\n").split("\n");
      const paragraphs = lines.map((line, i) => {
        const id = this.extended && i === lines.length - 1 ? ` w14:paraId="${paraId(n)}" w14:textId="77777777"` : "";
        const mark = i === 0 ? '<w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:annotationRef/></w:r>' : "";
        const pieces = line.split("\t").map((piece) => (piece === "" ? "" : `<w:t xml:space="preserve">${Xml.text(piece)}</w:t>`));
        return `<w:p${id}><w:pPr><w:pStyle w:val="CommentText"/></w:pPr>${mark}${line === "" ? "" : `<w:r>${pieces.join("<w:tab/>")}</w:r>`}</w:p>`;
      });
      return `<w:comment w:id="${n}"${attribute("author", comment.author ?? "")}${attribute("date", comment.date)}${attribute("initials", comment.initials)}>${paragraphs.join("")}</w:comment>`;
    });
    return `${Xml.declaration()}<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"${extended}>${comments.join("")}</w:comments>`;
  }

  extendedXml(): string {
    const entries = this.comments.map((comment, n) => {
      const root = this.threadOf.get(comment.id);
      const parent = root === undefined ? "" : ` w15:paraIdParent="${paraId(this.wId.get(root)!)}"`;
      return `<w15:commentEx w15:paraId="${paraId(n)}"${parent} w15:done="${comment.done === true ? "1" : "0"}"/>`;
    });
    return `${Xml.declaration()}<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w15">${entries.join("")}</w15:commentsEx>`;
  }
}

function markup(xml: string): Marked[] {
  return xml === "" ? [] : [{ text: "", [RAW]: xml }];
}

/** The ids a run names, each once. */
function idsOf(run: Any): string[] {
  return Array.isArray(run?.comments) ? [...new Set<string>(run.comments.filter((id: unknown) => typeof id === "string"))] : [];
}

/** A comment's last paragraph's w14:paraId: its `w:id` + 1, eight hex digits (below 0x80000000, as Word requires). */
function paraId(n: number): string {
  return (n + 1).toString(16).toUpperCase().padStart(8, "0");
}
