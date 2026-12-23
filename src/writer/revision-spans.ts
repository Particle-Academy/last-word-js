import { mapOwners } from "../schema/run-walk";
import { isPlainObject } from "../util";
import { RAW, type Marked } from "./comments-part";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

/** The element Word wraps each kind in. */
export const REVISION_TAGS = { insert: "ins", delete: "del", moveFrom: "moveFrom", moveTo: "moveTo" } as const;
type Kind = keyof typeof REVISION_TAGS;
type Part = [Kind, Any] | null;

/** How a run came to be here (insert or moveTo), and how it left (delete or moveFrom). */
export function revisionParts(run: Marked): { arrival: Part; departure: Part } {
  const revision: Any = isPlainObject(run?.revision) ? run.revision : {};
  const pick = (kinds: Kind[]): Part => {
    const kind = kinds.find((one) => isPlainObject(revision[one]));
    return kind === undefined ? null : [kind, revision[kind]];
  };
  return { arrival: pick(["insert", "moveTo"]), departure: pick(["delete", "moveFrom"]) };
}

const sameRevision = (a: Part, b: Part): boolean => a !== null && b !== null && a[0] === b[0] && a[1].id === b[1].id;
const linkOf = (run: Marked): string | null => (typeof run.link === "string" && run.link !== "" && run.footnote === undefined ? run.link : null);

/** Whether a later run is in the same outer element as this one: the same revision, in the same link. */
export function continuesOuter(first: Marked): (run: Marked) => boolean {
  const { arrival, departure } = revisionParts(first);
  return (run) => {
    const parts = revisionParts(run);
    const same = arrival !== null ? sameRevision(arrival, parts.arrival) : parts.arrival === null && sameRevision(departure, parts.departure);
    return same && linkOf(run) === linkOf(first);
  };
}

/** Whether a later run is in the same deletion as this one, inside one insertion. */
export function continuesDeletion(first: Marked): (run: Marked) => boolean {
  const { departure } = revisionParts(first);
  return (run) => sameRevision(departure, revisionParts(run).departure);
}

/**
 * Where a span that starts at a run ends (exclusive): every run `continues` accepts, and the
 * comment markers between them, never a marker at its end.
 */
export function revisionSpan(runs: Marked[], from: number, continues: (run: Marked) => boolean): number {
  let end = from + 1;
  for (let i = end; i < runs.length; i++) {
    if (runs[i]?.[RAW] !== undefined) continue;
    if (!continues(runs[i]!)) break;
    end = i + 1;
  }
  return end;
}

/** Each move's source and destination range: how many body runs it holds, and how many are written. */
export class MoveRanges {
  private ranges = new Map<string, { total: number; seen: number; id: number }>();

  constructor(doc: Any) {
    mapOwners(doc, undefined, (run, _path, where) => {
      if (where !== "body" || !isPlainObject(run.revision)) return run;
      for (const kind of ["moveFrom", "moveTo"]) {
        const name = (run.revision as Any)[kind]?.name;
        if (typeof name !== "string") continue;
        const range = this.ranges.get(`${kind}|${name}`) ?? { total: 0, seen: 0, id: 0 };
        range.total++;
        this.ranges.set(`${kind}|${name}`, range);
      }
      return run;
    });
  }

  get(kind: string, entry: Any): { total: number; seen: number; id: number } | null {
    return this.ranges.get(`${kind}|${entry.name}`) ?? null;
  }
}
