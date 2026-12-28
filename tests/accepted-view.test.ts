import { describe, expect, it } from "vitest";
import { Agent, Revisions } from "../src";
import cases from "./fixtures/accepted-view.json";
import { docx } from "./support/docx";
import { askPhp, PHP_READY, sameReads } from "./support/php-engine";

type Doc = Record<string, any>;
function bookmarks(value: any): Doc[] {
  if (Array.isArray(value)) return value.flatMap(bookmarks);
  if (!value || typeof value !== "object") return [];
  return [...(typeof value.bookmark === "string" ? [value] : []), ...Object.values(value).flatMap(bookmarks)];
}

describe("accepted summaries and point bookmarks", () => {
  it("counts blocks, kinds and words in one accepted view, with changes separate", () => {
    const text = Agent.describe(cases.summary);
    expect(text).toContain("Blocks: 2\n");
    expect(text).toContain("Kinds: 1 paragraph, 1 heading\n");
    expect(text).toContain("Words: 4\n");
    expect(text).toContain("Tracked changes: 1");
    const clean = structuredClone(cases.summary) as Doc;
    delete clean.blocks[0].revision;
    expect(Agent.describe(clean)).toContain("Blocks: 3\nKinds: 2 paragraph, 1 heading");
  });

  for (const mode of ["accepted", "read"] as const) {
    it.each(cases.models)(`${mode}: $name`, ({ doc, point, accepted }) => {
      const original = structuredClone(doc);
      expect(Agent.validate(doc)).toEqual([]);
      const result = mode === "accepted" ? Revisions.accepted(doc.blocks) : Agent.read(Agent.toBytes(doc)).blocks;
      expect(bookmarks(result)).toEqual([{ text: "", bookmark: point }]);
      expect(result).toEqual(accepted);
      expect(doc).toEqual(original);
      if (mode === "read") expect(Agent.validate({ blocks: result })).toEqual([]);
    });
  }

  it.each(cases.files)("reader: $name", ({ body, parts, points }) => {
    const result = Agent.read(docx(body, parts));
    expect(bookmarks(result)).toEqual(points);
    expect(JSON.stringify(result)).not.toContain("gone");
    if (points.length === 0) expect(JSON.stringify(result)).toContain("visible");
  });

  it.skipIf(!PHP_READY)("reads the same model and raw documents as PHP", () => {
    sameReads([
      ...cases.models.map(({ name, doc }) => ({ name, bytes: Agent.toBytes(doc) })),
      ...cases.files.map(({ name, body, parts }) => ({ name, bytes: docx(body, parts) })),
    ]);
    const php = askPhp([{ say: cases.summary }])[0].describe as string;
    const js = Agent.describe(cases.summary);
    expect(js.split("\n").filter((line) => /^(Blocks|Kinds|Words|Tracked changes):/.test(line)).map((line) => line.replace(/^Kinds:/, "Block types:")))
      .toEqual(php.split("\n").filter((line) => /^(Blocks|Block types|Words|Tracked changes):/.test(line)));
  });
});
