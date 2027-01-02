import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { Agent } from "../src/agent";
import { ArchiveRefused } from "../src/exceptions";
import { SourceArchive, type ArchiveLimits } from "../src/zip/source-archive";

interface OptionCase { key: keyof ArchiveLimits; python: string; default: number }
const cases: OptionCase[] = JSON.parse(readFileSync(new URL("./fixtures/archive-options.json", import.meta.url), "utf8"));
function bytes(format = "docx"): Uint8Array {
  return readFileSync(new URL(`../test/fixtures/formats/report.${format}`, import.meta.url));
}
function refused(read: () => unknown, key: string): void {
  let error: unknown;
  try { read(); } catch (caught) { error = caught; }
  expect(error).toBeInstanceOf(ArchiveRefused);
  const failure = error as ArchiveRefused;
  expect([failure.reason, failure.limit, failure.max]).toEqual(["archive_limit", key, 1]);
  expect(failure.actual).toBeGreaterThan(1);
  expect(failure.message).toContain(key);
  expect(failure.message).toContain("1");
}
it("has all five shared archive settings", () => expect(cases).toHaveLength(5));
for (const row of cases) {
  for (const format of ["docx", "odt"]) {
    it(`forwards ${row.key} through the ${format} read and alias`, () => {
      const data = bytes(format), normal = Agent.read(data);
      for (const method of ["read", "fromBytes"] as const) {
        refused(() => Agent[method](data, { [row.key]: 1 }), row.key);
        expect(Agent[method](data, { [row.key]: row.default })).toEqual(normal);
      }
    });
  }
  it(`names the low-level ${row.key} budget`, () => refused(() => SourceArchive.open(bytes(), { [row.key]: 1 }), row.key));
  for (const bad of [0, -1, true, 1.5, "1", Number.POSITIVE_INFINITY]) {
    it(`refuses invalid ${row.key} value ${String(bad)}`, () => {
      expect(() => Agent.read(bytes(), { [row.key]: bad } as never)).toThrow(row.key);
    });
  }
}
