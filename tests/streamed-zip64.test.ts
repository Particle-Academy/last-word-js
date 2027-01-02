import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { SourceArchive } from "../src/zip/source-archive";
import { ArchiveRefused } from "../src/exceptions";

const cases = JSON.parse(readFileSync(new URL("./fixtures/streamed-zip64.json", import.meta.url), "utf8")).cases;
describe("streamed ZIP64", () => {
  it.each(cases)("$name", (row) => {
    const data = new Uint8Array(Buffer.from(row.base64, "base64"));
    if (row.reason) {
      let failure: unknown;
      try { SourceArchive.open(data, row.limits); } catch (error) { failure = error; }
      expect(failure).toBeInstanceOf(ArchiveRefused);
      expect((failure as ArchiveRefused).reason).toBe(row.reason);
      if (row.limit) expect(failure).toMatchObject({limit: row.limit, max: row.max, actual: row.actual});
    } else {
      const source = SourceArchive.open(data, row.limits);
      expect(source.toBytes()).toEqual(data);
      expect(source.names()).toEqual(Object.keys(row.parts));
      for (const [name, value] of Object.entries(row.parts)) expect(source.read(name)).toEqual(new TextEncoder().encode(value as string));
      for (const entry of source.entries()) expect(entry.finish).toBeGreaterThan(entry.local);
    }
  });
});
