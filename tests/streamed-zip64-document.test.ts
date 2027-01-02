import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { Agent } from "../src/agent";
import { SourceArchive } from "../src/zip/source-archive";
const fixture = JSON.parse(readFileSync(new URL("./fixtures/streamed-zip64-document.json", import.meta.url), "utf8"));
const ordinary = new Uint8Array(Buffer.from(fixture.ordinary, "base64"));
describe("ZIP64 through the public document API", () => {
  it.each(fixture.cases)("reads $name", (row) => {
    expect(Agent.read(new Uint8Array(Buffer.from(row.base64, "base64")))).toEqual(Agent.read(ordinary));
  });
  it.each(fixture.cases)("converts $name without changing other local records", (row) => {
    const data = new Uint8Array(Buffer.from(row.base64, "base64"));
    const converted = Agent.convertTemplate(data);
    expect(Agent.read(converted)).toEqual(Agent.read(Agent.convertTemplate(ordinary)));
    expect(Agent.read(Agent.convertTemplate(converted))).toEqual(Agent.read(ordinary));
    const records = new Map(SourceArchive.open(converted).entries().map(entry => [entry.name, entry]));
    for (const entry of SourceArchive.open(data).entries()) {
      if (entry.name === "[Content_Types].xml") continue;
      const target = records.get(entry.name)!;
      expect(converted.slice(target.local, target.finish)).toEqual(data.slice(entry.local, entry.finish));
    }
  });
});
