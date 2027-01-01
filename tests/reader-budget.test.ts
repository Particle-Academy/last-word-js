import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { Agent } from "../src/agent";
import { OdtReader } from "../src/reader/odt-reader";
import type { DomElement } from "../src/reader/odt/xml-dom";
import { ArchiveRefused } from "../src/exceptions";

const fixture = JSON.parse(readFileSync(new URL("./fixtures/reader-budget.json", import.meta.url), "utf8"));
function texts(node: unknown): string[] {
  if (node === null || typeof node !== "object") return [];
  const text = "text" in node && typeof node.text === "string" ? [node.text] : [];
  return text.concat(...Object.values(node).filter(x => x !== null && typeof x === "object").map(texts));
}
describe("ODT reader budgets", () => {
  for (const row of fixture.cases) it(`applies the repeated-byte option to ${row.name}`, () => {
    const bytes = new Uint8Array(Buffer.from(row.data, "base64"));
    expect(texts(Agent.read(bytes))).toEqual(row.ordinary);
    expect(() => Agent.read(bytes, { maxRepeatedBytes: 1 })).toThrow(ArchiveRefused);
  });
});

type Internals = { automaticStyles: Map<string, DomElement>; listStyles: Map<string, DomElement>; flags(name: string): Record<string, boolean>; breaks(name: string, attribute: string): boolean; listIsOrdered(name: string): boolean };
let reads = 0;
class CountedAttributes extends Map<string, string> {
  override get(key: string): string | undefined { reads++; return super.get(key); }
}
function styles(cycle = false): Internals {
  const parsed = new OdtReader() as unknown as Internals & { read(bytes: Uint8Array): unknown };
  parsed.read(new Uint8Array(Buffer.from(fixture.styles, "base64")));
  const wrap = (element: DomElement) => {
    element.attrs = new CountedAttributes(element.attrs);
    for (const child of element.children) if (typeof child !== "string") wrap(child);
  };
  for (const element of [...parsed.automaticStyles.values(), ...parsed.listStyles.values()]) wrap(element);
  if (cycle) parsed.automaticStyles.get("S0")!.attrs.set("style:parent-style-name", "S5");
  const reader = new OdtReader() as unknown as Internals;
  reader.automaticStyles = parsed.automaticStyles;
  reader.listStyles = parsed.listStyles;
  return reader;
}
it("resolves ODT style properties once per read rather than per use", () => {
  const reader = styles(); reads = 0;
  for (let again = 0; again < 12; again++) for (let i = 0; i < 6; i++) expect(reader.flags(`S${i}`).bold).toBe(true);
  expect(reads).toBeLessThanOrEqual(120);
});
it("keeps nearest style properties when ODT parent links cycle", () => {
  const reader = styles(true);
  expect(reader.flags("S0")).toEqual({ bold: true, italic: true });
  expect(reader.flags("S5")).toEqual({ bold: true });
});
it("resolves a list style once rather than once per list", () => {
  const reader = styles(); reads = 0;
  for (let i = 0; i < 12; i++) expect(reader.listIsOrdered("L")).toBe(false);
  expect(reads).toBeLessThanOrEqual(8);
});
it("resolves a paragraph break property once per style", () => {
  const reader = styles(); reads = 0;
  for (let i = 0; i < 12; i++) {
    expect(reader.breaks("S0", "fo:break-before")).toBe(true);
    expect(reader.breaks("S0", "fo:break-after")).toBe(false);
  }
  expect(reads).toBeLessThanOrEqual(4);
});

for (const [name, budget, text] of [["copy", 4, "ABCDABCD"], ["overlap", 2, "ABCDCD"], ["unicode", 2, "éé"]] as const) {
  it(`honours the repeat budget for legacy ${name}`, () => {
    const data = new Uint8Array(Buffer.from(fixture.legacy[name], "base64"));
    expect(texts(Agent.read(data, { maxRepeatedBytes: budget }))).toEqual([text]);
    expect(() => Agent.read(data, { maxRepeatedBytes: budget - 1 })).toThrow(ArchiveRefused);
  });
}
it("keeps first stored legacy bytes and records free", () => {
  for (const [name, text] of [["stored", "ABCD"], ["stored-models", "A"]]) {
    expect(texts(Agent.read(new Uint8Array(Buffer.from(fixture.legacy[name!], "base64")), { maxRepeatedBytes: 1 }))).toEqual([text]);
  }
});
it("counts legacy copied records as well as their text", () => {
  const data = new Uint8Array(Buffer.from(fixture.legacy.models, "base64"));
  expect(texts(Agent.read(data, { maxRepeatedBytes: 100 }))).toEqual(["A", "A"]);
  expect(() => Agent.read(data, { maxRepeatedBytes: 10 })).toThrow(ArchiveRefused);
});
for (const row of fixture.pies) it(`accounts chart text within the shared budget: ${row.name}`, () => {
  const data = new Uint8Array(Buffer.from(row.data, "base64"));
  const ordinary = Agent.read(data);
  expect(ordinary.blocks).toHaveLength(2);
  expect((ordinary.blocks[0] as any).option.series[0].data[0].name).toBe("Label");
  expect(Agent.read(data, { maxRepeatedBytes: row.name === "global" ? 9 : 4 }).blocks).toHaveLength(row.name === "shared" ? 0 : 1);
});
it("uses one exact ODT copy budget across stored cells and reads", () => {
  const data = new Uint8Array(Buffer.from(fixture.cases[0].data, "base64")), budget = fixture.cellBytes * 2;
  const reader = new OdtReader({}, budget);
  expect(texts(reader.read(data))).toEqual(fixture.cases[0].ordinary);
  expect(texts(reader.read(data))).toEqual(fixture.cases[0].ordinary);
  expect(() => Agent.read(data, { maxRepeatedBytes: budget - 1 })).toThrow(ArchiveRefused);
  expect(() => Agent.read(new Uint8Array(Buffer.from(fixture.mixed, "base64")), { maxRepeatedBytes: fixture.cellBytes })).toThrow(ArchiveRefused);
  const spaces = new Uint8Array(Buffer.from(fixture.cases[2].data, "base64"));
  expect(texts(Agent.read(spaces, { maxRepeatedBytes: 12 }))).toEqual(fixture.cases[2].ordinary);
  expect(() => Agent.read(spaces, { maxRepeatedBytes: 11 })).toThrow(ArchiveRefused);
});
it("resets ODT metadata and keeps stored content free", () => {
  const reader = new OdtReader({}, 1) as unknown as Internals & { read(data: Uint8Array): unknown };
  expect(texts(reader.read(new Uint8Array(Buffer.from(fixture.styles, "base64"))))).toEqual(["Text"]);
  expect(reader.flags("S5")).toEqual({ bold: true });
  expect(reader.breaks("S0", "fo:break-before")).toBe(true);
  expect(reader.listIsOrdered("L")).toBe(false);
  reader.read(new Uint8Array(Buffer.from(fixture.stylesChanged, "base64")));
  expect(reader.flags("S5")).toEqual({});
  expect(reader.breaks("S0", "fo:break-before")).toBe(false);
  expect(reader.listIsOrdered("L")).toBe(true);
  reader.read(new Uint8Array(Buffer.from(fixture.stylesOrder, "base64")));
  expect(Object.keys(reader.flags("S5"))).toEqual(["italic", "bold"]);
});
