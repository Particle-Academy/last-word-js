import { describe, expect, it, vi } from "vitest";
import { deflateRawSync } from "node:zlib";
import { crc32 } from "../src/zip/crc32";
import { SourceArchive, DEFAULT_ARCHIVE_LIMITS } from "../src/zip/source-archive";
import { XmlBudget } from "../src/zip/xml-budget";
import { ArchiveRefused } from "../src/exceptions";
import { Agent } from "../src/agent";
import cases from "./fixtures/reader-resource-cases.json";
const enc = new TextEncoder();
type Entry = { name: string; data: Uint8Array; method?: number; flags?: number; size?: number; crc?: number; descriptor?: boolean };
const text = (name: string, value: string, options: Partial<Entry> = {}): Entry => ({ name, data: enc.encode(value), ...options });
function fixture(entries: Entry[], comment = new Uint8Array()): Uint8Array {
  const locals: Uint8Array[] = [], central: Uint8Array[] = [];
  let offset = 0;
  for (const entry of entries) {
    const name = enc.encode(entry.name), method = entry.method ?? 0;
    const flags = entry.flags ?? (entry.descriptor ? 0x0808 : 0x0800);
    const data = method === 8 ? new Uint8Array(deflateRawSync(entry.data)) : entry.data;
    const crc = entry.crc ?? crc32(entry.data), size = entry.size ?? entry.data.length;
    const local = new Uint8Array(30 + name.length + data.length + (entry.descriptor ? 16 : 0));
    const lv = new DataView(local.buffer);
    lv.setUint32(0, 0x04034b50, true); lv.setUint16(4, 20, true); lv.setUint16(6, flags, true); lv.setUint16(8, method, true);
    lv.setUint16(12, 33, true); lv.setUint32(14, entry.descriptor ? 0 : crc, true);
    lv.setUint32(18, entry.descriptor ? 0 : data.length, true); lv.setUint32(22, entry.descriptor ? 0 : size, true);
    lv.setUint16(26, name.length, true); local.set(name, 30); local.set(data, 30 + name.length);
    if (entry.descriptor) {
      const at = 30 + name.length + data.length;
      lv.setUint32(at, 0x08074b50, true); lv.setUint32(at + 4, crc, true);
      lv.setUint32(at + 8, data.length, true); lv.setUint32(at + 12, size, true);
    }
    const cd = new Uint8Array(46 + name.length), cv = new DataView(cd.buffer);
    cv.setUint32(0, 0x02014b50, true); cv.setUint16(4, 20, true); cv.setUint16(6, 20, true);
    cv.setUint16(8, flags, true); cv.setUint16(10, method, true); cv.setUint16(14, 33, true);
    cv.setUint32(16, crc, true); cv.setUint32(20, data.length, true); cv.setUint32(24, size, true);
    cv.setUint16(28, name.length, true); cv.setUint32(42, offset, true); cd.set(name, 46);
    locals.push(local); central.push(cd); offset += local.length;
  }
  const cdSize = central.reduce((size, part) => size + part.length, 0);
  const out = new Uint8Array(offset + cdSize + 22 + comment.length);
  let pos = 0;
  for (const part of [...locals, ...central]) { out.set(part, pos); pos += part.length; }
  const end = new DataView(out.buffer, pos);
  end.setUint32(0, 0x06054b50, true); end.setUint16(8, entries.length, true); end.setUint16(10, entries.length, true);
  end.setUint32(12, cdSize, true); end.setUint32(16, offset, true); end.setUint16(20, comment.length, true);
  out.set(comment, pos + 22); return out;
}

const zipped = (parts: Record<string, string>) => fixture(Object.entries(parts).map(([name, data]) => text(name, data)));
function answer(read: () => unknown): unknown[] {
  try { read(); } catch (error) {
    if (error instanceof ArchiveRefused) return [error.reason, error.limit, error.max, error.actual];
    throw error;
  }
  return [null, null, null, null];
}
describe("reader resource budgets before XML trees", () => {
  for (const c of cases) it(c.name, () => {
    const source = SourceArchive.open(zipped(c.parts as Record<string, string>), c.limits);
    expect(answer(() => { for (const part of Object.keys(c.parts)) source.read(part); })).toEqual(c.expected);
  });
  it("honours a public app budget and an explicit larger budget", () => {
    const bytes = Agent.toBytes({ blocks: [{ type: "paragraph", runs: [{ text: "Example" }] }] });
    expect(answer(() => Agent.read(bytes, { maxStructureElements: 1 }))).toEqual(["archive_limit", "maxStructureElements", 1, 2]);
    expect(Agent.read(bytes, { maxStructureElements: 10000 })).toEqual(Agent.read(bytes));
  });
  it("does not charge the cached part twice and resets per archive", () => {
    const bytes = zipped({ "part.xml": "<a/>" });
    const source = SourceArchive.open(bytes, { maxStructureElements: 1 });
    expect(source.read("part.xml")).toEqual(enc.encode("<a/>"));
    expect(source.read("part.xml")).toEqual(enc.encode("<a/>"));
    expect(SourceArchive.open(bytes, { maxStructureElements: 1 }).read("part.xml")).toEqual(enc.encode("<a/>"));
  });
  it("never accepts a previously refused part", () => {
    const source = SourceArchive.open(zipped({ "part.xml": "<a><b/></a>" }), { maxStructureElements: 1 });
    expect(answer(() => source.read("part.xml"))[1]).toBe("maxStructureElements");
    expect(answer(() => source.read("part.xml"))[1]).toBe("maxStructureElements");
  });
  for (const [name, max, xml] of [
    ["maxStructureElements", 2000000, "<r>" + "<q/>".repeat(2000000) + "</r>"],
    ["maxStyles", 100000, "<styles>" + "<style/>".repeat(100000) + "</styles>"],
    ["maxTotalAttributes", 2500000, '<r one="1">' + ("<p" + Array.from({ length: 250 }, (_, i) => ` a${i}="1"`).join("") + "/>").repeat(10000) + "</r>"],
  ] as const) it(`enforces default ${name}`, () => {
    const source = SourceArchive.open(zipped({ "part.xml": xml }));
    expect(answer(() => source.read("part.xml"))).toEqual(["archive_limit", name, max, max + 1]);
  });
  for (const [name, value] of [["maxStructureElements", 0], ["maxStructureElements", true], ["maxStyles", -1], ["maxStyles", "5000"], ["maxTotalAttributes", 1.5]] as const) {
    it(`validates ${name} ${value}`, () => {
      expect(() => Agent.read(Agent.toBytes({ blocks: [] }), { [name]: value } as never)).toThrow(`The option ${name} must be a whole number, 1 or more.`);
    });
  }
  for (const big of [false, true]) it(`counts UTF16 ${big ? "BE" : "LE"} without reading low bytes as markup`, () => {
    const bytes = Buffer.from('<r><p>ļ</p><p>🦊</p></r>', "utf16le");
    if (big) bytes.swap16();
    const data = new Uint8Array(Buffer.concat([Buffer.from(big ? [0xfe, 0xff] : [0xff, 0xfe]), bytes]));
    expect(answer(() => SourceArchive.open(fixture([{ name: "part.xml", data }]), { maxStructureElements: 2 }).read("part.xml"))).toEqual(["archive_limit", "maxStructureElements", 2, 3]);
    expect(SourceArchive.open(fixture([{ name: "part.xml", data }]), { maxStructureElements: 3 }).read("part.xml")).toEqual(data);
  });
  it("keeps counting after uncertain depth in a long text section", () => {
    const xml = "<r><![CDATA[" + "<fake>".repeat(260) + " ".repeat(10000001) + "</fake>".repeat(260) + "]]>" + "<p/>".repeat(301) + "</r>";
    expect(answer(() => SourceArchive.open(zipped({ "part.xml": xml }), { maxStructureElements: 300 }).read("part.xml"))).toEqual(["archive_limit", "maxStructureElements", 300, 301]);
  });
});

it("honours a public model element budget", () => {
  const bytes = Agent.toBytes({ blocks: [{ type: "paragraph", runs: [{ text: "Example" }] }] });
  expect(answer(() => Agent.read(bytes, { maxModelElements: 1 } as never))).toEqual(["archive_limit", "maxModelElements", 1, 2]);
  expect(Agent.read(bytes, { maxModelElements: 10000 } as never)).toEqual(Agent.read(bytes));
});
it("validates the public model element budget", () => {
  expect(() => Agent.read(Agent.toBytes({ blocks: [] }), { maxModelElements: false } as never)).toThrow("The option maxModelElements must be a whole number, 1 or more.");
});

it("enforces the default model budget", () => {
  expect(answer(() => SourceArchive.open(zipped({ "part.xml": "<root>" + "<p/>".repeat(400001) + "</root>" })).read("part.xml"))).toEqual(["archive_limit", "maxModelElements", 400000, 400001]);
});

it("pre-counts large UTF8 content without decoding the whole body", () => {
  const data = enc.encode("<root>" + "x".repeat(1000000) + "🦊</root>");
  const decode = vi.spyOn(TextDecoder.prototype, "decode");
  try {
    new XmlBudget(DEFAULT_ARCHIVE_LIMITS).check(data, "part.xml");
    expect(Math.max(0, ...decode.mock.calls.map(([input]) => input?.byteLength ?? 0))).toBeLessThan(1024);
  } finally { decode.mockRestore(); }
});

for (const name of ["maxStyles", "maxTotalAttributes"] as const) it(`forwards public ${name}`, () => {
  const bytes = Agent.toBytes({ blocks: [{ type: "paragraph", runs: [{ text: "Example" }] }] });
  expect(answer(() => Agent.read(bytes, { [name]: 1 }))).toEqual(["archive_limit", name, 1, 2]);
});
