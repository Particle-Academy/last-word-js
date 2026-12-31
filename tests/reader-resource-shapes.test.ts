import { expect, it } from "vitest";
import { XmlBudget } from "../src/zip/xml-budget";
import { DEFAULT_ARCHIVE_LIMITS } from "../src/zip/source-archive";
import shapes from "./fixtures/reader-word-shapes.json";

const limits = { ...DEFAULT_ARCHIVE_LIMITS, maxModelElements: 10000000, maxStructureElements: 10000000, maxStyles: 10000000, maxTotalAttributes: 10000000 };
it("keeps all 32 supplied malformed shapes", () => expect(Object.keys(shapes)).toHaveLength(32));
for (const [name, [unit, prefix]] of Object.entries(shapes)) for (const encoding of ["utf8", "utf16le", "utf16be"] as const) {
  it(`scans ${name} ${encoding} linearly`, () => {
    const elapsed = (size: number): number => {
      const text = "<w:document>" + prefix + unit.repeat(size);
      let data = Buffer.from(text, encoding === "utf8" ? "utf8" : "utf16le");
      if (encoding === "utf16be") data.swap16();
      if (encoding !== "utf8") data = Buffer.concat([Buffer.from(encoding === "utf16le" ? [255, 254] : [254, 255]), data]);
      const samples: number[] = [];
      for (let i = 0; i < 2; i++) {
        const budget = new XmlBudget(limits);
        const start = process.cpuUsage();
        budget.check(data, "part.xml");
        const used = process.cpuUsage(start);
        samples.push((used.user + used.system) / 1000000);
      }
      return Math.min(...samples);
    };
    const small = elapsed(5000), large = elapsed(20000);
    expect(large).toBeLessThan(Math.max(0.15, small * 8));
  });
}

it("counts the element immediately following broken closing tags", () => {
  const budget = new XmlBudget({ ...limits, maxStructureElements: 1 });
  expect(() => budget.check(new TextEncoder().encode("<root>" + "</a".repeat(21) + "<p/>"), "part.xml")).toThrow("maxStructureElements");
});
it("keeps a style scope after a matched closing name with no delimiter", () => {
  const budget = new XmlBudget({ ...limits, maxStyles: 2 });
  expect(() => budget.check(new TextEncoder().encode("<styles></styles<p/><p/>"), "part.xml")).toThrow("maxStyles");
});
