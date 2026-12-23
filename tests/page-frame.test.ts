import { describe, expect, it } from "vitest";
import { Agent, Schema } from "../src";
import { PHP_READY, partsOf, sameFiles, sameVerdicts } from "./support/php-engine";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

const doc = (page: Any): Any => ({ page, blocks: [{ type: "paragraph", runs: [{ text: "Framed" }] }] });
const FRAME = { style: "double", width: 3, color: "#8B6F1E", inset: 18 };

const GOOD: [string, Any][] = [
  ["a colour", { background: "#FFF8E7" }],
  ["a frame", { border: FRAME }],
  ["both, landscape A4, with a header", { size: "a4", orientation: "landscape", header: { left: "L" }, background: "#eeeeee", border: { style: "dashed", width: 1.5 } }],
  ["the default frame", { border: { style: "single" } }],
  ["an inset measured from the text", { margins: { top: 90, left: 80 }, border: { inset: 40, width: 2 } }],
  ["no frame", { border: { style: "none" } }],
];
const BAD: [string, Any][] = [
  ["a colour by name", { background: "red" }],
  ["a frame that is a string", { border: "single" }],
  ["a list", { border: [1] }],
  ["every key wrong", { border: { style: "wavy", width: 0, color: "red", inset: -1 } }],
  ["words for numbers, out of range", { border: { width: "3", inset: 20000 } }],
  ["no room inside", { border: { inset: 300, width: 10 } }],
];

describe("page.background and page.border", () => {
  it("writes the colour, the setting that shows it, and the frame, and reads them back", () => {
    const parts = partsOf(Agent.toBytes(doc({ background: "#fff8e7", border: FRAME })));
    expect(parts["word/document.xml"]).toContain('<w:background w:color="FFF8E7"/><w:body>');
    expect(parts["word/document.xml"]).toContain('<w:pgBorders w:offsetFrom="page"><w:top w:val="double" w:sz="8" w:space="18" w:color="8B6F1E"/>');
    expect(parts["word/settings.xml"]).toContain("<w:displayBackgroundShape/>");
    expect(Agent.read(Agent.toBytes(doc({ background: "#FFF8E7", border: FRAME }))).page).toEqual({ background: "#FFF8E7", border: FRAME });
  });

  it("refuses what cannot be drawn, and repair drops it with the reason", () => {
    for (const [name, page] of BAD) {
      expect(Agent.validate(doc(page)).length, name).toBeGreaterThan(0);
      const fixed = Agent.validateAndRepair(doc(page));
      expect(fixed.ok, name).toBe(true);
      expect(fixed.errors.some((e) => e.message.startsWith("removed an invalid page")), name).toBe(true);
    }
  });

  it("fills a frame's defaults in for a viewer", () => {
    expect(Schema.pageFrame(doc({ border: {} }))).toEqual({ style: "single", width: 0.5, color: "#000000", inset: 24 });
    expect(Schema.pageFrame(doc({ border: { style: "none" } }))).toBeNull();
    expect(Schema.pageFrame(doc({}))).toBeNull();
  });

  it.skipIf(!PHP_READY)("is PHP's: the parts, the read, the errors and the repair", () => {
    sameFiles(GOOD.map(([name, page]) => ({ name, doc: doc(page) })));
    sameFiles([{ name: "a frame on a later stretch", doc: { page: { border: FRAME }, blocks: [
      { type: "paragraph", runs: [{ text: "a" }] },
      { type: "pageBreak", page: { orientation: "landscape", border: { width: 1 } } },
      { type: "paragraph", runs: [{ text: "b" }] },
    ] } }]);
    sameVerdicts([...GOOD, ...BAD].map(([name, page]) => ({ name, doc: doc(page) })), /^\/page\/(background|border)/);
  });
});
