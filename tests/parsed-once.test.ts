import { beforeEach, describe, expect, it, vi } from "vitest";
import { Agent } from "../src";
import { NS, docx, p, run, t, words } from "./support/docx";

/** What a file holds once and shows many times is parsed once, and so is what cannot be parsed. */

const parsed: string[] = [];
vi.mock("../src/reader/xml", async (original) => {
  const real = await original<typeof import("../src/reader/xml")>();
  return { ...real, parseXml: (xml: string, ...rest: []) => (parsed.push(xml), real.parseXml(xml, ...rest)) };
});
const encoded = vi.hoisted(() => ({ bytes: 0 }));
vi.mock("../src/helpers/image-size", async (original) => {
  const real = await original<typeof import("../src/helpers/image-size")>();
  return { ...real, base64Encode: (bytes: Uint8Array) => ((encoded.bytes += bytes.length), real.base64Encode(bytes)) };
});

const times = (mark: string): number => parsed.filter((xml) => xml.includes(mark)).length;
beforeEach(() => {
  parsed.length = 0;
  encoded.bytes = 0;
});

const chart = run('<w:drawing><wp:inline><wp:extent cx="952500" cy="952500"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="c"/></a:graphicData></a:graphic></wp:inline></w:drawing>');
const section = (inner: string): string => p(run(t("s")), `<w:sectPr>${inner}<w:titlePg/></w:sectPr>`);
const HEADERS = '<w:headerReference w:type="first" r:id="h"/><w:footerReference w:type="first" r:id="h"/>';

describe("a part a file shows many times", () => {
  it("is parsed once: a header, by whatever key it is shown", () => {
    const doc = Agent.read(docx(section(HEADERS).repeat(20) + words("end"), { "word/h.xml": `<w:hdr ${NS}>${words("MARK")}${words("two")}</w:hdr>` }, [["h", "header", "h.xml"]]));
    expect(JSON.stringify(doc).split("MARK")).toHaveLength(41);
    expect(times("MARK")).toBe(1);
  });

  it("is parsed once when it cannot be read: a header, a chart", () => {
    const file = docx(section(HEADERS).repeat(20) + p(chart).repeat(20) + words("end"), { "word/h.xml": `<w:hdr ${NS}>HEADMARK`, "word/c.xml": "<c:chartSpace>CHARTMARK" }, [["h", "header", "h.xml"], ["c", "chart", "c.xml"]]);
    const doc = Agent.read(file);
    expect([times("HEADMARK"), times("CHARTMARK")]).toEqual([1, 1]);
    expect(doc.unrepresented).toEqual([{ where: "/blocks", kind: "chart", count: 20 }]);
  });

  it("is encoded once: a picture", () => {
    const png = new Uint8Array(1000);
    const picture = run('<w:drawing><wp:inline><wp:extent cx="95250" cy="95250"/><a:graphic><a:graphicData uri="x"><a:blip r:embed="i"/></a:graphicData></a:graphic></wp:inline></w:drawing>');
    const doc = Agent.read(docx(p(picture).repeat(50), { "word/media/i.png": png }, [["i", "image", "media/i.png"]]));
    expect(doc.blocks).toHaveLength(50);
    expect(encoded.bytes).toBe(1000);
  });
});
