import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { describe, it, expect } from "vitest";
import { fromMarkdown, toMarkdown } from "../src";

/*
 * Nothing a table cell holds may end its cell or its row. test/fixtures/markdown-cells.json is
 * the PHP package's tests/fixtures/markdown-cells.json, byte for byte; each pins its sha256.
 */

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

const RAW = readFileSync(join(__dirname, "..", "test", "fixtures", "markdown-cells.json"), "utf8").replace(/\r\n/g, "\n");
const CASES: Any[] = JSON.parse(RAW).cases;
const cell = (text: string): Any => ({ blocks: [{ type: "paragraph", runs: [{ text }] }] });

/** The row a cell is in, written; and the cells and blocks it is read back as. */
function around(blocks: Any[]): { row: string; cells: Any[]; types: string[] } {
  const rows = [{ header: true, cells: [cell("one"), cell("two")] }, { cells: [{ blocks }, cell("next")] }];
  const markdown = toMarkdown({ blocks: [{ type: "table", rows }, { type: "paragraph", runs: [{ text: "after" }] }] } as Any);
  const lines = markdown.split(/\r\n|\r|\n/);
  expect(lines).toHaveLength(6);
  const back: Any[] = fromMarkdown(markdown).blocks;
  return { row: lines[2]!, cells: back[0].rows[1].cells, types: back.map((b) => b.type) };
}

/** As GFM splits it: a backslash and the character after it are a pair. */
const gfmCells = (row: string): number => row.replace(/\\./g, "").split("|").length - 2;

describe("a table cell in markdown stays in its column", () => {
  it("shares its cases with the other packages", () => {
    expect(createHash("sha256").update(RAW).digest("hex")).toBe("fe97527084a708f0b637cc746ed4f298a7d69857fe33484930ff93d9c908b32e");
  });

  it.each(CASES.map((c) => [c.name, c] as const))("%s", (_name, c) => {
    const { row, cells, types } = around(c.blocks);
    expect(gfmCells(row)).toBe(2);
    expect(types).toEqual(["table", "paragraph"]);
    expect(cells).toHaveLength(2);
    expect(cells[1]).toEqual(cell("next"));
    const runs: Any[] = cells[0].blocks[0].runs;
    expect(runs.map((r) => r.text).join("")).toBe(c.text);
    expect(runs.filter((r) => "link" in r).map((r) => r.link)).toEqual("link" in c ? [c.link] : []);
  });

  // Only this package writes these in a cell; the others leave them out.
  it.each([
    ["a table", [{ type: "table", rows: [{ cells: [cell("a|b"), cell("c\\|d")] }, { cells: [cell("e"), cell("f")] }] }]],
    ["a picture whose address has a pipe", [{ type: "image", src: "https://e.example/a\\|b|c\r\n", alt: "x|y\\" }]],
    ["a list", [{ type: "list", items: [{ runs: [{ text: "a\\|b", code: true }], children: [{ runs: [{ text: "c\rd|" }] }] }] }]],
    ["a quote", [{ type: "quote", blocks: [{ type: "code", text: "a\\|b\r\n|c" }] }]],
  ])("%s in a cell", (_name, blocks) => {
    const { row, cells, types } = around(blocks);
    expect(gfmCells(row)).toBe(2);
    expect(types).toEqual(["table", "paragraph"]);
    expect(cells).toHaveLength(2);
    expect(cells[1]).toEqual(cell("next"));
  });
});
