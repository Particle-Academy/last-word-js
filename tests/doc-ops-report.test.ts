import { describe, it, expect } from "vitest";
import { Agent, DocReducer } from "../src";
import { type Any, deepFreeze, lwOpsDoc, p } from "./doc-ops-fixtures";

/*
 * Agent.reduceWithReport (last-word#14), ported case for case from PHP
 * `tests/Unit/DocOpsReportTest.php`: reduce() skips an op it cannot place and
 * says nothing. The report names each skipped op by its position in the list,
 * with the same stable code and message PHP gives. That PHP agrees on every
 * parity case is `doc-ops-parity.test.ts`.
 */

const x = p("x");
const UNRESOLVED = "The path does not lead to a list in this document.";

/** name => [op, code, reason] */
const SKIP_CASES: Record<string, [Any, string, string]> = {
  // The four cases from the issue.
  "items op at a blocks path": [{ op: "items.replace", path: "/blocks", index: 3, item: { runs: [] } }, "wrong-list-kind", "items ops edit a list whose path ends in /items or /children."],
  "value under the wrong key": [{ op: "items.replace", path: "/blocks/3/items", index: 0, block: { runs: [] } }, "missing-value", "items.replace carries its value under `item`."],
  "replace past the end": [{ op: "blocks.replace", path: "/blocks", index: 8, block: x }, "index-out-of-range", "`index` 8 is outside a list of 8."],
  "remove past the end": [{ op: "blocks.remove", path: "/blocks", index: 99 }, "index-out-of-range", "`index` 99 is outside a list of 8."],
  "move from past the end": [{ op: "items.move", path: "/blocks/3/items", from: 2, to: 0 }, "index-out-of-range", "`from` 2 is outside a list of 2."],
  "unknown op": [{ op: "blocks.frobnicate", path: "/blocks" }, "unknown-op", "Not an op in the op schema."],
  // The rest of the reducer's skips.
  "op name not a string": [{ op: ["blocks.remove"], path: "/blocks", index: 0 }, "unknown-op", "Not an op in the op schema."],
  "negative index": [{ op: "blocks.remove", path: "/blocks", index: -1 }, "index-out-of-range", "`index` -1 is outside a list of 8."],
  "index not a position": [{ op: "blocks.remove", path: "/blocks", index: "abc" }, "invalid-index", "`index` is not a 0-based integer."],
  "index missing": [{ op: "rows.replace", path: "/blocks/4/rows", row: { cells: [] } }, "invalid-index", "`index` is not a 0-based integer."],
  "insert index not a position": [{ op: "blocks.insert", path: "/blocks", index: true, block: x }, "invalid-index", "`index` is not a 0-based integer."],
  "move to not a position": [{ op: "blocks.move", path: "/blocks", from: 0, to: "end" }, "invalid-index", "`to` is not a 0-based integer."],
  "insert without its value": [{ op: "cells.insert", path: "/blocks/4/rows/0/cells", index: 0 }, "missing-value", "cells.insert carries its value under `cell`."],
  "path not a pointer": [{ op: "blocks.remove", path: "blocks", index: 0 }, "invalid-path", "`path` is not a JSON Pointer."],
  "path not a string": [{ op: "blocks.remove", path: ["/blocks"], index: 0 }, "invalid-path", "`path` is not a JSON Pointer."],
  "path through nothing": [{ op: "blocks.replace", path: "/nowhere/blocks", index: 0, block: x }, "path-unresolved", UNRESOLVED],
  "list reached by name": [{ op: "blocks.insert", path: "/blocks/blocks", index: 0, block: x }, "path-unresolved", UNRESOLVED],
  "remove from a list that is not there": [{ op: "items.remove", path: "/blocks/3/items/1/children", index: 0 }, "path-unresolved", UNRESOLVED],
  "path to something not a list": [{ op: "blocks.remove", path: "/blocks/1/blocks", index: 0 }, "path-unresolved", UNRESOLVED],
  "path ends on a value that is not a list": [{ op: "blocks.insert", path: "/title/blocks", index: 0, block: x }, "path-unresolved", UNRESOLVED],
  "doc.replace without a doc": [{ op: "doc.replace", doc: "x" }, "invalid-doc", "doc.replace needs a `doc` object."],
  "doc.set on blocks": [{ op: "doc.set", key: "blocks", value: [] }, "invalid-key", "doc.set needs a string `key` other than `blocks`."],
  "doc.set key not a string": [{ op: "doc.set", key: true, value: "x" }, "invalid-key", "doc.set needs a string `key` other than `blocks`."],
};

describe("Agent.reduceWithReport", () => {
  describe("reports each skipped op with its index, op, code and reason", () => {
    for (const [name, [op, code, reason]] of Object.entries(SKIP_CASES)) {
      it(name, () => {
        const d = deepFreeze(lwOpsDoc());
        const result = Agent.reduceWithReport(d, op);

        expect(result.skipped).toEqual([{ index: 0, op: typeof op.op === "string" ? op.op : null, code, reason }]);
        expect(result.document).toEqual(d);
      });
    }
  });

  it("reports a value that is not a list at the end of the path as not-a-list", () => {
    const d = lwOpsDoc();
    d.blocks[3].items[1].children = "not a list";

    expect(Agent.reduceWithReport(d, { op: "items.insert", path: "/blocks/3/items/1/children", index: 0, item: { runs: [] } }).skipped).toEqual([
      { index: 0, op: "items.insert", code: "not-a-list", reason: "The path leads to something that is not a list." },
    ]);
  });

  it("returns the document reduce() returns, for every skip case and for all of them at once", () => {
    const d = deepFreeze(lwOpsDoc());
    const ops = Object.values(SKIP_CASES).map(([op]) => op);

    for (const op of ops) {
      expect(Agent.reduceWithReport(d, [op]).document).toEqual(Agent.reduce(d, [op]));
    }

    // Interleaved with ops that apply, so the skips are judged against the
    // document as it stands at that point.
    const mixed = ops.flatMap((op) => [op, { op: "blocks.insert", path: "/blocks", index: 0, block: p("added") }]);

    expect(Agent.reduceWithReport(d, mixed).document).toEqual(Agent.reduce(d, mixed));
    expect(Agent.reduceWithReport(d, mixed).skipped.length).toBeLessThan(ops.length);
    expect(d).toEqual(lwOpsDoc());
  });

  it("reports only the ops it skipped, by their position in the list", () => {
    const d = lwOpsDoc();
    const ops: Any[] = [
      { op: "blocks.remove", path: "/blocks", index: 7 },
      { op: "blocks.remove", path: "/blocks", index: 7 },
      { op: "doc.set", key: "title", value: "Q4" },
      { op: "nope" },
    ];

    const result = Agent.reduceWithReport(d, ops);

    // The second remove is judged after the first: the list has 7 blocks left.
    expect(result.skipped).toEqual([
      { index: 1, op: "blocks.remove", code: "index-out-of-range", reason: "`index` 7 is outside a list of 7." },
      { index: 3, op: "nope", code: "unknown-op", reason: "Not an op in the op schema." },
    ]);
    expect(result.document).toEqual(Agent.reduce(d, ops));
    expect(result.document.title).toBe("Q4");
  });

  it("reports nothing when every op applies, including inserts that clamp and create a list", () => {
    const d = lwOpsDoc();
    const ops: Any[] = [
      { op: "blocks.insert", path: "/blocks", index: 999, block: p("end") },
      { op: "items.insert", path: "/blocks/3/items/1/children", index: 0, item: { runs: [{ text: "Retail" }] } },
      { op: "blocks.move", path: "/blocks", from: 0, to: 99 },
      { op: "doc.replace", doc: d },
    ];

    expect(Agent.reduceWithReport(d, ops)).toEqual({ document: Agent.reduce(d, ops), skipped: [] });
    expect(Agent.reduceWithReport(d, [])).toEqual({ document: d, skipped: [] });
  });

  it("uses only codes from the closed list", () => {
    const codes = [...new Set([...Object.values(SKIP_CASES).map(([, code]) => code), "not-a-list"])];

    expect(Object.keys(DocReducer.SKIP_CODES).sort()).toEqual(codes.sort());
  });
});
