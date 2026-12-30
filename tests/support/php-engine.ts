import { execFileSync } from "node:child_process";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { expect, vi } from "vitest";
import { Agent, unzipSync } from "../../src";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

const SCRIPT = join(__dirname, "..", "..", "scripts", "php-diff.php");

// These tests start PHP, which takes seconds when every file runs at once; what is timed has its own limit.
vi.setConfig({ testTimeout: 60_000 });

function php(args: string[]): string {
  return execFileSync("php", args, { shell: true, maxBuffer: 512 * 1024 * 1024, stdio: ["ignore", "pipe", "pipe"] }).toString("utf8");
}

/** Whether a PHP last-word is there to compare with: LAST_WORD_PHP_SRC, or the sibling checkout. */
export const PHP_READY = ((): boolean => {
  try {
    php([SCRIPT, "--op-schema"]);
    return true;
  } catch (error) {
    if (process.env.LAST_WORD_PHP_SRC !== undefined) throw error; // asked for, and broken: never a quiet skip
    return false;
  }
})();

/** Every case through one PHP process, answered in order. */
export function askPhp(cases: Any[]): Any[] {
  const dir = mkdtempSync(join(tmpdir(), "lw-engine-"));
  try {
    const file = join(dir, "cases.json");
    writeFileSync(file, JSON.stringify(cases));
    return JSON.parse(php([SCRIPT, file])) as Any[];
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}

/** `Agent::jsonSchema()`, less the `portable` input this port does not read. */
export const phpJsonSchema = (): Any => JSON.parse(php([SCRIPT, "--json-schema"]));

export const b64 = (bytes: Uint8Array): string => Buffer.from(bytes).toString("base64");
export const unb64 = (text: string): Uint8Array => new Uint8Array(Buffer.from(text, "base64"));

/** `blocks[0].runs[1].text` as `/blocks/0/runs/1/text`; PHP has no empty object, so `{}` is `[]`. */
const pointer = (path: string): string => (path.startsWith("/") ? path : "/" + path.replace(/\[(\d+)\]/g, "/$1").split(".").join("/"));

export function normal(value: Any): Any {
  if (Array.isArray(value)) return value.map(normal);
  if (value === null || typeof value !== "object") return value;
  const keys = Object.keys(value).filter((k) => value[k] !== undefined);
  return keys.length === 0 ? [] : Object.fromEntries(keys.map((k) => [k, normal(value[k])]));
}

/** The errors a feature owns: the ones with a `code`, or at a path `only` takes. */
export function errorsOf(errors: Any[], only?: RegExp): Any[] {
  return errors
    // A message may name another place in the document, in each engine's own path form.
    .map((e) => ({ ...e, path: pointer(e.path), message: String(e.message).replace(/\b(?:blocks|page|comments|revisions)(?:\[\d+\]|\.[a-zA-Z]+)+/g, pointer) }))
    .filter((e) => e.code !== undefined || (only !== undefined && only.test(e.path)));
}

/**
 * A written document's parts, less what parity.test.ts's ledger already records: the
 * numbering part, styles both engines have always written their own way, `w:history` on a
 * link and the ListParagraph style. Content types are a set: PHP always declares png and jpeg.
 */
export function partsOf(bytes: Uint8Array): Record<string, string> {
  const out: Record<string, string> = {};
  for (const [name, data] of Object.entries(unzipSync(bytes))) {
    if (name === "word/numbering.xml") continue;
    const text = Buffer.from(data).toString("latin1").split(' w:history="1"').join("").split('<w:pStyle w:val="ListParagraph"/>').join("");
    out[name] = name === "word/styles.xml"
        ? [...text.matchAll(/<w:style [^>]*w:styleId="(?:TOC|Comment|Footnote)[^"]*">.*?<\/w:style>/g)].map((m) => m[0]).join("\n")
        :
      name === "[Content_Types].xml"
        ? [...text.matchAll(/<(?:Default|Override) [^>]*>/g)].map((m) => m[0]).filter((t) => !/Extension="(?:png|jpeg)"/.test(t)).sort().join("\n")
        : name.endsWith(".xlsx") ? "workbook" : text;
  }
  return out;
}

/** The same parts from both writers, and the same document from both readers, for each file. */
export function sameFiles(cases: { name: string; doc: Any; options?: Any; read?: Any }[]): void {
  const phpOptions = (o: Any): Any => (o?.template !== undefined ? { ...o, template: b64(o.template) } : o);
  const written = askPhp(cases.map((c) => ({ write: c.doc, ...(c.options ? { options: phpOptions(c.options) } : {}) })));
  const files = cases.map((c, i) => {
    expect(written[i].error, c.name).toBeUndefined();
    const ours = Agent.toBytes(c.doc, c.options);
    const [mine, theirs] = [partsOf(ours), partsOf(unb64(written[i].bytes))];
    expect(Object.keys(mine), c.name).toEqual(Object.keys(theirs));
    // Around the first difference, not the whole part: the parts are one long line.
    for (const name of Object.keys(theirs)) {
      const at = [...mine[name]!].findIndex((ch, n) => ch !== theirs[name]![n]);
      const from = Math.max(0, (at < 0 ? Math.min(mine[name]!.length, theirs[name]!.length) : at) - 80);
      if (mine[name] !== theirs[name]) expect(mine[name]!.slice(from, from + 220), `${c.name}: ${name}`).toBe(theirs[name]!.slice(from, from + 220));
    }
    return ours;
  });
  sameReads(cases.map((c, i) => ({ name: c.name, bytes: files[i]!, options: c.read })));
}

/** The same document, or the same refusal, from both readers. */
export function sameReads(cases: { name: string; bytes: Uint8Array; options?: Any }[]): void {
  const theirs = askPhp(cases.map((c) => ({ read: b64(c.bytes), ...(c.options ? { options: c.options } : {}) })));
  cases.forEach((c, i) => {
    expect(theirs[i].error, c.name).toBeUndefined();
    expect(normal((Agent.read as Any)(c.bytes, c.options)), c.name).toEqual(normal(theirs[i].read));
  });
}

/** The same coded errors, in order, and the same repaired document and notes. */
export function sameVerdicts(cases: { name: string; doc: Any }[], only?: RegExp): void {
  const theirs = askPhp(cases.map((c) => ({ validate: c.doc })));
  cases.forEach((c, i) => {
    expect(theirs[i].error, c.name).toBeUndefined();
    expect(errorsOf(Agent.validate(c.doc), only), `validate: ${c.name}`).toEqual(errorsOf(theirs[i].errors, only));
    const ours = Agent.validateAndRepair(c.doc);
    expect(normal(ours.schema), `repair: ${c.name}`).toEqual(normal(theirs[i].repair.schema));
    expect(ours.ok, `ok: ${c.name}`).toBe(theirs[i].repair.ok);
  });
}
