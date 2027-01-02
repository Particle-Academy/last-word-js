/**
 * Agent — the structured-tool surface for LastWord. Mirrors PHP `Agent`.
 * Universal methods are synchronous; file-touching methods (`write`) are async
 * and Node-only (browsers have no sync FS).
 */

import agentGuide from "./agent-guide.json";
import { SchemaException, UnsupportedFormatException } from "./exceptions";
import { DocxTemplate, type TemplatePartName } from "./writer/docx-template";
import { readFileBounded } from "./reader/file-input";
import { TemplateException } from "./exceptions";
import { fromMarkdown } from "./markdown/from-markdown";
import { toMarkdown } from "./markdown/to-markdown";
import { DocDiff } from "./ops/doc-diff";
import { DocOpSchema } from "./ops/doc-op-schema";
import { DocReducer, type SkippedOp } from "./ops/doc-reducer";
import { isList, valuesOf } from "./ops/php";
import type { DocOp } from "./ops/types";
import { DocReader } from "./reader/doc-reader";
import { DocxReader } from "./reader/docx-reader";
import { Repeats } from "./reader/repeats";
import { Format, detectFormat } from "./reader/format";
import { OdtReader } from "./reader/odt-reader";
import { RtfReader } from "./reader/rtf-reader";
import { Repairer } from "./schema/repairer";
import { Schema } from "./schema/schema";
import { Comments } from "./schema/comments";
import { Revisions } from "./schema/revisions";
import { Shapes } from "./schema/shapes";
import { Styles } from "./schema/styles";
import { columnCount } from "./schema/columns";
import { asText, isPlainObject } from "./util";
import type { Doc, DocStylesInForce, RepairResult, ValidationError, WriteResult } from "./schema/types";
import { readWithinNesting } from "./schema/nesting";
import { Validator } from "./schema/validator";
import { DocxWriter } from "./writer/docx-writer";
import { allRuns, foldCase, mapRuns } from "./schema/run-walk";
import { NamedImages, type ImageOptions } from "./writer/named-images";
import { convert as convertOfficeTemplate, type SourceKind } from "./zip/office-template";
import { archiveLimits, xmlLimits, type ArchiveLimits, type XmlLimits } from "./zip/source-archive";

/** This package's own version, pinned to package.json by `version.test.ts`. */
export const VERSION = "0.21.2";

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Any = any;

function toU8(input: Uint8Array | ArrayBuffer): Uint8Array {
  return input instanceof Uint8Array ? input : new Uint8Array(input);
}

function assertValid(doc: Any, validator: Validator = new Validator()): void {
  const errors = validator.validate(doc);
  if (errors.length > 0) {
    throw new SchemaException(
      "Doc failed schema validation. Call Agent.validateAndRepair() for a recoverable form.",
      errors,
    );
  }
}

/**
 * Write options. `template` is a `.dotx`/`.docx`: bytes anywhere, or a filesystem
 * path through `Agent.write()` (Node only — `toBytes()` is universal and a
 * browser has no filesystem).
 *
 * - `templateParts`: which parts of `template` to take, from `styles` (the default,
 *   with the theme), `headers`, `footers` and `page` (size, margins and gutter): its
 *   letterhead. A `header` or `footer` the document sets replaces the template's of
 *   that kind entirely; `page.size`, `page.orientation` and each margin win one by one.
 *   The template's body text is never taken.
 * - `templateFirstPageOnly`: the letterhead on page 1 only. The header and footer taken
 *   become Word's first-page ones, and later pages show the document's own.
 * - `maxAttributes`, `maxNamespaceLookups`: limits on the XML of `template`, as for `read()`.
 */
export type WriteOptions = {
  template?: Uint8Array | string;
  templateParts?: readonly TemplatePartName[];
  templateFirstPageOnly?: boolean;
  maxAttributes?: number;
  maxNamespaceLookups?: number;
  maxStructureElements?: number;
  maxStyles?: number;
  maxTotalAttributes?: number;
  maxModelElements?: number;
} & ImageOptions;

/** A validator that knows the names of the images the host registered (CC-fancy-0039). */
function validatorFor(images: NamedImages | null): Validator {
  return new Validator(images?.names() ?? []);
}

/**
 * The document the writer is given: validated, its named images (the `images`
 * option) resolved into the data URLs the writer takes, and validated once more,
 * so a band's image bytes count towards its limits whether they came as a name or
 * not. Mirrors PHP `Agent::writable()`.
 */
function writable(doc: Any, options?: ImageOptions): Any {
  const images = NamedImages.fromOptions(options);
  const validator = validatorFor(images);
  assertValid(doc, validator);
  if (images === null) return doc;
  const resolved = images.resolve(doc);
  assertValid(resolved, validator);
  return resolved;
}

/**
 * The `template` option as an opened template, or undefined when absent.
 *
 * An empty value counts as absent, so a host passing through a blank form field
 * gets the built-in look rather than an exception.
 */
function templateFrom(options?: WriteOptions): DocxTemplate | undefined {
  const template = options?.template;

  if (template === undefined || template === null) return undefined;

  if (typeof template === "string") {
    // Only `write()` resolves a path; reaching here with one means `toBytes()`
    // was given a path it cannot read.
    throw new TemplateException(
      "toBytes() needs the template as bytes — it is universal and cannot read a path. " +
        "Read the file yourself, or use write(), which accepts either.",
    );
  }

  if (template.length === 0) return undefined;

  const firstPageOnly = options?.templateFirstPageOnly ?? false;
  if (typeof firstPageOnly !== "boolean") throw new TemplateException("templateFirstPageOnly must be true or false.");
  return DocxTemplate.open(template, options?.templateParts ?? undefined, firstPageOnly, checkedXmlLimits(options));
}

/**
 * A read document without internal links to bookmarks it does not have, and with the rest
 * spelt as their bookmark is. Word files link to Word's hidden bookmarks (`_Toc`, `_Ref`) or
 * to nothing at all, and the .odt, .rtf and .doc readers read no bookmarks: such a link keeps
 * its text and is counted in `unrepresented`, so what is read always validates and writes.
 * Mirrors PHP `Agent::withoutDanglingLinks()`.
 */
function withoutDanglingLinks(doc: Doc): Doc {
  const runs = allRuns(doc);
  if (!runs.some(({ run }) => typeof run.link === "string" && run.link.startsWith("#"))) return doc;
  const names = new Map<string, string>();
  for (const { run, where } of runs) {
    if (where !== "body" || !Schema.isBookmarkName(run.bookmark) || names.has(foldCase(run.bookmark))) continue;
    names.set(foldCase(run.bookmark), run.bookmark);
  }
  const dropped = new Map<string, number>();
  const out = mapRuns(doc, (run, _path, where) => {
    if (typeof run.link !== "string" || !run.link.startsWith("#")) return run;
    const name = names.get(foldCase(run.link.slice(1)));
    if (name !== undefined) return { ...run, link: `#${name}` };
    const at = where === "band" ? "/page" : "/blocks";
    dropped.set(at, (dropped.get(at) ?? 0) + 1);
    const { link: _link, underline, color, ...rest } = run;
    // Said only against the style a link is written in.
    return { ...rest, ...(underline ? { underline } : {}), ...(color !== undefined && color !== "#000000" ? { color } : {}) };
  }) as Doc;
  if (dropped.size > 0) out.unrepresented = [...(out.unrepresented ?? []), ...[...dropped].map(([where, count]) => ({ where, kind: "link", count }))];
  return out;
}

/**
 * Read options. Tracked-change options apply only to .docx. Without the first two the read accepts every tracked
 * change, and says so in `trackedChanges`.
 *
 * - `refuseTrackedChanges`: throw `TrackedChangesRefused` when the file holds any.
 * - `preserveTrackedChanges`: keep them in the model, as `revision` on runs, paragraphs and
 *   list items, so writing the document back keeps them in the file.
 * - `maxRepeatedBytes`: how much of the result may be repeats of what the file holds once (a
 *   header many sections show, a footnote marked twice, a chart drawn twice), in bytes of
 *   compact JSON with image data left out. 20,000,000 by default. The first use of each is
 *   free; a DOCX repeat past the budget is left out and counted in `unrepresented`.
 *   Derived chart text shares it. ODT counts additional row/cell copies and explicit
 *   spaces; legacy DOC counts repeated source bytes and additional record shells.
 *   Those formats refuse the file with ArchiveRefused/maxRepeatedBytes past it.
 * - `maxAttributes`: how many attributes one XML element may have, in an .odt as well. 256
 *   by default; a file with more is refused with `ArchiveRefused`, whose `limit` says so.
 * - `maxNamespaceLookups`: the namespace declarations in scope, added up over the elements and
 *   attributes of a file, an .odt as well. 250,000,000 by default; refused the same way.
 */
export interface ReadOptions extends ArchiveLimits {
  refuseTrackedChanges?: boolean;
  preserveTrackedChanges?: boolean;
  maxRepeatedBytes?: number;
  maxAttributes?: number;
  maxNamespaceLookups?: number;
  maxStructureElements?: number;
  maxStyles?: number;
  maxTotalAttributes?: number;
  maxModelElements?: number;
}

/** The options checked: a string or number where a boolean goes must not quietly read as one or the other. */
function readOptions(options: ReadOptions = {}): ReadOptions {
  const { refuseTrackedChanges = false, preserveTrackedChanges = false, maxRepeatedBytes = Repeats.DEFAULT_MAX_BYTES } = options;
  if (typeof refuseTrackedChanges !== "boolean") throw new TypeError("The read option refuseTrackedChanges must be a boolean.");
  if (typeof preserveTrackedChanges !== "boolean") throw new TypeError("The read option preserveTrackedChanges must be a boolean.");
  if (refuseTrackedChanges && preserveTrackedChanges) {
    throw new TypeError("The read options refuseTrackedChanges and preserveTrackedChanges cannot both be true: one refuses revisions, the other keeps them.");
  }
  if (!Number.isInteger(maxRepeatedBytes) || maxRepeatedBytes <= 0) throw new TypeError("The read option maxRepeatedBytes must be a whole number above 0.");
  const limits = archiveLimits(options);
  for (const [name, value] of Object.entries(limits)) {
    if (!Number.isSafeInteger(value) || value < 1) throw new TypeError(`The option ${name} must be a whole number, 1 or more.`);
  }
  return { refuseTrackedChanges, preserveTrackedChanges, maxRepeatedBytes, ...limits };
}

/** The options that limit the XML of a package, checked. */
function checkedXmlLimits(options?: XmlLimits): XmlLimits {
  const limits = xmlLimits(options);
  for (const [name, value] of Object.entries(limits)) {
    if (!Number.isSafeInteger(value) || value < 1) throw new TypeError(`The option ${name} must be a whole number, 1 or more.`);
  }
  return limits;
}

/** The document a supported file holds, read by the reader its content calls for. */
function readAny(bytes: Uint8Array, options: ReadOptions): Doc {
  const format = detectFormat(bytes);
  switch (format) {
    case Format.DOCX:
      return new DocxReader(options).read(bytes);
    case Format.ODT:
      return new OdtReader(options, options.maxRepeatedBytes).read(bytes);
    case Format.RTF:
      return new RtfReader().read(bytes);
    case Format.DOC:
      // A compound file: DocReader reads a Word document and names anything
      // else (.xls, .ppt, .msg) itself, because only the container knows.
      return new DocReader(options.maxRepeatedBytes).read(bytes);
    case Format.UNKNOWN:
      throw new UnsupportedFormatException(
        Format.UNKNOWN,
        "Agent.read() could not recognise these bytes as a document. It reads .docx, .doc (Word 97-2003), .odt and .rtf.",
      );
    default:
      throw new UnsupportedFormatException(
        format,
        `This is a .${format} file, not a word-processing document. Agent.read() reads .docx, .doc (Word 97-2003), .odt and .rtf.`,
      );
  }
}

export const Agent = {
  /**
   * Validate a doc without writing. Empty array = valid.
   *
   * Options: `images` and `imageLimits`, as `toBytes()` takes them, so an
   * `image:<name>` src is checked against the images the host registered. A name
   * that is not registered -- or any name, with none registered -- is an error with
   * `code: "image_unknown"`. A refused image throws `ImageRefused`.
   */
  validate(doc: Any, options?: ImageOptions): ValidationError[] {
    return validatorFor(NamedImages.fromOptions(options)).validate(doc);
  },

  /**
   * Validate + apply heuristic repairs (coerce strings to runs, clamp heading
   * levels, drop unknown block types with the error retained, default missing
   * blocks to []). Returns `{ ok, schema, errors }` where `ok` is true when
   * the repaired doc validates clean; `errors` retains anything the repair
   * dropped plus any remaining validation errors.
   */
  validateAndRepair(doc: Any, options?: ImageOptions): RepairResult {
    // Named images stay named in `schema`: repair never drops one, so an unknown
    // name leaves the result `ok: false` with an `image_unknown` error to correct.
    const validator = validatorFor(NamedImages.fromOptions(options));
    const errors = validator.validate(doc);
    if (errors.length === 0) {
      return { ok: true, schema: doc, errors: [] };
    }
    const repairer = new Repairer();
    const repaired = repairer.repair(doc) as Doc;
    const remaining = validator.validate(repaired);

    return {
      ok: remaining.length === 0,
      schema: repaired,
      errors: [...repairer.notes, ...remaining],
    };
  },

  /**
   * DOCX bytes for a doc (no temp file). Universal. Throws SchemaException if invalid.
   *
   * `options.template` is a `.dotx`/`.docx` whose `word/styles.xml` and
   * `word/theme/theme1.xml` the document renders onto, so it comes out in a house
   * look rather than the built-in one (last-word#3).
   *
   * Binds BY STYLE NAME, with nothing to configure: the document model already
   * uses Word's own style ids, so a template defining `Normal`, `Heading1..n`,
   * `Quote` and `Hyperlink` binds on its own. Definitions the template lacks are
   * supplied from the built-in set, because a `w:pStyle` naming an undefined
   * style renders UNSTYLED in Word rather than erroring.
   *
   * NOT taken from the template unless `options.templateParts` names them: `w:sectPr`
   * (page size, margins, headers, footers). Never taken: `word/numbering.xml` (this document's lists reference numbering ids
   * defined here) and `word/settings.xml`. So list markers stay
   * ours; the typography, colours and theme are the template's.
   *
   * An unusable template throws `TemplateException` rather than falling back — a
   * document that silently comes out in the wrong style is the failure this
   * option exists to end, and it lets a host validate a customer-supplied
   * template at upload rather than at render.
   *
   * Bytes rather than a path, because this entry point is universal and a browser
   * has no filesystem. `write()` accepts either.
   *
   * `options.images` (CC-fancy-0039): images the HOST registers by name,
   * `{logo: <PNG/JPEG bytes or data URL>, seal: {data, widthPx?, heightPx?, alt?}}`,
   * which the document places as `{"type": "image", "src": "image:logo"}` -- in the
   * body, a footnote, or a header or footer that holds `blocks`, so a letterhead
   * carries the logo. Resolved at write time to exactly what the same image as a
   * data URL writes. A block's own `widthPx` / `heightPx` / `alt` win over the
   * registered ones (either size set on the block drops both registered sizes). An
   * unregistered name throws `SchemaException` with `code: "image_unknown"`; a
   * refused image throws `ImageRefused`. Pass the same option to `guide()` and
   * `jsonSchema()` so the model knows the names.
   *
   * `options.imageLimits`: `maxBytes` (default 5 MiB), `maxWidthPx` and `maxHeightPx`
   * (4096 each) and `maxImages` (32), positive integers, checked as each image is
   * registered. Mirrors PHP.
   */
  toBytes(doc: Any, options?: WriteOptions): Uint8Array {
    const resolved = writable(doc, options);
    return new DocxWriter(templateFrom(options)).toBytes(resolved);
  },

  /**
   * Write a doc to disk as a .docx file (Node only). Throws SchemaException if
   * invalid. Same options as {@link toBytes}, except `template` may also be a
   * filesystem path.
   */
  async write(doc: Any, path: string, options?: WriteOptions): Promise<WriteResult> {
    const writeDoc = writable(doc, options);
    const fs = await import("node:fs");

    let resolved = options;
    if (typeof options?.template === "string") {
      try {
        resolved = { ...options, template: await readFileBounded(options.template) };
      } catch (cause) {
        throw new TemplateException("The template file could not be read within the archive limits.", cause);
      }
    }

    const bytes = new DocxWriter(templateFrom(resolved)).toBytes(writeDoc);
    fs.writeFileSync(path, bytes);
    return { path, bytes: bytes.length, blocks: doc?.blocks?.length ?? 0 };
  },

  /**
   * Read a document back into the Doc model. Universal. The format is decided
   * from the CONTENT: .docx, legacy .doc (Word 97-2003), .odt and .rtf all
   * return the same shape. Mirrors PHP `Agent::read()`.
   *
   * Throws `UnsupportedFormatException` for bytes that are none of those,
   * naming what they are when that is knowable (`xls`, `pptx`, …), and a plain
   * `Error` for a file in a supported format that is damaged.
   *
   * A .docx's tracked changes are accepted, and the result says so in `trackedChanges`:
   * writing it back erases them. See `ReadOptions` to refuse such a file, or to keep them.
   */
  read(input: Uint8Array | ArrayBuffer, options?: ReadOptions): Doc {
    return withoutDanglingLinks(readWithinNesting(readAny(toU8(input), readOptions(options))));
  },

  /**
   * Turn a Word `.dotx` / LibreOffice `.ott` template into its `.docx` / `.odt`
   * twin, or back. `to` is `document`, `template`, or null/omitted to flip.
   * Mirrors PHP `Agent::convertTemplate()`.
   *
   * Only the declaration moves: the main part's content type in
   * `[Content_Types].xml`, or the ODF `mimetype` entry together with the
   * manifest's root media-type (ODF 1.3 requires them to agree). Every other
   * member is copied as its original zip record, byte for byte.
   *
   * Macro-enabled packages (.dotm, .docm) are refused, never converted. Throws
   * `OfficeTemplateRefused`, `ArchiveRefused`, or `UnsupportedFormatException`
   * for anything that is not a Word or ODF text package. `options`: see `ReadOptions`.
   */
  convertTemplate(input: Uint8Array | ArrayBuffer, to: SourceKind | null = null, options?: XmlLimits): Uint8Array {
    const bytes = toU8(input);
    const format = detectFormat(bytes);
    if (format !== Format.DOCX && format !== Format.ODT) {
      throw new UnsupportedFormatException(
        format,
        "Agent.convertTemplate() converts Word (.dotx/.docx) and OpenDocument text (.ott/.odt) packages"
          + (format === Format.UNKNOWN ? "; these bytes are neither." : `; this is a .${format} file.`),
      );
    }
    return convertOfficeTemplate(bytes, to, checkedXmlLimits(options));
  },

  /** Alias for {@see read}. */
  fromBytes(input: Uint8Array | ArrayBuffer, options?: ReadOptions): Doc {
    return this.read(input, options);
  },

  /** Doc → GFM markdown (the Editor bridge). */
  toMarkdown(doc: Any): string {
    return toMarkdown(doc);
  },

  /** GFM markdown → Doc (the Editor bridge). */
  fromMarkdown(markdown: string): Doc {
    return fromMarkdown(markdown);
  },

  /**
   * Every size and spacing a document is written with, by kind of text: its own `styles` over
   * the defaults, and without a document the defaults.
   *
   * In points; `lineHeight` is a multiple. The answer has the shape of `styles`, so an app can
   * show it, change a value and set it on the document; set unchanged, it changes nothing. The
   * size of body text is the document's `defaultSize`.
   */
  styles(doc: Any = {}): DocStylesInForce {
    return Styles.effective(doc);
  },

  /** Plain-text summary of a doc: title, block counts by type, word count. */
  describe(doc: Any): string {
    const title = asText(doc?.title ?? "Untitled");
    const blocks: Any[] = Array.isArray(doc?.blocks) ? doc.blocks : [];
    // Count blocks and words on the same accepted view; pending changes keep
    // their own line below.
    const shown = Revisions.present(doc) ? Revisions.accepted(blocks) : blocks;

    const lines = [`Doc: ${title}`];
    // A document whose page setup changes partway, as fine-print's describe() says it.
    const stretches = Schema.stretches({ ...doc, blocks });
    if (stretches.length > 1) {
      const shapes = stretches.map((s) => ((s.doc.page as Any)?.orientation === "landscape" ? "landscape" : "portrait"));
      lines.push(`Stretches: ${stretches.length} (${shapes.join(", ")})`);
    }
    const columns = stretches.map((s) => columnCount((s.doc.page as Any)?.columns));
    const columnBreaks = shown.filter((b) => b?.type === "columnBreak").length;
    const continuous = blocks.filter((b) => b?.type === "pageBreak" && b.page?.start === "continuous").length;
    if (columns.some((n) => n > 1) || columnBreaks > 0 || continuous > 0) {
      lines.push(`Columns: ${columns.join(", ")} (by stretch); column breaks: ${columnBreaks}; continuous breaks: ${continuous}`);
    }
    const styled = Styles.describe(doc);
    if (styled !== null) lines.push(styled);
    lines.push(`Blocks: ${shown.length}`);
    if (shown.length > 0) lines.push(`Kinds: ${kindCounts(shown)}`);
    lines.push(`Words: ${countWords({ ...doc, blocks: shown })}`);

    // Not blocks, and what an agent editing the document must not break.
    const runs = allRuns({ ...doc, blocks });
    const bookmarks = runs.filter(({ run, where }) => where === "body" && typeof run.bookmark === "string").map(({ run }) => run.bookmark as string);
    const links = runs.filter(({ run }) => typeof run.link === "string" && run.link.startsWith("#")).length;
    const fields = runs.filter(({ run }) => typeof run.field === "string").length;
    if (bookmarks.length > 0 || links > 0 || fields > 0) {
      const shown = bookmarks.slice(0, 10).join(", ") + (bookmarks.length > 10 ? ", ..." : "");
      lines.push(`Bookmarks: ${bookmarks.length}${bookmarks.length > 0 ? ` (${shown})` : ""}; internal links: ${links}; fields: ${fields}`);
    }

    // A header or footer that holds blocks -- a letterhead's logo and address.
    for (const kind of Schema.PAGE_BANDS) {
      const inside = (doc?.page as Any)?.[kind]?.blocks;
      if (Array.isArray(inside)) lines.push(`Page ${kind}: ${inside.length} blocks${inside.length > 0 ? ` (${kindCounts(inside)})` : ""}`);
    }

    const shapes = Shapes.describe(blocks);
    if (shapes !== null) lines.push(shapes);
    const comments = Comments.describe(doc);
    if (comments !== null) lines.push(comments);
    const revisions = Revisions.describe({ ...doc, blocks });
    if (revisions !== null) lines.push(revisions);

    // What read() found and could not represent, in PHP's words. Section settings get their
    // own line: writing onto the original as a template carries only its last section.
    const notes: string[] = [];
    let sectionNotes = 0;
    for (const note of Array.isArray(doc?.unrepresented) ? doc.unrepresented : []) {
      if (typeof note?.where !== "string" || typeof note.kind !== "string" || !Number.isInteger(note.count)) continue;
      if (note.kind === "layout-not-preserved") sectionNotes += note.count;
      else notes.push(`${note.where}: ${note.count} ${note.kind}`);
    }
    if (notes.length > 0) lines.push(`Not represented (kept only by writing onto the original as a template): ${notes.join(", ")}`);
    if (sectionNotes > 0) {
      lines.push(
        `Layout not preserved: ${sectionNotes} section setting${sectionNotes === 1 ? "" : "s"} dropped (odd or even starts, what a continuous break changes besides columns, columns or column breaks the model cannot hold, page-number restarts, unknown paper)`,
      );
    }

    return lines.join("\n");
  },

  /**
   * JSON Schema export for LLM tool-use registration.
   *
   * Options: `images` and `imageLimits`, as `toBytes()` takes them. With images
   * registered, the image block's `src` names them (its pattern takes exactly those
   * names besides a data URL, and its description lists them, as PHP's does);
   * without, the schema is exactly what it was before the option existed.
   */
  jsonSchema(options?: ImageOptions): Record<string, unknown> {
    const schema = Schema.jsonSchema();
    const images = NamedImages.fromOptions(options);
    if (images === null) return schema;
    const image = ((schema as Any).$defs.block.oneOf as Any[]).find((block) => block.properties.type.const === "image");
    Object.assign(image.properties.src, { pattern: images.srcPattern(), description: images.srcDescription() });
    return schema;
  },

  /**
   * The ops that turn document `a` into document `b`. Mirrors PHP `Agent::diff`,
   * and gives the same ops in the same order for the same inputs.
   *
   * - `reduce(a, diff(a, b))` equals `b` (key order aside). The ops are verified
   *   by replaying them; ops that do not reproduce `b` become one `doc.replace`.
   * - Documents that write the same file diff to `[]`, so
   *   `diff(d, read(toBytes(d)))` is `[]`: a save without a change records
   *   nothing, even where the reader normalises (merged runs, a header row's
   *   bold, a dropped empty paragraph).
   * - Rewording one paragraph is one `blocks.replace` at its own path, even
   *   inside a table cell, a quote or a list; moving one is one `blocks.move`.
   *
   * Store `diff(newer, older)` to keep a version as the ops that restore it.
   * Both documents must be valid: the "same file" check writes them.
   */
  diff(a: Any, b: Any): DocOp[] {
    return DocDiff.diff(a, b);
  },

  /**
   * Apply one op, or a list of them, to a document; returns a new document and
   * never modifies the input. An op whose path or index does not resolve is
   * skipped.
   */
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  reduce(doc: Any, opOrOps: DocOp | readonly DocOp[]): Record<string, any> {
    // PHP's `$opOrOps === [] || array_is_list($opOrOps)`: an array, or an
    // object keyed exactly "0".."n-1", which is how PHP sees `{}` too.
    return DocReducer.applyAll(doc, isList(opOrOps) ? valuesOf(opOrOps) : [opOrOps]);
  },

  /**
   * `reduce()`, plus each op it skipped and why: `{document, skipped}`, where
   * each entry of `skipped` is `{index, op, code, reason}`: the op's position
   * in the list (0 for a single op), its name (null when it is not a string),
   * a stable code and a message. `document` is exactly what `reduce()`
   * returns: the report comes from the same decision that skips the op. The
   * codes (`DocReducer.SKIP_CODES`) and messages are PHP
   * `Agent::reduceWithReport`'s.
   */
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  reduceWithReport(doc: Any, opOrOps: DocOp | readonly DocOp[]): { document: Record<string, any>; skipped: SkippedOp[] } {
    return DocReducer.applyAllWithReport(doc, isList(opOrOps) ? valuesOf(opOrOps) : [opOrOps]);
  },

  /** JSON Schema for one document op. */
  opSchema(): Record<string, unknown> {
    return DocOpSchema.jsonSchema();
  },

  /**
   * Whether two documents write the same file: runs the reader merges, a
   * header row's bold and an empty paragraph the writer drops do not make them
   * different.
   */
  equivalent(a: Any, b: Any): boolean {
    return DocDiff.equivalent(a, b);
  },

  /**
   * The agent guide: what makes this kind of file professional, and the schema
   * idioms that produce it. Give it to a model with the schema; it works with any
   * agent loop. Byte-identical to the PHP package's agent-guide/professional-documents.md.
   */
  guide(options?: ImageOptions): string {
    // With images registered (the `images` option, as `toBytes()` takes it), a
    // section listing their names, types, sizes and alt text is appended -- the
    // same text PHP appends -- so the model places them rather than inventing
    // images. Without, the guide is the shared bytes alone.
    const images = NamedImages.fromOptions(options);
    const guide = (agentGuide as { guide: string }).guide;
    return images === null ? guide : guide + images.guideSection();
  },

  version(): string {
    return VERSION;
  },
};

/** {@link Agent.convertTemplate} as a plain function. */
export function convertTemplate(input: Uint8Array | ArrayBuffer, to: SourceKind | null = null, options?: XmlLimits): Uint8Array {
  return Agent.convertTemplate(input, to, options);
}

/** Block types by first appearance: "2 paragraph, 1 table". */
function kindCounts(blocks: Any[]): string {
  const counts = new Map<string, number>();
  for (const block of blocks) {
    const type = asText(block?.type ?? "unknown");
    counts.set(type, (counts.get(type) ?? 0) + 1);
  }
  return [...counts].map(([type, n]) => `${n} ${type}`).join(", ");
}

/** Words a reader of the document sees: the title, every run, and code. Mirrors PHP `countWords()`. */
function countWords(doc: Any): number {
  const text: string[] = typeof doc?.title === "string" ? [doc.title] : [];
  const list = (value: Any): Any[] => (Array.isArray(value) ? value : []);
  const runs = (value: Any): void => {
    for (const run of list(value)) if (typeof run?.text === "string") text.push(run.text);
  };
  const items = (value: Any): void => {
    for (const item of list(value)) {
      runs(item?.runs);
      items(item?.children);
    }
  };
  const visit = (value: Any): void => {
    for (const block of list(value)) {
      if (!isPlainObject(block)) continue;
      runs(block.runs);
      if (typeof block.text === "string") text.push(block.text);
      visit(block.blocks);
      items(block.items);
      for (const row of list(block.rows)) for (const cell of list(row?.cells)) visit(cell?.blocks);
    }
  };
  visit(doc?.blocks);
  return text.join(" ").split(/\s+/).filter(Boolean).length;
}
