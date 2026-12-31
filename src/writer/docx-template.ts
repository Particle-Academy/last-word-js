import { decodeExactly, decodePart, partIsRefused } from "../reader/part-xml";
import { parseDom } from "../reader/odt/xml-dom";
import { isWellFormed } from "../reader/well-formed";
import { ArchiveRefused, TemplateException } from "../exceptions";
import { SourceArchive, type ArchiveLimits } from "../zip/source-archive";
import { SECTION_KINDS, TemplateSection } from "./template-section";

/** What `templateParts` may name. `styles` brings the theme with it. */
export type TemplatePartName = "styles" | "headers" | "footers" | "page";
export const TEMPLATE_PARTS: readonly TemplatePartName[] = ["styles", "headers", "footers", "page"];
/** The parts taken when none are named: the look alone. */
const DEFAULT_PARTS: readonly TemplatePartName[] = ["styles"];

/**
 * A `.dotx` / `.docx` opened for the parts that carry its LOOK.
 *
 * The Node twin of PHP's `LastWord\Writer\DocxTemplate` (last-word#3). Every
 * document came out in the built-in look, so an automation producing a
 * structurally correct `.docx` still needed a human to re-apply the house style.
 *
 * ## What is taken, and why only this
 *
 * A house template's look lives almost entirely in two parts:
 *
 *   - `word/styles.xml`        the definitions — fonts, sizes, colours, spacing,
 *                              and `w:docDefaults` for everything unstyled
 *   - `word/theme/theme1.xml`  the colour and font scheme those definitions
 *                              reference by name (`majorHAnsi`, `accent1`, …)
 *
 * Taking the styles WITHOUT the theme is the trap worth naming: a style saying
 * "the major heading font, accent 1" resolves against whatever theme ships in
 * the package, so the document would come out in the template's *structure* and
 * the default's *colours* — a wrong answer that looks deliberate.
 *
 * ## What is deliberately NOT taken
 *
 *   - **`word/numbering.xml`.** `document.xml` references `w:numId`s this
 *     package's numbering part defines; a template's would repoint every list.
 *   - **`w:sectPr`** — page size, margins, headers and footers — unless asked for with
 *     `templateParts`: see `TemplateSection`.
 *   - **`word/settings.xml`** — mostly `w:rsid` revision junk, which would make
 *     output depend on a template's editing history.
 *
 * The styles part is passed through as bytes. Word's own serialisation is
 * already correct, and re-emitting it from a parser would be a chance to be
 * wrong for no gain. The only thing read out of it is WHICH style ids it
 * defines, so the writer can supply its own for the ones the template lacks.
 *
 * Universal: it uses this package's own inflate, so it works in a browser.
 */
export class DocxTemplate {
  private constructor(
    private readonly stylesXml: string | null,
    private readonly themeXml: string | null,
    private readonly ids: ReadonlySet<string>,
    private readonly letterhead: TemplateSection | null = null,
  ) {}

  /**
   * Open a template from raw bytes.
   *
   * Refuses rather than degrading. Falling back to the built-in look reproduces
   * the exact complaint this feature answers — a document that silently comes
   * out in the wrong style, with nothing said.
   *
   * `parts` is a subset of `TEMPLATE_PARTS`: `styles` (with the theme), `headers`,
   * `footers` and `page`, the last three being the template's SECTION, its letterhead.
   * The template's body is never taken. `firstPageOnly` carries its header and footer as
   * the FIRST page's only. Both checked here: a typo such as `header` would otherwise
   * quietly produce a document without the letterhead.
   */
  static open(bytes: Uint8Array, wanted: unknown = DEFAULT_PARTS, firstPageOnly = false, limits: ArchiveLimits = {}): DocxTemplate {
    const parts = partNames(wanted);
    try {
      return DocxTemplate.from(SourceArchive.open(bytes, limits), parts, firstPageOnly);
    } catch (cause) {
      if (cause instanceof TemplateException) throw cause;
      if (cause instanceof ArchiveRefused && cause.limit !== null) {
        throw new TemplateException(`The template is over the limit ${cause.limit}: it is ${cause.max}, and this file needs at least ${cause.actual}.`, cause);
      }
      throw new TemplateException(
        "The template is not a readable .dotx/.docx package (it did not open as a zip).",
        cause,
      );
    }
  }

  private static from(zip: SourceArchive, parts: ReturnType<typeof partNames>, firstPageOnly: boolean): DocxTemplate {
    const kinds = SECTION_KINDS.filter((kind) => parts.has(`${kind}s`));
    const section = kinds.length > 0 || parts.has("page") ? TemplateSection.from(zip, kinds, parts.has("page"), firstPageOnly) : null;
    if (!parts.has("styles")) return new DocxTemplate(null, null, new Set(), section);

    const styles = zip.read("word/styles.xml");
    if (styles === null || styles.length === 0) {
      throw new TemplateException(
        "The template has no word/styles.xml, so it defines no styles to bind to.",
      );
    }

    const stylesXml = decodePart(styles);
    const theme = zip.read("word/theme/theme1.xml");
    const themeXml = theme === null || theme.length === 0 ? null : decodePart(theme);

    // These parts are copied into the output unchanged, so they get the refusal a
    // read part gets: a Word package never legitimately carries a DOCTYPE.
    for (const [what, xml] of [["styles", styles], ["theme", theme]] as const) {
      if (xml !== null && xml.length > 0 && partIsRefused(xml)) {
        throw new TemplateException(`The template's ${what} part declares a DOCTYPE, which is refused.`);
      }
      if (xml !== null && xml.length > 0 && !isCarriable(xml)) {
        throw new TemplateException(`The template's ${what} part is not well-formed XML.`);
      }
    }

    return new DocxTemplate(
      stylesXml,
      themeXml,
      idsIn(stylesXml),
      section,
    );
  }

  /** Whether the template's styles (and theme) were taken. */
  hasStyles(): boolean {
    return this.stylesXml !== null;
  }

  /** The template's section (letterhead), or null when no section part was asked for. */
  section(): TemplateSection | null {
    return this.letterhead;
  }

  /** The template's `word/theme/theme1.xml`, or null when it ships none. */
  theme(): string | null {
    return this.themeXml;
  }

  hasTheme(): boolean {
    return this.themeXml !== null;
  }

  /** Whether the template defines a paragraph/character style with this id. */
  defines(styleId: string): boolean {
    return this.ids.has(styleId);
  }

  /**
   * The template's styles with `styleXml` inserted before `</w:styles>`.
   *
   * A string splice rather than a parse-and-reserialise: re-emitting a template
   * through a DOM reorders attributes and rewrites namespace prefixes, and the
   * result still has to be a part Word accepts — so the fewer bytes of someone
   * else's file we touch, the better.
   */
  stylesWith(styleXml: string): string {
    const styles = this.stylesXml ?? "";
    if (styleXml === "") return styles;

    const close = styles.lastIndexOf("</w:styles>");
    if (close === -1) {
      throw new TemplateException(
        "The template's word/styles.xml has no closing </w:styles> element.",
      );
    }

    return styles.slice(0, close) + styleXml + styles.slice(close);
  }
}

/** Whether a part can be copied into the output: one that is not well-formed makes the whole document unreadable. */
function isCarriable(bytes: Uint8Array): boolean {
  const xml = decodeExactly(bytes);
  if (xml === null || !isWellFormed(xml)) return false;
  try {
    return parseDom(xml) !== null;
  } catch {
    return false;
  }
}

function partNames(wanted: unknown): Set<string> {
  if (!Array.isArray(wanted) || wanted.length === 0) {
    throw new TemplateException(`templateParts must be a non-empty list of: ${TEMPLATE_PARTS.join(", ")}.`);
  }
  if (!wanted.every((part) => (TEMPLATE_PARTS as readonly unknown[]).includes(part))) {
    throw new TemplateException(`templateParts may name only: ${TEMPLATE_PARTS.join(", ")}.`);
  }
  return new Set(wanted as string[]);
}

/**
 * `w:styleId` values declared in the part.
 *
 * A regex on purpose: the question is only "is this id already taken", the input
 * is a part Word wrote, and a wrong answer costs a duplicate definition rather
 * than a wrong document. Mirrors the PHP engine exactly.
 */
function idsIn(stylesXml: string): Set<string> {
  const ids = new Set<string>();
  const pattern = /<w:style\b[^<>]*\sw:styleId="([^"]*)"/g;

  for (const match of stylesXml.matchAll(pattern)) {
    ids.add(decodeEntities(match[1]!));
  }

  return ids;
}

function decodeEntities(value: string): string {
  return value
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&");
}
