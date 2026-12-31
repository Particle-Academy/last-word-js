import type { ValidationError } from "./schema/types";

/** Archive refusal without document names or content in the message. */
export class ArchiveRefused extends Error {
  /**
   * A refusal that names the limit it is over (`maxAttributes`, `maxNamespaceLookups`) has it in `limit`, its value
   * in `max` and what the file needs in `actual`; they are null for every other one.
   */
  constructor(
    public readonly reason: string,
    public readonly limit: string | null = null,
    public readonly max: number | null = null,
    public readonly actual: number | null = null,
    detail: string | null = null,
  ) {
    const why = detail ?? (limit !== null && max !== null && actual !== null
      ? `${limit} is ${max.toLocaleString("en-US")}; this file needs at least ${actual.toLocaleString("en-US")}` : null);
    super(`Source archive refused: ${reason}${why === null ? "" : ` (${why})`}`);
    this.name = "ArchiveRefused";
    Object.setPrototypeOf(this, ArchiveRefused.prototype);
  }
}

const TEMPLATE_MESSAGES: Record<string, string> = {
  macro_enabled: "Macro-enabled templates (.dotm) are refused: re-save it as a .dotx in Word.",
  family_mismatch: "This package declares a template of a different kind than its contents.",
  already_template: "This package is already a template.",
  already_document: "This package is already a document.",
  not_convertible: "This package has no single content-type declaration that can be rewritten.",
  odf_mimetype: "An OpenDocument package must store its mimetype entry first and uncompressed.",
  bad_target: 'The conversion target must be "document" or "template".',
  refused_declaration: "This package's content types declare a DOCTYPE, nest too deeply, or cannot be read, so what it declares cannot be checked.",
};

/**
 * An Office or LibreOffice template package refused, with a constant `reason`.
 * Mirrors PHP `OfficeTemplateRefused`:
 *
 * - `macro_enabled`   a .dotm (or a template carrying a VBA project). Never read
 *                     and never converted.
 * - `family_mismatch` it declares a template of another family, or its parts
 *                     are not the family it declares.
 * - `already_template` / `already_document`  conversion asked for what it is.
 * - `not_convertible` there is no single declaration that can be rewritten.
 * - `odf_mimetype`    an ODF package whose `mimetype` is not first and stored.
 * - `bad_target`      the conversion target is not `document` or `template`.
 * - `refused_declaration`  its `[Content_Types].xml` declares a DOCTYPE or cannot be
 *                     read, so what it declares cannot be checked.
 *
 * Branch on `reason`; the message is for people.
 */
export class OfficeTemplateRefused extends Error {
  constructor(public readonly reason: string) {
    super(`Template refused (${reason}): ${TEMPLATE_MESSAGES[reason] ?? reason}`);
    this.name = "OfficeTemplateRefused";
    Object.setPrototypeOf(this, OfficeTemplateRefused.prototype);
  }
}

/** Thrown by Agent.write/toBytes when the schema is invalid. Mirrors PHP `SchemaException`. */
export class SchemaException extends Error {
  readonly errors: ValidationError[];

  constructor(message: string, errors: ValidationError[]) {
    super(message);
    this.name = "SchemaException";
    this.errors = errors;
    Object.setPrototypeOf(this, SchemaException.prototype);
  }
}

/**
 * The bytes are a document we recognise and cannot read. Mirrors PHP
 * `UnsupportedFormatException`.
 *
 * Deliberately distinct from the plain `Error` a damaged file raises, because
 * the two need different things said to a person: "this file is damaged" and
 * "this is a format we do not read, save it as .docx" lead to different actions.
 *
 * `format` carries the detected format so a host can branch without parsing the
 * message: `doc`, `xls`, `ppt`, `msg`, `cfb`, `xlsx`, `pptx`, `ods`, `odp`,
 * `unknown`.
 */
export class UnsupportedFormatException extends Error {
  readonly format: string;

  constructor(format: string, message: string) {
    super(message);
    this.name = "UnsupportedFormatException";
    this.format = format;
    Object.setPrototypeOf(this, UnsupportedFormatException.prototype);
  }
}

/**
 * A `template` passed to `Agent.toBytes()` / `Agent.write()` cannot be used —
 * not a zip, or no `word/styles.xml`. Mirrors PHP `TemplateException`.
 *
 * It REFUSES rather than falling back to the built-in look, which is the point
 * of last-word#3: a document that silently comes out in the default style is
 * exactly the failure the template option exists to end, and a host that asked
 * for a house template would rather hear why than ship the wrong file. It also
 * lets a host validate a customer-supplied template at upload time by trying to
 * open it.
 */
export class TemplateException extends Error {
  /** The underlying failure, when one caused this (e.g. a zip that would not inflate). */
  readonly reason?: unknown;

  constructor(message: string, reason?: unknown) {
    super(message);
    this.name = "TemplateException";
    this.reason = reason;
    Object.setPrototypeOf(this, TemplateException.prototype);
  }
}

/**
 * A .docx read with `refuseTrackedChanges` holds revision markup. Reading would accept it, and
 * writing the result back would erase the pending changes. Branch on `reason` (always
 * `tracked_changes_present`) and the counts; the message never holds document text. Mirrors
 * PHP `TrackedChangesRefused`.
 */
export class TrackedChangesRefused extends Error {
  readonly reason = "tracked_changes_present";
  readonly insertions: number;
  readonly deletions: number;
  readonly moves: number;
  readonly formatChanges: number;

  constructor(counts: { insertions: number; deletions: number; moves: number; formatChanges: number }) {
    const say = (n: number, what: string): string => `${n} ${what}${n === 1 ? "" : "s"}`;
    super(
      `Document has tracked changes (${say(counts.insertions, "insertion")}, ${say(counts.deletions, "deletion")}, ${say(counts.moves, "move")}, ${say(counts.formatChanges, "formatting change")}); ` +
        "refused because refuseTrackedChanges is set. Reading would accept them and writing the result back would erase them.",
    );
    this.name = "TrackedChangesRefused";
    this.insertions = counts.insertions;
    this.deletions = counts.deletions;
    this.moves = counts.moves;
    this.formatChanges = counts.formatChanges;
    Object.setPrototypeOf(this, TrackedChangesRefused.prototype);
  }
}

/**
 * A named image the HOST registered (the `images` / `imageLimits` write options,
 * CC-fancy-0039) was refused. Branch on `reason`, a stable code; the message is
 * for people. Mirrors PHP `ImageRefused`, with the same codes in the same order
 * of checking:
 *
 * - `image_option_invalid`        `images` is not an object of name => image, or an
 *                                 image object carries a bad `widthPx`, `heightPx`
 *                                 or `alt`, or a key it does not take
 * - `image_name_invalid`          a name is not a letter followed by up to 63
 *                                 letters, digits, `-` or `_`
 * - `image_data_invalid`          no bytes: not bytes, a string or `{data}`, bad
 *                                 base64, or empty
 * - `image_type_unsupported`      not PNG or JPEG, the bytes are not the type the
 *                                 data URL declares, or a string that is no data URL
 * - `image_too_large`             over `imageLimits.maxBytes`
 * - `image_dimensions_unreadable` the pixel size cannot be read from the bytes
 * - `image_dimensions_too_large`  wider than `maxWidthPx` or taller than `maxHeightPx`
 * - `image_count_exceeded`        more than `maxImages`
 * - `image_limits_invalid`        `imageLimits` is not an object of positive
 *                                 integers under the four known keys
 */
export class ImageRefused extends Error {
  constructor(
    public readonly reason: string,
    message: string,
    public readonly image: string | null = null,
  ) {
    super(`Image refused (${reason}): ${message}`);
    this.name = "ImageRefused";
    Object.setPrototypeOf(this, ImageRefused.prototype);
  }
}
