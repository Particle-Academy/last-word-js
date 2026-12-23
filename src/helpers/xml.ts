const range = (from: number, to: number): string => `${String.fromCharCode(from)}-${String.fromCharCode(to)}`;
/** What XML 1.0 cannot hold in any form, a character reference included: one makes the whole part unreadable. */
const FORBIDDEN = new RegExp(`[${range(0x00, 0x08)}${range(0x0b, 0x0c)}${range(0x0e, 0x1f)}${range(0xfffe, 0xffff)}]`, "g");

/**
 * XML escaping for the writer, with the escapes of PHP `Helpers\Xml`:
 *  - text(): ENT_XML1 | ENT_COMPAT  — escapes & < > " (NOT apostrophe)
 *  - attr(): ENT_XML1 | ENT_QUOTES  — escapes & < > " '
 *  - declaration(): trailing newline included (matches PHP byte output)
 * Characters XML 1.0 forbids are removed here, the one place all text and attributes pass.
 */
export const Xml = {
  text(s: string): string {
    return s.replace(FORBIDDEN, "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  },

  attr(s: string): string {
    return s
      .replace(FORBIDDEN, "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;");
  },

  declaration(standalone = true): string {
    const sa = standalone ? ' standalone="yes"' : "";
    return `<?xml version="1.0" encoding="UTF-8"${sa}?>\n`;
  },
};
