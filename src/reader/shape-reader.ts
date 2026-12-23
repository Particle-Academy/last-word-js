/**
 * Shape markup, and the branch choice for `mc:AlternateContent`. Mirrors PHP
 * `Reader\ShapeReader`.
 */
import { at, namespaceOf, type XmlNode } from "./xml";

export const NS_WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
export const NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

/** Namespaces whose `mc:Choice` this reader takes over the fallback. */
const UNDERSTOOD = [NS_WPS];

/**
 * The one branch of an `mc:AlternateContent` to read, or null for none: the first
 * `mc:Choice` whose `Requires` names only namespaces this reader understands, else
 * `mc:Fallback`. Never both: the fallback is the same content again.
 */
export function branch(alternate: XmlNode): XmlNode | null {
  let fallback: XmlNode | null = null;
  for (const child of alternate.children) {
    if (child.name === "Choice") {
      const requires = (at(child, "Requires") ?? "").split(/\s/).filter((p) => p !== "");
      if (requires.length > 0 && requires.every((prefix) => UNDERSTOOD.includes(namespaceOf(child, prefix)))) return child;
    } else if (child.name === "Fallback") {
      fallback ??= child;
    }
  }
  return fallback;
}
