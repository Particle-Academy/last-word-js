/**
 * Tiny isomorphic XML parser — enough to read OOXML parts (replacing PHP's
 * SimpleXML). Namespace prefixes are stripped so nodes/attributes are queried
 * by local name, matching how the PHP reader accesses SimpleXML; an element keeps its
 * namespace for the few places that must tell two of the same name apart.
 */

import { MAX_DEPTH, NamespaceScope, isXmlChar, prologDeclaresDoctype, scanAttributes } from "./part-xml";

export interface XmlNode {
  name: string;
  attrs: Record<string, string>;
  children: XmlNode[];
  text: string;
  /** The element's namespace URI, "" when it has none. */
  ns: string;
  scope: NamespaceScope;
}

/** The namespace a prefix names where this element is, "" when none does. */
export function namespaceOf(node: XmlNode, prefix: string): string {
  return node.scope.get(prefix) ?? "";
}

/** All the text under an element, as DOM `textContent`. */
export function textOf(node: XmlNode): string {
  return node.text + node.children.map(textOf).join("");
}

function localName(name: string): string {
  const idx = name.indexOf(":");
  return idx >= 0 ? name.slice(idx + 1) : name;
}

/** Thrown for text that is not XML, caught by `parseXml()`: the part is refused, as any malformed one is. */
class Malformed extends Error {}

function unescapeXml(s: string): string {
  if (s.indexOf("&") < 0) return s;
  return s.replace(/&(#x?[0-9a-fA-F]+|\w+);/g, (m, ent: string) => {
    switch (ent) {
      case "amp":
        return "&";
      case "lt":
        return "<";
      case "gt":
        return ">";
      case "quot":
        return '"';
      case "apos":
        return "'";
      default:
        if (ent[0] === "#") {
          const code = ent[1] === "x" || ent[1] === "X" ? parseInt(ent.slice(2), 16) : parseInt(ent.slice(1), 10);
          if (!isXmlChar(code)) throw new Malformed();
          return String.fromCodePoint(code);
        }
        return m;
    }
  });
}

function findTagEnd(src: string, from: number): number {
  let quote = "";
  for (let i = from; i < src.length; i++) {
    const ch = src[i]!;
    if (quote) {
      if (ch === quote) quote = "";
    } else if (ch === '"' || ch === "'") {
      quote = ch;
    } else if (ch === ">") {
      return i;
    }
  }
  return src.length;
}

function parseTag(inner: string, outer: NamespaceScope): Pick<XmlNode, "name" | "attrs" | "ns" | "scope"> {
  const trimmed = inner.trim();
  let i = 0;
  while (i < trimmed.length && !/\s/.test(trimmed[i]!)) i++;
  const name = trimmed.slice(0, i);
  const attrs = Object.create(null) as Record<string, string>;
  const raw = scanAttributes(trimmed, i).map(([key, value]) => [key, unescapeXml(value)] as const);
  for (const [key, value] of raw) attrs[localName(key)] = value;
  const scope = outer.inside(raw);
  return { name: localName(name), attrs, ns: scope.of(name) ?? "", scope };
}

/**
 * The part's root element, or null when it is empty or refused: see `part-xml.ts`. `refuse`
 * answers for a part holding a reference to a character XML cannot hold, or nested past
 * `MAX_DEPTH`.
 */
export function parseXml(src: string, refuse: () => null = () => null): XmlNode | null {
  if (prologDeclaresDoctype(src)) return null;
  try {
    return parse(src);
  } catch (error) {
    if (error instanceof Malformed) return refuse();
    throw error;
  }
}

function parse(src: string): XmlNode | null {
  let i = 0;
  const n = src.length;
  const root: XmlNode = { name: "#root", attrs: {}, children: [], text: "", ns: "", scope: new NamespaceScope() };
  const stack: XmlNode[] = [root];

  while (i < n) {
    if (src[i] === "<") {
      if (src.startsWith("<!--", i)) {
        const end = src.indexOf("-->", i);
        i = end < 0 ? n : end + 3;
        continue;
      }
      if (src.startsWith("<![CDATA[", i)) {
        const end = src.indexOf("]]>", i);
        stack[stack.length - 1]!.text += src.slice(i + 9, end < 0 ? n : end);
        i = end < 0 ? n : end + 3;
        continue;
      }
      if (src.startsWith("<?", i)) {
        const end = src.indexOf("?>", i);
        i = end < 0 ? n : end + 2;
        continue;
      }
      // Any other declaration is refused rather than skipped to its first ">",
      // which would read what follows inside it as the document.
      if (src.startsWith("<!", i)) return null;
      if (src[i + 1] === "/") {
        const end = src.indexOf(">", i);
        if (stack.length > 1) stack.pop();
        i = end < 0 ? n : end + 1;
        continue;
      }
      const end = findTagEnd(src, i + 1);
      const tagContent = src.slice(i + 1, end);
      const selfClosing = tagContent.endsWith("/");
      const parent = stack[stack.length - 1]!;
      const tag = parseTag(selfClosing ? tagContent.slice(0, -1) : tagContent, parent.scope);
      // The root is stack[0]'s child, so the stack holds one entry per open level.
      if (stack.length > MAX_DEPTH) throw new Malformed();
      const node: XmlNode = { ...tag, children: [], text: "" };
      parent.children.push(node);
      if (!selfClosing) stack.push(node);
      i = end + 1;
    } else {
      const next = src.indexOf("<", i);
      const stop = next < 0 ? n : next;
      stack[stack.length - 1]!.text += unescapeXml(src.slice(i, stop));
      i = stop;
    }
  }

  return root.children[0] ?? null;
}

/** First child element with the given local name. */
export function el(node: XmlNode | null | undefined, name: string): XmlNode | undefined {
  return node?.children.find((c) => c.name === name);
}

/** All child elements with the given local name. */
export function els(node: XmlNode | null | undefined, name: string): XmlNode[] {
  return node ? node.children.filter((c) => c.name === name) : [];
}

/** Every element under a node, in document order, the node itself aside. */
export function* descendants(node: XmlNode): Generator<XmlNode> {
  const stack = [...node.children].reverse();
  while (stack.length > 0) {
    const next = stack.pop()!;
    yield next;
    for (let i = next.children.length - 1; i >= 0; i--) stack.push(next.children[i]!);
  }
}

/** Attribute by local name, or undefined. */
export function at(node: XmlNode | null | undefined, name: string): string | undefined {
  return node?.attrs[name];
}
