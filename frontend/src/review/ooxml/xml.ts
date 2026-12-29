// A small editable XML tree for the review adapters: the importer's parser, and a writer
// that gives back what was read.
import { isElementNode, parse, type TNode } from "txml/txml";
import { ImportError } from "../../import/docx/types";
import { escapeText } from "../../export/docx/xmlWrite";

export type XmlEl = TNode;
export type XmlChild = TNode | string;

export const isEl = (n: XmlChild): n is XmlEl => typeof n !== "string" && isElementNode(n);
export const elsOf = (n: XmlEl): XmlEl[] => n.children.filter(isEl);
export const child = (n: XmlEl | undefined, tag: string): XmlEl | undefined => n?.children.find((c): c is XmlEl => isEl(c) && c.tagName === tag);
export const attrOf = (n: XmlEl | undefined, name: string): string | undefined => n?.attributes[name] ?? undefined;
export const make = (tagName: string, attributes: Record<string, string> = {}, children: XmlChild[] = []): XmlEl => ({ tagName, attributes, children });
export const without = (n: XmlEl, ...tags: string[]): void => void (n.children = n.children.filter((c) => !isEl(c) || !tags.includes(c.tagName)));

/** The first element with this tag, anywhere below. */
export function find(n: XmlEl, tag: string): XmlEl | undefined {
  for (const c of elsOf(n)) {
    const found = c.tagName === tag ? c : find(c, tag);
    if (found) return found;
  }
  return undefined;
}
export function has(n: XmlEl, ...tags: string[]): boolean {
  return elsOf(n).some((c) => tags.includes(c.tagName) || has(c, ...tags));
}

/** A whole part, declaration included. */
export function parsePart(text: string, name: string): XmlEl {
  let nodes: XmlChild[];
  try {
    nodes = parse(text, { keepWhitespace: true, decodeEntities: true }) as XmlChild[];
  } catch (e) {
    throw new ImportError("MALFORMED_XML", `Failed to parse ${name}: ${e instanceof Error ? e.message : String(e)}`);
  }
  return make("", {}, nodes);
}

export function writePart(root: XmlEl): string {
  const out: string[] = [];
  const write = (n: XmlChild): void => {
    if (typeof n === "string") return void out.push(escapeText(n));
    out.push("<", n.tagName);
    for (const [k, v] of Object.entries(n.attributes)) out.push(" ", k, '="', escapeText(v ?? "").replace(/"/g, "&quot;").replace(/\n/g, "&#10;"), '"');
    if (n.tagName.startsWith("?")) return void out.push("?>");
    if (n.children.length === 0) return void out.push("/>");
    out.push(">");
    n.children.forEach(write);
    out.push("</", n.tagName, ">");
  };
  root.children.forEach(write);
  return out.join("");
}

/** The name of the bookmark for a mark. That of anything but added and deleted text is told apart
 *  (`Number` reads both the same): only those are borders between two choices of a form field. */
export const markName = (prefix: string, n: number, kind: string): string => `${prefix}${n}${kind === "ins" || kind === "del" ? "" : ".0"}`;
export const isReviewMark = (name: string | undefined): boolean => /^_cwrev\d*:/.test(name ?? "");
/** Whether text was added or deleted there. */
export const isTextMark = (name: string | undefined): boolean => /^_cwrev\d*:\d+$/.test(name ?? "");

/** A start for the names of our bookmarks that none in the document has. Word allows no colon in
 *  a name, so that nobody else's is taken for one of ours either. */
export function freePrefix(taken: (prefix: string) => boolean): string {
  let prefix = "_cwrev:";
  for (let i = 2; taken(prefix); i++) prefix = `_cwrev${i}:`;
  return prefix;
}
