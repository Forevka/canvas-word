// Formulas in what the clipboard holds: the MathML of a web page, and what Word writes for
// itself. Only loaded for something that has one.

import type { MathEquation, MathRow } from "@cw/shared";
import { isElementNode, parse, type TNode } from "txml/txml";
import { ommlToMathml } from "../mathml/fromOmml";
import { mathOf } from "../mathml/parse";
import { local } from "../mathml/xmlNode";
import type { HtmlNode } from "./pasteHtml";

const ATTRIBUTES = ["accent", "accentunder", "bevelled", "close", "display", "form", "linethickness", "mathvariant", "mode", "open", "separators", "stretchy", "width"];

const nodeOf = (n: HtmlNode): TNode => ({
  tagName: n.nodeName.toLowerCase(),
  attributes: Object.fromEntries(ATTRIBUTES.flatMap((name) => { const v = n.getAttribute?.(name); return v == null ? [] : [[name, v]]; })),
  children: Array.from(n.childNodes).flatMap((c): (TNode | string)[] => (c.nodeType === 3 ? [c.textContent ?? ""] : c.nodeType === 1 ? [nodeOf(c)] : [])),
});

const filled = (root: MathRow, display: boolean): MathEquation | null => (root.children.length > 0 ? { root, display } : null);

/** A `<math>` element. */
export function fromMath(node: HtmlNode): MathEquation | null {
  const { root, display } = mathOf(nodeOf(node));
  return filled(root, display);
}

/** Word's formula, without the HTML that says how it looks, and with the text of its runs where a
 *  file has it. */
function plainOmml(n: TNode, inRun = false): (TNode | string)[] {
  const isMath = n.tagName.startsWith("m:");
  const run = isMath && local(n.tagName) === "r";
  const children = n.children.flatMap((c): (TNode | string)[] => {
    if (isElementNode(c)) return plainOmml(c, run || (inRun && !isMath));
    const text = c.replace(/\s+/g, " ");
    return run || (inRun && !isMath) ? [{ tagName: "m:t", attributes: {}, children: [text] }] : [];
  });
  return isMath ? [{ ...n, children }] : children;
}

/** What Word puts in a comment for itself; for others a picture of it follows. */
export function fromWord(comment: string): MathEquation | null {
  const begin = /<m:(oMathPara|oMath)\b/.exec(comment);
  if (!begin) return null;
  const [tag, close] = [begin[1], `</m:${begin[1]}>`];
  const end = comment.lastIndexOf(close);
  if (end < begin.index) return null;
  try {
    const found = parse(comment.slice(begin.index, end + close.length), { keepWhitespace: true, decodeEntities: true }).filter(isElementNode)[0];
    const [math] = found ? plainOmml(found) : [];
    return math && typeof math !== "string" ? filled(ommlToMathml(math), tag === "oMathPara") : null;
  } catch {
    return null; // nested too deep, or not XML
  }
}
