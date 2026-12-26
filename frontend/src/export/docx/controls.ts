// What Word's content controls may hold. One for plain text, a choice or a date holds the text of
// one paragraph, and a check box a little more. Word refuses a whole file for a link, a picture or
// a second paragraph in one, all of which can be put there here. So such a control becomes one
// for rich text, which holds everything. Measured in Word 16.

import { attrOf, child, elsOf, without, type XmlEl } from "../../review/ooxml/xml";

/** What says so. The data that a control is bound to can only be text, too. */
const KINDS = ["w:text", "w:dropDownList", "w:comboBox", "w:date", "w14:checkbox", "w:dataBinding"];
const TEXT = new Set([
  "w:p", "w:pPr", "w:r", "w:rPr", "w:t", "w:tab", "w:br", "w:cr", "w:noBreakHyphen", "w:softHyphen", "w:lastRenderedPageBreak", "w:proofErr",
  "w:ins", "w:del", "w:delText", "w:commentRangeStart", "w:commentRangeEnd", "w:bookmarkStart", "w:bookmarkEnd",
]);
const BESIDE_A_BOX = new Set(["w:hyperlink", "w:fldChar", "w:instrText", "w:fldSimple", "w:sym", "w:ptab", "m:oMath", "m:oMathPara"]);

/** Whether a part has a control of such a kind at all. */
export const hasKinds = (xml: string): boolean => xml.includes("<w:sdt>") && KINDS.some((k) => xml.includes(`<${k}`));

/** Puts the controls below `root` right. `changed` is told of those that hold rich text now. */
export function soundControls(root: XmlEl, changed: (name: string | undefined) => void): void {
  const walk = (n: XmlEl, inLine: boolean): void => {
    for (const c of elsOf(n)) walk(c, inLine || n.tagName === "w:p");
    if (n.tagName !== "w:sdt") return;
    const pr = child(n, "w:sdtPr");
    const content = child(n, "w:sdtContent");
    if (!pr || !content || !elsOf(pr).some((k) => KINDS.includes(k.tagName))) return;
    if (holds(content, child(pr, "w14:checkbox") !== undefined, inLine)) return;
    without(pr, ...KINDS);
    changed(attrOf(child(pr, "w:alias") ?? child(pr, "w:tag"), "w:val"));
  };
  walk(root, false);
}

function holds(content: XmlEl, box: boolean, inLine: boolean): boolean {
  let paragraphs = 0;
  const starts = new Map<string, XmlEl>();
  const all = (n: XmlEl): boolean => {
    let before: XmlEl | undefined;
    return elsOf(n).every((c) => {
      const tag = c.tagName;
      if (tag === "w:p") paragraphs++;
      // Around a paragraph, a bookmark in it may only be a point. Ours stand for tracked changes, and are gone in the end.
      if (tag === "w:bookmarkStart") starts.set(attrOf(c, "w:id") ?? "", c);
      const start = tag === "w:bookmarkEnd" ? starts.get(attrOf(c, "w:id") ?? "") : undefined;
      if (tag === "w:bookmarkEnd" && !inLine && start !== before && !attrOf(start, "w:name")?.startsWith("_cwrev")) return false;
      before = c;
      if (!TEXT.has(tag) && !(box && BESIDE_A_BOX.has(tag))) return false;
      return tag === "w:pPr" || tag === "w:rPr" || tag.startsWith("m:") || all(c);
    });
  };
  return all(content) && paragraphs < 2;
}
