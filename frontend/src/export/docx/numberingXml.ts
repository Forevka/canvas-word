// numbering.xml from Document.lists. Each list becomes one w:abstractNum plus a
// w:num that maps an integer numId onto it. listIdMap gives Word-valid integer
// numIds (and is shared with the document's w:numPr references).

import { numberSuffix, type ListDefinition, type ListLevel, type Stylesheet } from "@cw/shared";
import { pxToTwips } from "../units";
import { levelIndent, SYMBOL_BULLETS } from "../../import/docx/carry";
import { parseXml, rootEl } from "../../import/docx/xml";
import { carriedXml } from "./carry";
import { LVL_ORDER, orderChildren } from "./schemaOrder";
import { partialRPrXml } from "./styleProps";
import { el, WML_NS, XML_DECL } from "./xmlWrite";

/** In a symbol font Word looks a character up by its number there: "•" is another one in Symbol. */
function symbolOf(bullet: string, font: string | undefined): string {
  const name = /^\s*(Symbol|Wingdings)\s*(?:,|$)/i.exec(font ?? "")?.[1]?.toLowerCase();
  const code = name && SYMBOL_BULLETS.find(([, glyph, f]) => glyph === bullet && f === name)?.[0];
  return code ? String.fromCharCode(code) : bullet;
}

function levelXml(lvl: ListLevel, i: number, styleId: string | undefined, sheet: Stylesheet | undefined): string {
  const c: string[] = [
    el("w:start", { "w:val": lvl.start }),
    el("w:numFmt", { "w:val": lvl.format === "bullet" ? "bullet" : lvl.format }),
    el("w:lvlText", { "w:val": lvl.format === "bullet" ? symbolOf(lvl.bulletChar ?? "", lvl.markerStyle?.fontFamily) : lvl.text }),
  ];
  if (lvl.markerStyle) {
    const rpr = partialRPrXml(lvl.markerStyle);
    if (rpr) c.push(rpr);
  }
  // The style and the level name each other. One that the file had for a style that has
  // since got other numbers would number it twice.
  const all = carriedXml(lvl.carried, "lvl");
  // Its tabs and the like hold as long as it hasn't been moved.
  const pPr = all.find((x) => x.startsWith("<w:pPr"));
  const kept = all.filter((x) => x !== pPr);
  // Documents opened by earlier versions have the place of a number with a tab even where there is none.
  const read = pPr !== undefined ? rootEl(parseXml(pPr, "numbering.xml"), "w:pPr") : undefined;
  const moved = ![numberSuffix(lvl) === "tab", true].some((tab) => {
    const was = levelIndent(read, i, tab);
    return was.indentLeftPx === lvl.indentLeftPx && was.hangingPx === lvl.hangingPx;
  });
  if (pPr !== undefined && !moved) c.push(pPr);
  else c.push(el("w:pPr", undefined, el("w:ind", { "w:left": pxToTwips(lvl.indentLeftPx), ...(lvl.hangingPx < 0 ? { "w:firstLine": pxToTwips(-lvl.hangingPx) } : { "w:hanging": pxToTwips(lvl.hangingPx) }) })));
  const pStyle = kept.find((x) => x.startsWith("<w:pStyle"));
  const elsewhere = pStyle !== undefined && sheet?.styles.some((s) => s.para.list && pStyle.includes(`w:val="${s.id}"`));
  c.push(...kept.filter((x) => x !== pStyle || (!elsewhere && styleId === undefined)));
  if (styleId !== undefined) c.push(el("w:pStyle", { "w:val": styleId }));
  return el("w:lvl", { "w:ilvl": i }, orderChildren(c, LVL_ORDER).join(""));
}

export function numberingXml(lists: Record<string, ListDefinition>, listIdMap: Map<string, number>, sheet?: Stylesheet): string {
  const abstracts: string[] = [];
  const nums: string[] = [];
  let absId = 0;
  for (const [listId, def] of Object.entries(lists)) {
    const numId = listIdMap.get(listId);
    if (numId === undefined) continue;
    const styleOf = (level: number): string | undefined =>
      sheet?.styles.find((s) => s.para.list?.listId === listId && s.para.list.level === level)?.id;
    const levels = def.levels.map((lvl, i) => levelXml(lvl, i, styleOf(i), sheet)).join("");
    const kind = !def.carried && def.levels.some((_, i) => styleOf(i) !== undefined) ? el("w:multiLevelType", { "w:val": "multilevel" }) : "";
    abstracts.push(el("w:abstractNum", { "w:abstractNumId": absId }, kind + carriedXml(def.carried, "abstractNum").join("") + levels));
    nums.push(el("w:num", { "w:numId": numId }, el("w:abstractNumId", { "w:val": absId })));
    absId++;
  }
  return XML_DECL + el("w:numbering", WML_NS, abstracts.join("") + nums.join(""));
}
