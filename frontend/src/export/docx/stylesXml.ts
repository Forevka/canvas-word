// styles.xml from Document.stylesheet — paragraph and character styles with their
// OWN deltas (the editor resolves basedOn chains). Character styles emit
// w:type="character" and carry only rPr (no pPr). Inverse of
// mapToModel.buildStylesheet.

import { styleType, type ListDefinition, type Stylesheet, type TableStyle } from "@cw/shared";
import { NOT_DEFAULT } from "../../import/docx/carry";
import { carriedXml } from "./carry";
import { orderChildren, STYLE_ORDER } from "./schemaOrder";
import { partialPPrXml, partialRPrXml, tableStyleXml, type StyleList } from "./styleProps";
import { el, WML_NS, XML_DECL } from "./xmlWrite";

export function stylesXml(
  sheet: Stylesheet | undefined, tableStyles?: Record<string, TableStyle>,
  lists?: Record<string, ListDefinition>, listIdMap?: ReadonlyMap<string, number>,
): string {
  const plain = sheet?.styles.find((s) => s.name.toLowerCase() === "default paragraph font" && styleType(s) === "character");
  const named = (sheet?.styles ?? [])
    .map((s) => {
      const isChar = styleType(s) === "character";
      const attrs: Record<string, string> = { "w:type": isChar ? "character" : "paragraph", "w:styleId": s.id };
      if ((!isChar && s.id === sheet?.defaultStyleId) || s === plain) attrs["w:default"] = "1";
      const body = [
        el("w:name", { "w:val": s.name }),
        s.basedOn ? el("w:basedOn", { "w:val": s.basedOn }) : "",
        ...carriedXml(s.carried, "style"),
        isChar ? "" : partialPPrXml(s.para, s.para.list && numbered(s.para.list, lists, listIdMap)),
        partialRPrXml(s.char, s.char.fontFamily ? [] : carriedXml(s.carried, "styleRun")),
      ].filter((x) => x !== "");
      return el("w:style", attrs, orderChildren(body, STYLE_ORDER).join(""));
    })
    .join("");
  // Word's own table style is the one that new tables have, and what their padding comes from.
  const normal = Object.values(tableStyles ?? {}).find((t) => t.name.toLowerCase() === "normal table" && t.carried?.[NOT_DEFAULT] === undefined);
  const tables = Object.values(tableStyles ?? {}).map((t) => tableStyleXml(t, t === normal)).join("");
  const carried = carriedXml(sheet?.carried, "styles").join("");
  return XML_DECL + el("w:styles", WML_NS, (carried.includes("<w:docDefaults") ? "" : NO_DEFAULTS) + carried + named + tables);
}

/** Its styles have text kerned, so that a run which isn't has to say so. */
export const stylesKern = (sheet: Stylesheet | undefined): boolean =>
  !!sheet && (sheet.styles.some((s) => (s.char.kerningMinPx ?? 0) > 0) || carriedXml(sheet.carried, "styles").some((x) => x.includes("<w:kern ")));

/** Without these Word takes the defaults of its own version, and newer ones kern the text, so that
 *  its lines end elsewhere than here. */
export const NO_DEFAULTS = "<w:docDefaults><w:rPrDefault><w:rPr/></w:rPrDefault><w:pPrDefault><w:pPr/></w:pPrDefault></w:docDefaults>";

function numbered(ref: { listId: string; level: number }, lists?: Record<string, ListDefinition>, listIdMap?: ReadonlyMap<string, number>): StyleList | undefined {
  const numId = listIdMap?.get(ref.listId);
  if (numId === undefined) return undefined;
  const levels = lists![ref.listId]!.levels;
  return { numId, level: ref.level, indentPx: levels[Math.min(ref.level, levels.length - 1)]?.indentLeftPx ?? 0 };
}
