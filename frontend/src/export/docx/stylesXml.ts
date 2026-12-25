// styles.xml from Document.stylesheet — paragraph and character styles with their
// OWN deltas (the editor resolves basedOn chains). Character styles emit
// w:type="character" and carry only rPr (no pPr). Inverse of
// mapToModel.buildStylesheet.

import { styleType, type Stylesheet, type TableStyle } from "@cw/shared";
import { carriedXml } from "./carry";
import { orderChildren, STYLE_ORDER } from "./schemaOrder";
import { partialPPrXml, partialRPrXml, tableStyleXml } from "./styleProps";
import { el, WML_NS, XML_DECL } from "./xmlWrite";

export function stylesXml(sheet: Stylesheet | undefined, tableStyles?: Record<string, TableStyle>): string {
  const named = (sheet?.styles ?? [])
    .map((s) => {
      const isChar = styleType(s) === "character";
      const attrs: Record<string, string> = { "w:type": isChar ? "character" : "paragraph", "w:styleId": s.id };
      if (!isChar && sheet && s.id === sheet.defaultStyleId) attrs["w:default"] = "1";
      const body = [
        el("w:name", { "w:val": s.name }),
        s.basedOn ? el("w:basedOn", { "w:val": s.basedOn }) : "",
        ...carriedXml(s.carried, "style"),
        isChar ? "" : partialPPrXml(s.para),
        partialRPrXml(s.char, s.char.fontFamily ? [] : carriedXml(s.carried, "styleRun")),
      ].filter((x) => x !== "");
      return el("w:style", attrs, orderChildren(body, STYLE_ORDER).join(""));
    })
    .join("");
  const tables = Object.values(tableStyles ?? {}).map(tableStyleXml).join("");
  return XML_DECL + el("w:styles", WML_NS, carriedXml(sheet?.carried, "styles").join("") + named + tables);
}
