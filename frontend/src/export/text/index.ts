import { displayDocument, withPageNumbers, withTokensShown, type Document } from "@cw/shared";
import type { ShowToken } from "../../layout/tokens";
import type { TextFormat } from "../../app/runtime";
import { resolveImages } from "../exportDocument";
import { languageOf } from "../shared/language";
import { propertiesOf } from "../shared/properties";
import { documentToHtml } from "./html";
import { documentToMarkdown } from "./markdown";
import { documentToText } from "./plain";

/** `pages` has the page that each paragraph is on, for references to it, and `show` the numbers in it. */
export async function exportText(model: Document, format: TextFormat, title: string, pages: ReadonlyMap<string, string>, fallbackLang?: string, show: ShowToken = () => undefined): Promise<Blob> {
  const doc = withTokensShown(withPageNumbers(displayDocument(model).doc, (id) => pages.get(id)), (p, t) => show(t, p.id)).doc;
  if (format === "html") {
    const lang = languageOf(doc) ?? fallbackLang;
    return new Blob([documentToHtml(doc, { title: propertiesOf(doc).title ?? title, ...(lang ? { lang } : {}), images: (await resolveImages(doc)).images })], { type: "text/html;charset=utf-8" });
  }
  if (format === "md") return new Blob([documentToMarkdown(doc)], { type: "text/markdown;charset=utf-8" });
  // Without the mark at the start Windows programs may read the letters wrongly.
  if (format === "txt") return new Blob(["\uFEFF", documentToText(doc).replace(/\n/g, "\r\n")], { type: "text/plain;charset=utf-8" });
  throw new Error(`Unknown format: ${String(format)}`);
}
