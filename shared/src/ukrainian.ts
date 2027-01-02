// Whether a document is in Ukrainian, for what the editor writes into it.
import type { Document } from "./model/document";
import { resolveStyle } from "./model/stylesheet";
import { bodyParagraphs } from "./model/text";

/** Is this document in Ukrainian? What is written says so, as programs mark text by the keyboard;
 *  one without any text yet is in the language that it is set up for. Unlike documentLanguage()
 *  this doesn't take other Cyrillic text for Ukrainian, and reads what is in tables. */
export function isUkrainian(doc: Document): boolean {
  let is = known.get(doc);
  if (is === undefined) known.set(doc, (is = readsUkrainian(doc)));
  return is;
}
const known = new WeakMap<Document, boolean>();

function readsUkrainian(doc: Document): boolean {
  let [latin, cyrillic, ukrainian, others] = [0, 0, 0, 0];
  let marked: string | undefined; // as the text is, or as an empty paragraph is
  let setUp: string | undefined;
  for (const p of bodyParagraphs(doc)) {
    for (const r of p.runs) {
      setUp ??= r.style.lang?.val;
      if (r.style.fieldId !== undefined || !/\p{L}/u.test(r.text)) continue;
      marked ??= r.style.lang?.val;
      latin += r.text.match(/[a-z]/gi)?.length ?? 0;
      cyrillic += r.text.match(/[\u0400-\u04FF]/g)?.length ?? 0;
      ukrainian += r.text.match(/[іїєґ]/gi)?.length ?? 0;
      others += r.text.match(/[ыэъёәқңғүұһө]/gi)?.length ?? 0;
    }
    if (latin + cyrillic > 3000) break;
  }
  if (latin + cyrillic === 0) {
    const { stylesheet: sheet } = doc;
    return /^uk\b/i.test(setUp ?? (sheet && resolveStyle(sheet, sheet.defaultStyleId).char.lang?.val) ?? "");
  }
  if (cyrillic <= latin) return false;
  if (/^uk\b/i.test(marked ?? "")) return ukrainian >= others;
  return ukrainian > others && (marked === undefined || /^(en|de|fr|ru)\b/i.test(marked)); // "і" is in Belarusian and Kazakh too
}
