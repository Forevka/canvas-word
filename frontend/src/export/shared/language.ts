import { defaultStylesheet, resolveStyle, type Block, type Document } from "@cw/shared";

/** The language most of the text is in, as far as the document says. */
export function languageOf(doc: Document): string | undefined {
  const letters = new Map<string, number>();
  const sheet = doc.stylesheet ?? defaultStylesheet();
  const standard = resolveStyle(sheet, sheet.defaultStyleId).char.lang?.val;
  const walk = (blocks: Block[]): void => {
    for (const b of blocks) {
      if (b.kind === "table") for (const row of b.rows) for (const cell of row.cells) walk(cell.blocks);
      else if (b.kind === "paragraph") {
        for (const r of b.runs) {
          const lang = r.style.lang?.val ?? standard;
          if (lang && !/^(zxx|x-none)$/i.test(lang)) letters.set(lang, (letters.get(lang) ?? 0) + r.text.length);
        }
      }
    }
  };
  walk(doc.blocks);
  return [...letters].sort((a, b) => b[1] - a[1])[0]?.[0] ?? standard;
}
