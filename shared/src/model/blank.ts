// An empty document, for a server or script that has to make one.
import type { Document } from "./document";
import { freshId } from "../ids";
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, WORD_COMPAT } from "./defaults";
import { makeDefaultStylesheet, resolveStyle } from "./stylesheet";

/** At 96 dpi. */
export const BLANK_PAGE_SIZES = {
  letter: { pageWidthPx: 816, pageHeightPx: 1056 },
  a4: { pageWidthPx: 794, pageHeightPx: 1123 },
} as const;

/** One empty paragraph on one page, in the editor's default look. */
export function blankDocument(page: keyof typeof BLANK_PAGE_SIZES = "letter"): Document {
  const stylesheet = makeDefaultStylesheet();
  const { char } = resolveStyle(stylesheet, stylesheet.defaultStyleId);
  return {
    section: { ...BLANK_PAGE_SIZES[page], marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
    stylesheet,
    compatSettings: WORD_COMPAT,
    blocks: [{ kind: "paragraph", id: freshId(), revision: 0, runs: [{ text: "", style: { ...DEFAULT_CHAR_STYLE, ...char } }], style: { ...DEFAULT_PARA_STYLE } }],
  };
}
