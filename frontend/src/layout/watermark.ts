// Where a watermark goes: between the margins of each page, in the middle. The size of a
// text is worked out without measuring it, so that a .docx, which has to state it, says the
// same as the page.

import type { CharStyle, SectionProps, TextWatermark, Watermark } from "@cw/shared";
import type { PlacedWatermark } from "./layoutTree";
import { charStyleToFont, fontMetrics, measureTextWidth } from "./metrics";

/** How Word's own "DRAFT" looks. */
export const PLAIN_WATERMARK = { fontFamily: "Calibri", color: "#c0c0c0", diagonal: true, semitransparent: true } as const;

type Sheet = Pick<SectionProps, "pageWidthPx" | "pageHeightPx" | "marginPx">;

/** The size Word gives a text: a letter is a third as wide as the text is high, or, at a
 *  size of one's own, about as wide as it usually is. */
export function watermarkSize(w: Omit<TextWatermark, "widthPx" | "heightPx">, page: Sheet): { width: number; height: number } {
  const n = Math.max(1, w.text.length);
  if (w.fontSizePx) {
    const ems = [...w.text].reduce((sum, c) => sum + (c === " " ? 0.25 : c === c.toUpperCase() ? 0.6 : 0.48), 0);
    return { width: Math.max(0.25, ems) * w.fontSizePx, height: 1.22 * w.fontSizePx };
  }
  const across = page.pageWidthPx - page.marginPx.left - page.marginPx.right;
  const down = page.pageHeightPx - page.marginPx.top - page.marginPx.bottom;
  if (w.diagonal) {
    const sum = Math.min(across, down) * Math.SQRT2;
    return { width: (sum * n) / (n + 3), height: (sum * 3) / (n + 3) };
  }
  const height = Math.min((across * 3) / n, down);
  return { width: (height * n) / 3, height };
}

export function placeWatermark(w: Watermark, page: Sheet): PlacedWatermark {
  const { left, right, top, bottom } = page.marginPx;
  const x = (left + page.pageWidthPx - right) / 2;
  const y = (top + page.pageHeightPx - bottom) / 2;
  if (w.kind === "picture") {
    return { x, y, width: w.widthPx, height: w.heightPx, angle: 0, opacity: w.washout ? 0.3 : 1, src: w.src };
  }
  const box = watermarkSize(w, page);
  const style: CharStyle = {
    fontFamily: w.fontFamily,
    fontSizePx: 100,
    bold: !!w.bold,
    italic: !!w.italic,
    underline: false,
    strikethrough: false,
    color: w.color,
  };
  const font = charStyleToFont(style);
  const { ascent, descent } = fontMetrics(font);
  return {
    x,
    y,
    width: w.widthPx ?? box.width,
    height: w.heightPx ?? box.height,
    angle: w.diagonal ? -45 : 0,
    opacity: w.semitransparent ? 0.5 : 1,
    text: { text: w.text, style, width: Math.max(1, measureTextWidth(w.text, font)), ascent, descent },
  };
}
