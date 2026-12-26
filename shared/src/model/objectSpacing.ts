import type { CharStyle, ObjectSpacing, ParaStyle } from "./document";

/** What an object that stands in a paragraph by itself has of its spacing. `line`: the font of
 *  its line. Undefined when that is none, and single, and the object isn't lower than that line. */
export function objectSpacing(p: ParaStyle, line?: Pick<CharStyle, "fontFamily" | "fontSizePx">, heightPx = Infinity, effect: Pick<ObjectSpacing, "effectAbovePx" | "effectBelowPx"> = {}): ObjectSpacing | undefined {
  const { spaceBeforePx, spaceAfterPx, lineHeight, lineRule, lineHeightPx } = p;
  const fixed = lineRule !== undefined && lineHeightPx !== undefined;
  const font = line && (heightPx < line.fontSizePx * 1.5 || (!fixed && lineHeight !== 1));
  if (!spaceBeforePx && !spaceAfterPx && !fixed && lineHeight === 1 && !font && !effect.effectAbovePx && !effect.effectBelowPx) return undefined;
  return {
    spaceBeforePx,
    spaceAfterPx,
    ...(p.spaceBeforeAuto && spaceBeforePx ? { spaceBeforeAuto: true } : {}),
    ...(p.spaceAfterAuto && spaceAfterPx ? { spaceAfterAuto: true } : {}),
    ...(fixed ? { lineRule, lineHeightPx } : {}),
    ...(!fixed && lineHeight !== 1 ? { lineHeight } : {}),
    ...effect,
    ...(font ? { fontFamily: line.fontFamily, fontSizePx: line.fontSizePx } : {}),
  };
}

/** The spacing of an object that is put in at a paragraph: that of the paragraph, but not an
 *  exact line height, which would cut the object off. */
export function insertedSpacing(at: { style: ParaStyle; runs: readonly { style: CharStyle }[] }): { spacing?: ObjectSpacing } {
  const { lineRule, lineHeightPx: _, ...style } = at.style;
  const spacing = objectSpacing(lineRule === "exact" ? { ...style, lineHeight: 1 } : at.style, at.runs[0]?.style);
  return spacing ? { spacing } : {};
}
