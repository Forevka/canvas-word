// How wide and high the letters of a formula are. An interface, so that the layout can be
// tested without a font.

import { measureTextWidth } from "../metrics";
import { cloneFamilyFor, firstFamilyToken } from "../../fonts/clones";
import { letterInk, letterWidth } from "./wordMath";

export interface GlyphMetrics {
  /** The room that the text takes: as much as in Word. */
  width: number;
  /** What is drawn above and below the baseline. */
  ascent: number;
  descent: number;
  /** How wide it is in our own font, in the middle of its room. */
  drawn: number;
}

export interface MathFont {
  family: string;
  /** Measure text at a size; `level` says whether it is of normal size (0), or a small one (1, 2). */
  measure(text: string, sizePx: number, level: number): GlyphMetrics;
}

export function createMathFont(family: string): MathFont {
  const clone = cloneFamilyFor(firstFamilyToken(family)).clone;
  return {
    family: clone,
    measure(text, sizePx, level) {
      const font = `400 ${sizePx}px ${clone}`;
      let [width, ascent, descent] = [0, 0, 0];
      for (const c of text) {
        const own = letterWidth(c, level);
        width += own === undefined ? measureTextWidth(c, font) : own * sizePx;
        const { above, below } = letterInk(c, level);
        ascent = Math.max(ascent, above * sizePx);
        descent = Math.max(descent, below * sizePx);
      }
      return { width, ascent, descent, drawn: measureTextWidth(text, font) };
    },
  };
}
