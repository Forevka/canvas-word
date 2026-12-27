// What belongs to its neighbour in a formula: bars and braces, which unlike other limits are as wide
// as what they stand on, and scripts in front of a letter.

import { isEmptyMathRow, type MathNode, type MathScript } from "@cw/shared";

/** A bar over or under, as Word, MathML and LaTeX write it. */
export const BAR = /^[‾¯_\u0304\u0305\u0332]$/;
export const BRACES = "⏞⏟⏜⏝⎴⎵";

export const isMark = (n: MathNode | undefined): n is MathNode & { type: "op" } => n?.type === "op" && (BAR.test(n.text) || (n.text !== "" && BRACES.includes(n.text)));

/** What a row has in it, if that is one thing. */
export const sole = (n: MathNode | undefined): MathNode | undefined => (n?.type === "row" && n.children.length === 1 ? n.children[0] : n);

/** A single letter or sign. */
export const isLetter = (n: MathNode | undefined): boolean => n !== undefined && "text" in n && [...n.text].length === 1;

/** Accents that stand over a letter: as they are drawn, as on a keyboard, and as Word has them, to combine with a letter. */
const ACCENT_SIGNS: [string, string, string][] = [
  ["ˆ", "^", "\u0302"], ["˜", "~", "\u0303"], ["˙", "", "\u0307"], ["¨", "", "\u0308"], ["ˇ", "", "\u030c"], ["˘", "", "\u0306"],
  ["´", "", "\u0301"], ["`", "", "\u0300"], ["˚", "", "\u030a"], ["→", "", "\u20d7"],
];
const DRAWN = new Map(ACCENT_SIGNS.flatMap(([drawn, typed, word]) => [[drawn, drawn], [typed, drawn], [word, drawn]] as const).filter(([sign]) => sign !== ""));
const WORDS = new Map(ACCENT_SIGNS.map(([drawn, , word]) => [drawn, word]));

/** The sign of an accent as it is drawn, however it is written; undefined if it is none. */
export const drawnAccent = (sign: string): string | undefined => DRAWN.get(sign);
/** The same for Word, which draws another one in the middle of the letter. */
export const wordAccent = (sign: string): string => (BAR.test(sign) ? "\u0305" : (WORDS.get(DRAWN.get(sign) ?? "") ?? sign));

/** Scripts in front of what follows, as in "¹⁴C": they stand on nothing. */
export const isPrescript = (n: MathNode | undefined): n is MathScript => n?.type === "script" && isEmptyMathRow(n.base);

/** How many cells short rows are filled up to: a file could ask for billions. */
export const MOST_CELLS = 100_000;
