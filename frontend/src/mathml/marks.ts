// What belongs to its neighbour in a formula: bars and braces, which unlike other limits are as wide
// as what they stand on, and scripts in front of a letter.

import { isEmptyMathRow, type MathNode, type MathScript } from "@cw/shared";

/** A bar over or under, as Word, MathML and LaTeX write it. */
export const BAR = /^[‾¯_\u0304\u0305\u0332]$/;
export const BRACES = "⏞⏟⏜⏝⎴⎵";

export const isMark = (n: MathNode | undefined): n is MathNode & { type: "op" } => n?.type === "op" && (BAR.test(n.text) || (n.text !== "" && BRACES.includes(n.text)));

/** Scripts in front of what follows, as in "¹⁴C": they stand on nothing. */
export const isPrescript = (n: MathNode | undefined): n is MathScript => n?.type === "script" && isEmptyMathRow(n.base);

/** How many cells short rows are filled up to: a file could ask for billions. */
export const MOST_CELLS = 100_000;
