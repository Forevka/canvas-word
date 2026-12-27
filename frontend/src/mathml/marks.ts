// Bars and braces over or under a part of a formula. Unlike other limits they are as wide as it is.

import type { MathNode } from "@cw/shared";

/** A bar over or under, as Word, MathML and LaTeX write it. */
export const BAR = /^[‾¯_\u0304\u0305\u0332]$/;
export const BRACES = "⏞⏟⏜⏝⎴⎵";

export const isMark = (n: MathNode | undefined): n is MathNode & { type: "op" } => n?.type === "op" && (BAR.test(n.text) || (n.text !== "" && BRACES.includes(n.text)));
