// Bridge from a stored MathEquation (model) to a typeset MathBox (geometry).
// Memoized per (equation object, family, size) so repeated layouts/renders of the
// same equation are free; the AST is immutable, so object identity is a safe key.

import type { EmbeddedObject, MathEquation } from "@cw/shared";
import { layoutMathRow } from "./layoutMath";
import { createMathFont, type MathFont } from "./mathFont";
import { shiftBox, type MathBox } from "./mathBox";

/** Display equations lay out a touch larger than body text for prominence. */
export const EQUATION_DISPLAY_PX = 22;

const fontCache = new Map<string, MathFont>();
let boxCache = new WeakMap<MathEquation, Map<string, MathBox>>();

/** Typeset every equation anew, for when a font has arrived. */
export function clearEquationBoxes(): void {
  boxCache = new WeakMap();
}

function fontFor(family: string): MathFont {
  let f = fontCache.get(family);
  if (!f) {
    f = createMathFont(family);
    fontCache.set(family, f);
  }
  return f;
}

/** A frame as large as the object, with what it is in the middle, if that can be read there. */
function embeddedBox(eq: MathEquation, { widthPx, heightPx, raisePx = 0 }: EmbeddedObject, family: string): MathBox {
  const [width, height] = [Math.max(widthPx, 2), Math.max(heightPx, 2)];
  const text = (sizePx: number): MathBox => layoutMathRow(eq.root.children, { font: fontFor(family), style: { sizePx, cramped: false, display: false } });
  const full = text(LABEL_PX);
  const fits = LABEL_PX * Math.min(1, (width - 4) / full.width, (height - 2) / (full.ascent + full.descent));
  const bottom = -raisePx;
  const top = bottom - height;
  const frame = [
    { x: 0, y: top, w: width, h: 0.75 }, { x: 0, y: bottom - 0.75, w: width, h: 0.75 },
    { x: 0, y: top, w: 0.75, h: height }, { x: width - 0.75, y: top, w: 0.75, h: height },
  ];
  const label = fits >= 5 ? text(fits) : undefined;
  const inside = label && shiftBox(label, (width - label.width) / 2, (top + bottom + label.ascent - label.descent) / 2);
  return { width, ascent: Math.max(0, -top), descent: Math.max(0, bottom), glyphs: inside?.glyphs ?? [], rules: [...frame, ...(inside?.rules ?? [])], italicCorrection: 0 };
}
const LABEL_PX = 12;

/** Typeset an equation to a positioned box. Requires a measurement context to be
 *  installed (the browser canvas is automatic; Node hosts call installMeasureHost
 *  first). `room`: how wide the page is there; the number of a display equation stands
 *  at its end. */
export function equationBox(eq: MathEquation, family: string, sizePx: number, room?: number): MathBox {
  if (!(sizePx >= 1)) sizePx = 1; // nothing can be measured in nothing
  const [first, more] = eq.root.children;
  if (!eq.display || more || first?.type !== "matrix" || first.equations !== "numbered") room = undefined;
  const key = `${family}|${sizePx}|${room}`;
  let byKey = boxCache.get(eq);
  if (byKey) {
    const hit = byKey.get(key);
    if (hit) return hit;
  } else {
    byKey = new Map();
    boxCache.set(eq, byKey);
  }
  const box = eq.object ? embeddedBox(eq, eq.object, family) : layoutMathRow(eq.root.children, {
    font: fontFor(family),
    style: { sizePx, cramped: false, display: eq.display },
    room,
  });
  byKey.set(key, box);
  return box;
}
