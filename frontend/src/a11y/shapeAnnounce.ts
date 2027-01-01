// Layer 6 (a11y), shape-scoped. Drawing shapes are painted on the canvas and so
// are invisible to assistive tech (E4 in docs/UX_ANALYSIS.md): selecting, moving,
// or rotating one announced nothing and no shape carried an accessible name. These
// pure helpers turn a ShapeBlock into (a) an accessible NAME — the geometry's
// friendly label plus any text-box text — and (b) the live-region ANNOUNCEMENT
// strings the editor speaks on select / move / rotate. The wiring lives in
// index.ts; the full DOM-selection canvas mirror is still a milestone-6 item.

import type { ShapeBlock, ShapePreset } from "@cw/shared";
import { own, textOfRuns } from "@cw/shared";
import { say, spoken } from "../texts/en/spoken";

/** The presets that have a name in the tables of texts, by their OOXML token. */
const NAMED: Record<ShapePreset, true> = {
  rect: true, roundRect: true, ellipse: true, triangle: true, diamond: true, rightArrow: true, leftArrow: true, line: true,
  pentagon: true, hexagon: true, star5: true, parallelogram: true, trapezoid: true, upArrow: true, downArrow: true,
};

/** Longest text-box excerpt folded into an accessible name before it's truncated —
 *  keeps a paragraph-long text box from producing a sentence-long announcement. */
const NAME_TEXT_CAP = 80;

/** The human label for a shape's geometry: a group reports its member count, a
 *  custom-geometry (freeform) shape is a generic "Shape", otherwise the preset's
 *  friendly name (with an unknown preset falling back to "Shape"). */
export function shapeGeometryLabel(shape: ShapeBlock): string {
  if (shape.group) {
    const n = shape.group.children.length;
    return say("spoken.group", { n });
  }
  const { custom, preset } = shape.geometry;
  return say(custom || !own(NAMED, preset) ? "spoken.shape" : `spoken.${preset}`);
}

/** What stands for a shape where it can't be drawn, such as in another program. It is part of what is
 *  copied, so it doesn't follow the language of the interface. */
export function shapeAsText(shape: ShapeBlock): string {
  const { custom, preset } = shape.geometry;
  const kind = shape.group ? spoken["spoken.group"].other.replace("{n}", String(shape.group.children.length)) : spoken[custom || !own(NAMED, preset) ? "spoken.shape" : (`spoken.${preset}` as const)];
  return shapeAccessibleName(shape, kind);
}

/** The shape's text-box text flattened to a single trimmed line (paragraphs joined
 *  by spaces); "" when the shape has no body or only whitespace. */
export function shapeText(shape: ShapeBlock): string {
  if (!shape.text) return "";
  return shape.text.blocks
    .map((p) => textOfRuns(p.runs))
    .join(" ")
    .replace(/\s+/g, " ")
    .trim();
}

/** A shape's accessible name: the geometry label, plus its text (capped) when it
 *  carries any — e.g. `Rectangle`, `Rectangle: Hello world`, `Group of 3 shapes`.
 *  Used as the selection-frame `aria-label` and as the spine of every announcement. */
export function shapeAccessibleName(shape: ShapeBlock, kind = shapeGeometryLabel(shape)): string {
  const label = shape.alt ? `${kind}, ${shape.alt}` : kind;
  const text = shapeText(shape);
  if (!text) return label;
  const excerpt = text.length > NAME_TEXT_CAP ? `${text.slice(0, NAME_TEXT_CAP)}…` : text;
  return `${label}: ${excerpt}`;
}

/** Live-region message when a shape becomes the selected object. */
export function describeShapeSelected(shape: ShapeBlock): string {
  return say("spoken.shapeSelected", { shape: shapeAccessibleName(shape) });
}

/** Live-region message when a shape is moved (anchored-shape drag/nudge commit).
 *  Offsets are the anchor-relative px lever the move writes, rounded for speech. */
export function describeShapeMoved(shape: ShapeBlock, offsetXPx: number, offsetYPx: number): string {
  return say("spoken.shapeMoved", { shape: shapeGeometryLabel(shape), x: Math.round(offsetXPx) || 0, y: Math.round(offsetYPx) || 0 });
}

/** Live-region message when a shape's rotation is committed; `deg` is the new
 *  normalized rotation ([0,360)), where 0 means the rotation was cleared. */
export function describeShapeRotated(shape: ShapeBlock, deg: number): string {
  const name = shapeGeometryLabel(shape);
  return deg === 0 ? say("spoken.rotationRemoved", { shape: name }) : say("spoken.rotated", { shape: name, deg: Math.round(deg) });
}
