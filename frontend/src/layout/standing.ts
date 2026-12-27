// Where a picture or shape in a header or footer stands that isn't in the line of its text.

import type { ImageBlock, ShapeBlock } from "@cw/shared";

/** Its place, with how it is aligned: an offset can't say that, for pages differ in size. */
export type Standing = NonNullable<ImageBlock["anchor"]> & {
  aligned?: { across: number; down: number; width: number; height: number };
};

const SHARE: Partial<Record<string, number>> = { left: 0, top: 0, center: 0.5, right: 1, bottom: 1 };
const FROM_H = new Set(["page", "margin", "column", "leftMargin", "rightMargin", "character"]);
const FROM_V = new Set(["page", "margin", "paragraph", "line", "topMargin", "bottomMargin"]);

/** What the file says (wp:positionH or V), if the model has kept it. */
function said(xml: string, tag: "H" | "V"): { from: string; share?: number; offset?: number } | undefined {
  const [, from, what, value = ""] = new RegExp(`<wp:position${tag}\\b[^>]*?relativeFrom="(\\w+)"[^>]*>\\s*<wp:(align|posOffset)>\\s*([-\\w]+)`).exec(xml) ?? [];
  if (!from) return undefined;
  const known = tag === "H" ? (FROM_H.has(from) ? from : "column") : FROM_V.has(from) ? from : "paragraph";
  if (what === "align") return { from: known, share: SHARE[value] ?? 0 };
  const offset = Number(value);
  return Number.isFinite(offset) ? { from: known, offset: offset / 9525 } : undefined;
}

export function standingOf(b: ImageBlock | ShapeBlock): Standing | undefined {
  const xml = b.carried?.["wp:anchor"];
  const kept = typeof xml === "string" && b.carried!["wp:align"] === b.align ? xml : undefined;
  if (!b.anchor && (b.wrap !== "square" || !kept)) return undefined;
  const [h, v] = kept ? [said(kept, "H"), said(kept, "V")] : [];
  if (!b.anchor && !(h && v)) return undefined;
  const z = Number(/\brelativeHeight="(\d+)"/.exec(kept ?? "")?.[1] ?? 0);
  const anchor = b.anchor ?? ({ behind: false, z, relFromH: h!.from, relFromV: v!.from, offsetXPx: h!.offset ?? 0, offsetYPx: v!.offset ?? 0 } as Standing);
  // One that was moved since has an offset.
  const across = anchor.offsetXPx === 0 && h?.from === anchor.relFromH ? (h.share ?? 0) : 0;
  const down = anchor.offsetYPx === 0 && v?.from === anchor.relFromV ? (v.share ?? 0) : 0;
  return across || down ? { ...anchor, aligned: { across, down, width: b.widthPx, height: b.heightPx } } : anchor;
}
