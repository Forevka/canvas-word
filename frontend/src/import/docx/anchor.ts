// Where a picture or shape stands that isn't in the line of its text (wp:anchor).

import type { Block, Carried, ImageBlock, SectionProps, ShapeBlock } from "@cw/shared";
import { xmlOf } from "./carry";
import type { IRInline } from "./types";
import { emuToPx, round2 } from "./units";
import { attr, el, findDeep, numAttr, parseXml, rootEl, textOf, type XmlNode } from "./xml";

/** Prefixes that the exporter declares for the whole document. */
export const DRAWING_NS: ReadonlySet<string> = new Set(["w", "r", "wp", "a", "pic", "w14", "wp14", "mc"]);

/** wp:anchor wrap + float extraction shared by the image and shape drawing paths.
 *  Square/tight/through wrap → the model's "square" float; wrapNone (behind/in-front
 *  of text) → an absolutely-positioned anchor; only topAndBottom/none-without-wrapNone
 *  fall back to block flow (`unsupported`). */
export interface ParsedAnchor {
  wrap: "square" | "block";
  align?: "left" | "right" | "center";
  float?: NonNullable<Extract<IRInline, { kind: "image" }>["anchorFloat"]>;
  /** True for an anchor whose wrap mode the model can't express (caller may warn). */
  unsupported: boolean;
}
export function parseAnchorProps(anchor: XmlNode): ParsedAnchor {
  const square = el(anchor, "wp:wrapSquare") ?? el(anchor, "wp:wrapTight") ?? el(anchor, "wp:wrapThrough");
  const wrapNone = el(anchor, "wp:wrapNone");
  const posH = el(anchor, "wp:positionH");
  const posV = el(anchor, "wp:positionV");
  const alignText = posH && el(posH, "wp:align");
  const alignVal = alignText && textOf(alignText);
  const result: ParsedAnchor = { wrap: square ? "square" : "block", unsupported: !wrapNone && !square };
  if (alignVal === "left" || alignVal === "right" || alignVal === "center") result.align = alignVal;
  if (wrapNone) {
    const dec = findDeep(anchor, "adec:decorative");
    const z = numAttr(anchor, "relativeHeight");
    result.float = {
      behind: attr(anchor, "behindDoc") === "1",
      offsetXEmu: posOffsetEmu(posH),
      offsetYEmu: posOffsetEmu(posV),
      relFromH: relFromH(posH),
      relFromV: relFromV(posV),
      decorative: !!dec && attr(dec, "val") !== "0",
      ...(z !== undefined ? { z } : {}),
    };
  }
  return result;
}

/** What of it is kept: all but the drawing itself and its size. */
export function keepAnchor(anchor: XmlNode): string | undefined {
  const { "wp14:anchorId": _, "wp14:editId": __, ...attributes } = anchor.attributes;
  return xmlOf({ ...anchor, attributes, children: anchor.children.filter((c) => typeof c !== "string" && KEPT.test((c as XmlNode).tagName)) }, DRAWING_NS);
}
const KEPT = /^(?:wp:(?:simplePos|position[HV]|effectExtent|wrap\w+)|mc:AlternateContent)$/;

/** For `carried`: the anchor, and how the block was aligned, which the anchor doesn't always say. */
export const carriedAnchor = (xml: string, align: ImageBlock["align"]): Carried => ({ "wp:anchor": xml, "wp:align": align });

/** In `carried`: where a float was put that the file only aligns. */
const SETTLED = "wp:settled";

/** A float in a header or footer that the file aligns with the page or its margins ("right",
 *  "bottom") has an offset here, so it needs the page. One that text runs beside stands where the
 *  file has it, too: from its column, and from its paragraph if that is the first of a header. */
export function settleAligned(blocks: Block[], s: SectionProps, inHeader: boolean): void {
  const { top, right, bottom, left } = s.marginPx;
  const across = { page: s.pageWidthPx, leftMargin: left, rightMargin: right };
  const down = { page: s.pageHeightPx, topMargin: top, bottomMargin: bottom, margin: s.pageHeightPx - top - bottom };
  for (const b of blocks) {
    if (b.kind !== "image" && b.kind !== "shape") continue;
    const { carried } = b;
    const xml = carried?.["wp:anchor"];
    if (!xml) continue;
    const beside = b.wrap === "square";
    if (beside) b.anchor = besideAnchor(xml);
    const { anchor } = b;
    if (!anchor) continue;
    const alignOf = (tag: "H" | "V"): number => ({ center: 0.5, right: 1, bottom: 1 })[new RegExp(`<wp:position${tag}[^>]*>\\s*<wp:align>(center|right|bottom)<`).exec(xml)?.[1] ?? ""] ?? 0;
    const width = (across as Partial<Record<string, number>>)[anchor.relFromH] ?? s.pageWidthPx - left - right;
    const height = (down as Partial<Record<string, number>>)[anchor.relFromV];
    const [h, v] = [alignOf("H"), height === undefined ? 0 : alignOf("V")];
    if (!h && !v && !beside) continue;
    if (h) anchor.offsetXPx = round2((width - b.widthPx) * h);
    if (v) anchor.offsetYPx = round2((height! - b.heightPx) * v);
    if (beside) {
      const fromLeft: Partial<Record<string, number>> = { page: -left, leftMargin: -left, rightMargin: s.pageWidthPx - left - right };
      anchor.offsetXPx = round2(anchor.offsetXPx + (fromLeft[anchor.relFromH] ?? 0));
      anchor.relFromH = "column";
      const fromTop = ({ page: 0, topMargin: 0, margin: top } as Partial<Record<string, number>>)[anchor.relFromV];
      const isFirst = !blocks.slice(0, blocks.indexOf(b)).some((o) => (o.kind !== "image" && o.kind !== "shape") || !o.anchor);
      if (anchor.relFromV === "line") anchor.relFromV = "paragraph";
      else if (fromTop !== undefined && inHeader && isFirst && s.headerDistancePx !== undefined) {
        anchor.offsetYPx = round2(anchor.offsetYPx + fromTop - s.headerDistancePx);
        anchor.relFromV = "paragraph";
      }
    }
    b.carried = { ...carried, [SETTLED]: `${anchor.offsetXPx},${anchor.offsetYPx}` };
  }
}
/** Where one that text runs beside stands. */
function besideAnchor(xml: string): NonNullable<ImageBlock["anchor"]> | undefined {
  const read = rootEl(parseXml(xml, "document.xml"), "wp:anchor");
  if (!read) return undefined;
  const [h, v] = [el(read, "wp:positionH"), el(read, "wp:positionV")];
  return { behind: false, offsetXPx: round2(emuToPx(posOffsetEmu(h))), offsetYPx: round2(emuToPx(posOffsetEmu(v))), relFromH: relFromH(h), relFromV: relFromV(v), z: numAttr(read, "relativeHeight") ?? 0 };
}

/** The anchor as it was read, if the block still stands so. */
export function anchorAsRead(b: ImageBlock | ShapeBlock): XmlNode | undefined {
  const xml = b.carried?.["wp:anchor"];
  if (typeof xml !== "string" || b.carried!["wp:align"] !== b.align) return undefined;
  let anchor: XmlNode | undefined;
  try {
    anchor = rootEl(parseXml(xml, "document.xml"), "wp:anchor");
  } catch {
    return undefined;
  }
  if (!anchor) return undefined;
  const { wrap, float } = parseAnchorProps(anchor);
  const now = b.anchor;
  const settled = b.carried![SETTLED]?.split(",").map(Number);
  if (float && settled) [float.offsetXEmu, float.offsetYEmu] = [settled[0]! * 9525, settled[1]! * 9525];
  if (!float) return (now ? settled?.[0] === now.offsetXPx && settled[1] === now.offsetYPx : true) && (b.wrap ?? "block") === wrap ? anchor : undefined;
  const same = now && now.behind === float.behind && now.relFromH === float.relFromH && now.relFromV === float.relFromV && now.offsetXPx === round2(emuToPx(float.offsetXEmu)) && now.offsetYPx === round2(emuToPx(float.offsetYEmu));
  return same ? anchor : undefined;
}

/** wp:positionH|V → wp:posOffset (EMU, signed). Absent/non-numeric → 0.
 *  Word wraps wp14 *percentage* positioning in `mc:AlternateContent`, which pushes
 *  the absolute `wp:posOffset` down into `mc:Fallback` — no longer a direct child.
 *  We don't model the percentage (the mc:Choice), so recover the fallback absolute
 *  by descending; within a `wp:positionH|V` the only nested posOffset IS the
 *  fallback, so the deep search is unambiguous. Without this the offset read as 0
 *  and a percent-positioned float snapped to the top-left of its reference. */
function posOffsetEmu(pos: XmlNode | undefined): number {
  if (!pos) return 0;
  const off = el(pos, "wp:posOffset") ?? findDeep(pos, "wp:posOffset");
  const n = off ? Number(textOf(off).trim()) : NaN;
  return Number.isFinite(n) ? n : 0;
}

const REL_FROM_H = new Set(["page", "margin", "column", "leftMargin", "rightMargin", "character"]);
const REL_FROM_V = new Set(["page", "margin", "paragraph", "line", "topMargin", "bottomMargin"]);

/** wp:positionH/@relativeFrom — OOXML default is "column". Unknown → "column". */
function relFromH(pos: XmlNode | undefined): NonNullable<Extract<IRInline, { kind: "image" }>["anchorFloat"]>["relFromH"] {
  const v = pos && attr(pos, "relativeFrom");
  return v && REL_FROM_H.has(v) ? (v as never) : "column";
}

/** wp:positionV/@relativeFrom — OOXML default is "paragraph". Unknown → "paragraph". */
function relFromV(pos: XmlNode | undefined): NonNullable<Extract<IRInline, { kind: "image" }>["anchorFloat"]>["relFromV"] {
  const v = pos && attr(pos, "relativeFrom");
  return v && REL_FROM_V.has(v) ? (v as never) : "paragraph";
}
