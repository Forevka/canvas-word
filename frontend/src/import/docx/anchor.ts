// Where a picture or shape stands that isn't in the line of its text (wp:anchor).

import type { Block, Carried, ImageBlock, SectionProps, ShapeBlock } from "@cw/shared";
import { said } from "../../layout/standing";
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

/** Text only flows beside what stands at the left or right here. In Word it can be dragged anywhere, and
 *  the file then has a distance: the side is the one whose edge is nearer. */
export function toItsSide(b: Block, { pageWidthPx, marginPx, columns }: SectionProps): void {
  const xml = b.kind === "image" || b.kind === "shape" ? b.carried?.["wp:anchor"] : undefined;
  if ((b.kind !== "image" && b.kind !== "shape") || b.wrap !== "square" || typeof xml !== "string") return;
  const { from, offset } = said(xml, "H") ?? {};
  if (offset === undefined) return;
  const text = pageWidthPx - marginPx.left - marginPx.right;
  const each = columns ? (text - columns.gapPx * (columns.count - 1)) / columns.count : text;
  const widths = columns?.cols ?? Array.from({ length: columns?.count ?? 1 }, () => ({ widthPx: each, spaceAfterPx: columns?.gapPx ?? 0 }));
  let left = ({ page: -marginPx.left, leftMargin: -marginPx.left, rightMargin: text }[from as string] ?? 0) + offset;
  let i = 0;
  // From the edge of the page or the text: in which column is it?
  if (from !== "column") for (; i < widths.length - 1; i++) {
    const { widthPx, spaceAfterPx } = widths[i]!;
    if (left + b.widthPx / 2 < widthPx + spaceAfterPx / 2) break;
    left -= widthPx + spaceAfterPx;
  }
  const right = (widths[i]?.widthPx ?? text) - left - b.widthPx;
  b.align = Math.abs(left) > Math.abs(right) ? "right" : "left";
  b.carried = { ...b.carried, ...carriedAnchor(xml, b.align) };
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
  if (!float) return !now && (b.wrap ?? "block") === wrap ? anchor : undefined;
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
