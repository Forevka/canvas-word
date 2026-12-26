// Suggested changes of sections, page setup and breaks. Each is a structural record with the op
// and its inverse, which is what an older editor applies to reject it. Here rejecting takes back
// only what the suggestion changed, so that what others did to the section meanwhile stays.

import type { Document, Paragraph, ParaStyle, SectionPatch } from "../model/document";
import { applyOp, type Op, type SectionGeometry } from "../model/ops";
import type { DocPosition } from "../model/position";
import { blockById, blockIndexOf, textOfRuns } from "../model/text";
import { wireOps } from "../shareOps";
import type { StructuralChange, Suggestion } from "./model";

type Props = Record<string, unknown>;
const STARTS = ["pageBreakBefore", "columnBreakBefore"] as const;

/** Whether two values are the same. A store may give the keys back in another order. */
function same(a: unknown, b: unknown): boolean {
  if (typeof a !== "object" || typeof b !== "object" || !a || !b) return a === b;
  const [p, q] = [a as Props, b as Props];
  return Array.isArray(p) === Array.isArray(q) && [...new Set([...Object.keys(p), ...Object.keys(q)])].every((k) => same(p[k], q[k]));
}

/** What a record changed: the page setup of the last section, the break that a paragraph ends
 *  with, or whether it starts a page or column. */
interface Change {
  of: "page" | "end" | "start";
  from: Props | undefined;
  to: Props | undefined;
}
const flat = (b: ParaStyle["sectionBreak"]): Props | undefined => b && { ...b.props, type: b.type };
function changeOf({ op, inverse }: StructuralChange): Change | null {
  if (op.type === "setSectionProps" && inverse.type === "setSectionProps") {
    const from = { ...inverse.geometry };
    return { of: "page", from, to: { ...from, ...Object.fromEntries(Object.entries(op.geometry).filter(([, v]) => v !== undefined)) } };
  }
  if (op.type !== "setParaStyle" || inverse.type !== "setParaStyle") return null;
  const names = [...Object.keys(op.patch), ...(op.unset ?? [])];
  if (names.includes("sectionBreak")) return { of: "end", from: flat(inverse.patch.sectionBreak), to: flat(op.patch.sectionBreak) };
  return names.length > 0 && names.every((n) => (STARTS as readonly string[]).includes(n)) ? { of: "start", from: { ...inverse.patch }, to: { ...op.patch } } : null;
}
function opOf(of: Change["of"], blockId: string, value: Props | undefined): Op {
  if (of === "page") return { type: "setSectionProps", geometry: value as unknown as SectionGeometry };
  const { type, ...props } = value ?? {};
  const patch = of === "start" ? Object.fromEntries(STARTS.map((k) => [k, value?.[k]])) : { sectionBreak: value && ({ type, props: props as SectionPatch } as ParaStyle["sectionBreak"]) };
  return wireOps([{ type: "setParaStyle", blockId, patch }])[0]!;
}

/** `now` without what led from `from` to `to`; what is something else by now stays. */
function takenBack(now: Props | undefined, { from, to }: Change): Props | undefined {
  if (!from) return undefined; // it wasn't there
  if (!to) return now ?? from;
  if (!now) return undefined;
  const next = { ...now };
  for (const k of new Set([...Object.keys(from), ...Object.keys(to)])) {
    if (same(from[k], to[k]) || !same(now[k], to[k])) continue;
    if (from[k] === undefined) delete next[k];
    else next[k] = from[k];
  }
  return next;
}

/** The records for the part of an op that concerns pages: each with the place it hangs on. */
export function pageLayoutChanges(doc: Document, op: Op): { change: StructuralChange; at: DocPosition }[] {
  if (op.type === "setSectionProps") {
    const last = doc.blocks.map((b) => b.kind === "paragraph" && !!b.style.sectionBreak).lastIndexOf(true);
    const blockId = (doc.blocks[last + 1] ?? doc.blocks[last])?.id;
    if (!blockId) return [];
    const change = { op, inverse: applyOp(doc, op).inverse, blockId };
    const { from, to } = changeOf(change)!;
    return same(from, to) ? [] : [{ change, at: { blockId, offset: 0 } }];
  }
  const block = op.type === "setParaStyle" ? blockById(doc, op.blockId) : undefined;
  if (op.type !== "setParaStyle" || !block) return [];
  const changed = (["sectionBreak", ...STARTS] as const).filter((k) => (k in op.patch || op.unset?.includes(k)) && !same(op.patch[k] || undefined, block.style[k] || undefined));
  return [changed.filter((k) => k === "sectionBreak"), changed.filter((k) => k !== "sectionBreak")].filter((keys) => keys.length > 0).map((keys) => {
    const part = (style: Partial<ParaStyle>): Op => wireOps([{ type: "setParaStyle", blockId: block.id, patch: Object.fromEntries(keys.map((k) => [k, style[k]])) }])[0]!;
    // The end of a paragraph takes the break along when the paragraph is divided or joined.
    const offset = keys[0] === "sectionBreak" ? textOfRuns(block.runs).length : 0;
    return { change: { op: part(op.patch), inverse: part(block.style), blockId: block.id }, at: { blockId: block.id, offset } };
  });
}

/** Whether it changes sections, page setup or breaks, or moves a page. */
export const isPageLayout = (s: Suggestion): boolean => !!s.structural && (("moved" in s.structural.op && !!s.structural.op.moved) || changeOf(s.structural) !== null);

/** The paragraph that has the end of the one that a record is about: of those that had it, the
 *  last in the document. */
export const endOf = (doc: Document, { blockId, ends = [] }: StructuralChange): string =>
  ends.reduce((last, id) => (blockIndexOf(doc, id) > blockIndexOf(doc, last) ? id : last), blockId);

/** The paragraph that a record's break is at now: when a paragraph is divided or joined, its
 *  end, where the anchor is, takes the break along. */
function holderOf(doc: Document, s: Suggestion, { of, to }: Change): Paragraph | undefined {
  const own = blockById(doc, s.structural!.blockId);
  if (of === "start") return own;
  if (!to) return blockById(doc, endOf(doc, s.structural!));
  const moved = blockById(doc, s.anchor.start.blockId);
  const [here, there] = [flat(own?.style.sectionBreak), flat(moved?.style.sectionBreak)];
  return there && !same(here, to) && (same(there, to) || (own && !here)) ? moved : own;
}

/** Whether such a record still concerns anything in the document; undefined for any other. */
export function pageLayoutStays(doc: Document, s: Suggestion): boolean | undefined {
  const change = s.structural && changeOf(s.structural);
  return change ? change.of === "page" || !!holderOf(doc, s, change) : undefined;
}

/** What rejects such a record; undefined for any other. */
export function pageLayoutRejectOps(doc: Document, s: Suggestion): Op[] | undefined {
  const change = s.structural && changeOf(s.structural);
  if (!change) return undefined;
  const holder = change.of === "page" ? undefined : holderOf(doc, s, change);
  if (change.of !== "page" && !holder) return [];
  const now = !holder ? changeOf({ ...s.structural!, inverse: applyOp(doc, s.structural!.op).inverse })!.from
    : change.of === "end" ? flat(holder.style.sectionBreak) : { ...holder.style };
  const next = takenBack(now, change);
  return same(next, now) ? [] : [opOf(change.of, holder?.id ?? "", next)];
}

/** A later record of the same thing, after `gone` was rejected, which gave `doc`: what that had
 *  set is not what rejecting this one goes back to. The same record if it doesn't matter to it. */
export function withoutRejected(doc: Document, later: Suggestion, gone: Suggestion): Suggestion {
  const [a, b] = [gone.structural && changeOf(gone.structural), later.structural && changeOf(later.structural)];
  if (!a || !b || a.of !== b.of) return later;
  const together = gone.structural!.blockId === later.structural!.blockId || (a.of === "end" && gone.anchor.start.blockId === later.anchor.start.blockId);
  if (a.of !== "page" && !together) return later;
  const both = a.from && a.to;
  // To join paragraphs only moves the break.
  if (!a.from && [later.structural!.blockId, later.anchor.start.blockId].some((id) => blockById(doc, id)?.style.sectionBreak)) return later;
  const from = both && b.from ? takenBack(b.from, a) : same(b.from, a.to) ? a.from : b.from;
  if (same(from, b.from)) return later;
  const to = both && b.to ? takenBack(b.to, a) : b.to;
  const { blockId } = later.structural!;
  return { ...later, structural: { ...later.structural!, op: opOf(b.of, blockId, to), inverse: opOf(b.of, blockId, from) } };
}
