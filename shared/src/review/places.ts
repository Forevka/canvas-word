// Where a comment or bookmark was in text that is gone. Its anchor is only a position, and with the text
// that comes to nothing; when the same text is put back, by whomever, it is there again.
import { insertedBy, type MapPosition, type Op } from "../model/ops";
import type { Paragraph } from "../model/document";
import type { DocPosition } from "../model/position";
import { textOfRuns } from "../model/text";
import { isCollapsedAnchor, type CommentThread, type LostPlace, type LostPlaces, type ReviewAnchor } from "./model";
import { mapReviewAnchor } from "./rebase";

const NEAR = 8;
const ENOUGH = 3;
const MOST = 50;
const NONE: LostPlace[] = [];
type Side = "start" | "end";

/** Of text only this is kept: those who may not see the past can read comments. */
function sum(text: string): number {
  let h = 0x811c9dc5;
  for (let i = 0; i < text.length; i++) h = Math.imul(h ^ text.charCodeAt(i), 0x01000193);
  return h >>> 0;
}

function placeIn(text: string | undefined, place: LostPlace): LostPlace {
  const { offset } = place;
  if (text === undefined) return place;
  const [before, after] = [text.slice(Math.max(0, offset - NEAR), offset), text.slice(offset, offset + NEAR)];
  return { ...place, near: [before.length, sum(before), after.length, sum(after)] };
}

/** Where that place is in `text`, nearest to where it was, and by how many characters it is known.
 *  Somebody else may have changed the text on one side of it since. */
function find(text: string, { offset, near, cut }: LostPlace): { at: number; known: number } | null {
  const from = Math.max(0, Math.min(offset, text.length));
  if (!near) return cut === undefined || cut === text.length ? { at: from, known: 0 } : null;
  const [before, sumBefore, after, sumAfter] = near;
  const left = (at: number): boolean => at >= before && at <= text.length && sum(text.slice(at - before, at)) === sumBefore;
  const right = (at: number): boolean => at >= 0 && at + after <= text.length && sum(text.slice(at, at + after)) === sumAfter;
  const sides = [{ fits: left, known: before, edge: 0 }, { fits: right, known: after, edge: text.length }].sort((a, b) => b.known - a.known);
  // The paragraph is the same one, so less is enough, or that nothing was on that side.
  const one = cut !== undefined ? sides.filter((s) => s.known >= ENOUGH) : sides.map((s) => (s.known > 0 ? s : { ...s, fits: (at: number) => at === s.edge }));
  for (const { fits, known } of [{ fits: (at: number) => left(at) && right(at), known: before + after }, ...one]) {
    for (let away = 0; away <= text.length; away++) {
      if (fits(from - away)) return { at: from - away, known };
      if (fits(from + away)) return { at: from + away, known };
    }
  }
  return null;
}

const brought = new WeakMap<Op, Map<string, Paragraph>>();
/** The paragraphs that an op holds, in tables and notes too. */
function paragraphsIn(op: Op): Map<string, Paragraph> {
  const known = brought.get(op);
  if (known) return known;
  const found = new Map<string, Paragraph>();
  const look = (v: unknown): void => {
    if (typeof v !== "object" || v === null) return;
    const p = v as Paragraph;
    if (p.kind === "paragraph" && Array.isArray(p.runs)) found.set(p.id, p);
    else Object.values(v).forEach(look);
  };
  look(op);
  brought.set(op, found);
  return found;
}

/** The stretch of a paragraph that an op takes out. */
const cutBy = (op: Op): { blockId: string; start: number; end: number } | null =>
  op.type === "deleteRange" ? op : op.type === "setRuns" && op.range && textOfRuns(op.runs) === "" ? { blockId: op.blockId, ...op.range } : null;

function lostBy(side: Side, from: DocPosition, to: DocPosition, point: boolean, op: Op, inverse: Op | undefined): LostPlace | null {
  const cut = cutBy(op);
  if (cut) {
    if (cut.blockId !== from.blockId) return null;
    const { offset } = from; // of the first or behind the last character
    const within = point ? cut.start < offset && offset < cut.end : side === "start" ? cut.start <= offset && offset < cut.end : cut.start < offset && offset <= cut.end;
    return within ? placeIn(inverse?.type === "insertRuns" ? textOfRuns(inverse.runs) : undefined, { block: cut.blockId, cut: cut.end - cut.start, offset: offset - cut.start }) : null;
  }
  if (op.type === "mergeParagraphs") {
    // Where they are joined, there is no telling any more which one it was in.
    const seam = op.second?.offset ?? (inverse?.type === "splitParagraph" ? inverse.at.offset : undefined);
    return to.blockId === op.firstBlockId && to.offset === seam ? { block: from.blockId, cut: 0, offset: 0 } : null;
  }
  if (from.blockId === to.blockId || op.type === "splitParagraph") return null;
  const was = inverse && paragraphsIn(inverse).get(from.blockId);
  return placeIn(was && textOfRuns(was.runs), { block: from.blockId, offset: from.offset });
}

/** The place that is there again, and which one of those lost it is. */
function backIn(op: Op, at: DocPosition, lost: readonly LostPlace[]): { at: DocPosition; i: number } | null {
  const text = op.type === "insertRuns" && op.back && op.at.blockId === at.blockId ? textOfRuns(op.runs) : undefined;
  for (let i = lost.length - 1; i >= 0; i--) {
    const place = lost[i]!;
    if (place.cut === undefined) {
      const p = paragraphsIn(op).get(place.block);
      const now = p && textOfRuns(p.runs);
      if (now !== undefined) return { at: { blockId: place.block, offset: find(now, place)?.at ?? Math.min(place.offset, now.length) }, i };
    } else if (text !== undefined && op.type === "insertRuns") {
      const found = find(text, place);
      // The further away, the more it takes to know it by.
      if (found && (Math.abs(op.at.offset - at.offset) <= found.known || found.known >= NEAR)) return { at: { blockId: at.blockId, offset: op.at.offset + found.at }, i };
    }
  }
  return null;
}

interface Placed {
  anchor: ReviewAnchor;
  lost?: LostPlaces;
}

/** Through ONE op. `mapped` is where the text that is still there takes it. */
export function mapPlace(t: Placed, mapPosition: MapPosition, mapped = mapReviewAnchor(t.anchor, mapPosition)): Placed {
  let { start, end } = mapped;
  const { op, inverse } = mapPosition.edit ?? {};
  const lost: Record<Side, LostPlace[]> = { start: t.lost?.start ?? NONE, end: t.lost?.end ?? NONE };
  if (op && op.type !== "insertText") {
    const point = isCollapsedAnchor(t.anchor);
    // Where a paragraph is divided right there, it goes to the half that its text is or was in.
    if (op.type === "splitParagraph") {
      const half = (side: Side, to: DocPosition): DocPosition => {
        const p = t.anchor[side];
        if (op.at.blockId !== p.blockId || op.at.offset !== p.offset) return to;
        const place = lost[side].at(-1);
        if (place?.cut === 0) lost[side] = lost[side].slice(0, -1);
        const first = place?.cut !== undefined ? place.block === p.blockId : side === "end" && !point && p.offset > 0;
        return first ? p : { blockId: op.newBlockId, offset: 0 };
      };
      [start, end] = [half("start", start), half("end", end)];
    }
    // Of a table that is removed, only what isn't all in it has another place.
    if (op.type === "removeBlock" && !op.moved && inverse) {
      const within = paragraphsIn(inverse);
      const next = mapPosition({ blockId: op.blockId, offset: 0 });
      if (within.has(t.anchor.start.blockId) !== within.has(t.anchor.end.blockId)) {
        if (within.has(start.blockId)) start = next;
        if (within.has(end.blockId)) end = next;
      }
    }
    const back = { start: backIn(op, t.anchor.start, lost.start), end: backIn(op, t.anchor.end, lost.end) };
    // What is put back right behind it isn't part of it.
    const behind = insertedBy(op);
    const at = (p: DocPosition): boolean => !!behind && behind.at.blockId === p.blockId && behind.at.offset === p.offset;
    if (op.type === "insertRuns" && op.back && at(t.anchor.end)) {
      if (!point) end = t.anchor.end;
      else if (lost.start.length > 0 && lost.end.length === 0) start = end = t.anchor.end;
    }
    if (point && back.end && !back.start && at(t.anchor.start)) start = t.anchor.start;
    if (back.start) [start, lost.start] = [back.start.at, lost.start.slice(0, back.start.i)];
    if (back.end) [end, lost.end] = [back.end.at, lost.end.slice(0, back.end.i)];
    for (const side of ["start", "end"] as const) {
      if (back[side] || lost[side].length >= MOST) continue;
      const place = lostBy(side, t.anchor[side], side === "start" ? start : end, point, op, inverse);
      if (place) lost[side] = [...lost[side], place];
    }
    if (start.blockId === end.blockId && end.offset < start.offset) end = start;
  }
  const same = (["start", "end"] as const).every((side) => lost[side] === (t.lost?.[side] ?? NONE));
  if (same && start === t.anchor.start && end === t.anchor.end) return t;
  const left = { ...(lost.start.length > 0 ? { start: lost.start } : {}), ...(lost.end.length > 0 ? { end: lost.end } : {}) };
  return { anchor: { start, end }, ...(Object.keys(left).length > 0 ? { lost: left } : {}) };
}

export function mapThread(t: CommentThread, mapPosition: MapPosition): CommentThread {
  if (mapPosition.steps) return mapPosition.steps.reduce(mapThread, t);
  const placed = mapPlace(t, mapPosition);
  if (placed === t) return t;
  const { lost: _, ...rest } = t;
  return { ...rest, ...placed };
}
