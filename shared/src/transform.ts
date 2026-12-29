// Operational transform — rewriting an op so it can be applied after one it did not
// know about.
//
// transformOp(a, b, side) takes two ops made against the same document and returns
// `a` as it must be applied AFTER `b`. transformOps does the same for two sequences.
//
// Clients converge because they all apply the server's log in the server's order
// (see frontend SyncClient), not because of any symmetry here. What this module
// decides is how well an edit keeps its intent, and above all that text somebody
// typed is not lost because somebody else split, merged or restyled the paragraph.
//
//   text in a paragraph       follows offsets, splits and merges
//   setRuns (restyling)       replays concurrent typing onto the runs it writes
//   styles                    each on its own; one that is only taken away if unused gives way
//   rows, columns, blocks     indexes shift past concurrent inserts and removals
//   the setup of a section    each property for itself
//   rows that carry text      get what others did in them (transformTables.ts)
//   everything else           the later write to the same thing wins
//   a restored version        nothing is taken from text it has replaced (transformRestored.ts)
//
// An op whose target is gone becomes [] where that is known here, and otherwise
// does nothing when applied (tryApplyEdit).
//
// `side` breaks ties. At the same position, "left" stays put and "right" moves past, but text
// that continues what its author typed right before it stays with that (`continues`);
// writing the same thing, "right" wins and "left" is dropped. An op being rebased
// onto an already-ordered one is "right". Applying two ops in either order must give
// the same document (transform.fuzz.test.ts): sequences are transformed pair by pair,
// so an inconsistent pair would misplace every edit after it.

import type { Block, Document, Paragraph, ParaStyle, Run } from "./model/document";
import { applyOp, insertedBy, pastRange, sliceRuns, type MapPosition, type MergedParagraph, type Op } from "./model/ops";
import type { DocPosition } from "./model/position";
import { restyleSheet } from "./model/styleOps";
import { isHiddenBookmark } from "./captions";
import { noteOf } from "./model/marks";
import { mapPlace } from "./review/places";
import { textOfRuns } from "./model/text";
import { sparing } from "./transformRestored";
import { edited, transformTables } from "./transformTables";

export type Side = "left" | "right";
type OpOf<T extends Op["type"]> = Extract<Op, { type: T }>;

const lengthOf = (runs: Run[]): number => textOfRuns(runs).length;

/** Where a position ends up after `b`; null if its paragraph was removed. */
function shiftPos(p: DocPosition, b: Op, side: Side): DocPosition | null {
  const { blockId, offset } = p;
  const ins = insertedBy(b);
  if (ins) {
    if (ins.at.blockId !== blockId) return p;
    const moves = ins.at.offset < offset || (ins.at.offset === offset && side === "right");
    return moves ? { blockId, offset: offset + ins.length } : p;
  }
  switch (b.type) {
    case "deleteRange":
      if (b.blockId !== blockId || offset <= b.start) return p;
      return { blockId, offset: offset >= b.end ? offset - (b.end - b.start) : b.start };
    case "splitParagraph":
      if (b.at.blockId !== blockId || offset <= b.at.offset) return p;
      return { blockId: b.newBlockId, offset: offset - b.at.offset };
    case "mergeParagraphs":
      if (b.second?.blockId !== blockId) return p;
      return { blockId: b.firstBlockId, offset: b.second.offset + offset };
    case "removeBlock":
      return b.blockId === blockId && !b.moved ? null : p;
    case "setTableRow":
      return (b.change?.texts ?? []).reduce<DocPosition | null>((at, text) => at && shiftPos(at, text, side), p);
    case "setRuns": // the number of a note can become longer
      return b.range && b.blockId === blockId ? { blockId, offset: pastRange(offset, b.range, lengthOf(b.runs)) } : p;
    default:
      return p;
  }
}

function transformDelete(a: OpOf<"deleteRange">, b: Op, side: Side): Op[] {
  // Text typed inside the range survives: delete around it. The later part goes
  // first so that applying it does not move the earlier one.
  const ins = insertedBy(b);
  if (ins && ins.at.blockId === a.blockId && a.start < ins.at.offset && ins.at.offset < a.end) {
    const end = ins.at.offset + ins.length;
    return [
      { ...a, start: end, end: a.end + ins.length },
      { ...a, end: ins.at.offset },
    ];
  }
  if (b.type === "splitParagraph" && b.at.blockId === a.blockId && a.start < b.at.offset && b.at.offset < a.end) {
    return [
      { ...a, blockId: b.newBlockId, start: 0, end: a.end - b.at.offset },
      { ...a, end: b.at.offset },
    ];
  }
  // A range that starts exactly at a split lies wholly in the new paragraph.
  const s = shiftPos({ blockId: a.blockId, offset: a.start }, b, "right");
  const e = shiftPos({ blockId: a.blockId, offset: a.end }, b, "left");
  if (!s || !e) return [];
  const start = s.blockId === e.blockId ? s.offset : 0;
  return start < e.offset ? [{ ...a, blockId: e.blockId, start, end: e.offset }] : [];
}

/** `runs` after an edit given in their own offsets; a split gives both halves. */
function editRuns(runs: Run[], edit: (blockId: string) => Op): Run[][] {
  const id = "runs";
  const only = { blocks: [{ kind: "paragraph", id, revision: 0, runs, style: {} }], section: {} } as unknown as Document;
  return (applyOp(only, edit(id)).doc.blocks as Paragraph[]).map((p) => p.runs);
}

/** A restyle carries the text it restyles, so whatever `b` did to that text has to be
 *  done to the runs as well, or the restyle would undo it. */
function transformSetRuns(a: OpOf<"setRuns">, b: Op, side: Side): Op[] {
  const whole = !a.range;
  const { start, end } = a.range ?? { start: 0, end: lengthOf(a.runs) };
  const at = (blockId: string, from: number, runs: Run[], to = from + lengthOf(runs)): Op => ({ type: "setRuns", blockId, runs, range: { start: from, end: to } });
  /** A place in the text as one in `runs`, which can be longer or shorter. */
  const within = (offset: number): number => (whole ? offset : pastRange(offset, { start, end }, lengthOf(a.runs)) - start);

  if (b.type === "removeBlock") return b.blockId === a.blockId && !b.moved ? [] : [a];
  if (b.type === "mergeParagraphs") {
    if (!b.second) return [a];
    if (b.second.blockId === a.blockId) {
      const { offset, length } = b.second;
      return [{ ...a, blockId: b.firstBlockId, range: { start: offset + start, end: offset + (whole ? length : end) } }];
    }
    return b.firstBlockId === a.blockId && whole ? [{ ...a, range: { start: 0, end: b.second.offset } }] : [a];
  }
  const ins = insertedBy(b);
  if (ins) {
    if (ins.at.blockId !== a.blockId) return [a];
    const o = ins.at.offset;
    // Text that brings no style takes that of what is before it, or at the start what is after it. Not
    // of a range that gets another text, or that has the number of a note there.
    const edge = o === end ? a.runs.at(-1) : o === 0 && start === 0 ? a.runs[0] : undefined;
    const follows = b.type === "insertText" && !b.style && start < end && lengthOf(a.runs) === end - start && edge !== undefined && !noteOf(edge.style);
    if (whole || (start < o && o < end) || follows) {
      const runs = editRuns(a.runs, (blockId) => ({ ...(b as OpOf<"insertRuns">), at: { blockId, offset: within(o) } }))[0]!;
      return [{ ...a, runs, ...(whole ? {} : { range: { start, end: end + ins.length } }) }];
    }
    return o <= start ? [{ ...a, range: { start: start + ins.length, end: end + ins.length } }] : [a];
  }
  if (b.type === "deleteRange") {
    if (b.blockId !== a.blockId) return [a];
    const [from, to] = [Math.max(b.start, start), Math.min(b.end, whole ? Infinity : end)];
    const runs = from < to ? editRuns(a.runs, (blockId) => ({ type: "deleteRange", blockId, start: within(from), end: within(to) }))[0]! : a.runs;
    if (whole) return [{ ...a, runs }];
    const s = shiftPos({ blockId: a.blockId, offset: start }, b, "right")!.offset;
    const e = shiftPos({ blockId: a.blockId, offset: end }, b, "right")!.offset;
    return s < e ? [{ ...a, runs, range: { start: s, end: e } }] : [];
  }
  if (b.type === "splitParagraph") {
    if (b.at.blockId !== a.blockId) return [a];
    const o = b.at.offset;
    if (!whole && o >= end) return [a];
    if (!whole && o <= start) return [{ ...a, blockId: b.newBlockId, range: { start: start - o, end: end - o } }];
    const [head, tail] = editRuns(a.runs, (blockId) => ({ type: "splitParagraph", at: { blockId, offset: within(o) }, newBlockId: "tail" }));
    if (whole) return [{ ...a, runs: head! }, { ...a, blockId: b.newBlockId, runs: tail! }];
    return [at(a.blockId, start, head!, o), at(b.newBlockId, 0, tail!, end - o)];
  }
  if (b.type === "setRuns" && b.blockId === a.blockId) {
    if (!b.range) return side === "left" ? [] : [a];
    const past = (offset: number): number => pastRange(offset, b.range!, lengthOf(b.runs));
    if (side === "right") return [whole ? a : { ...a, range: { start: past(start), end: past(end) } }];
    // Keep what the other restyle does not cover.
    const piece = (from: number, to: number): Op[] => (from < to ? [at(a.blockId, past(from), sliceRuns(a.runs, within(from), within(to)), past(to))] : []);
    return [...piece(start, Math.min(end, b.range.start)), ...piece(Math.max(start, b.range.end), end)];
  }
  return [a];
}

/** The split that takes a merged paragraph back out. */
const unmerge = (firstBlockId: string, m: MergedParagraph): Op => ({
  type: "splitParagraph",
  at: { blockId: firstBlockId, offset: m.offset },
  newBlockId: m.blockId,
  newStyle: m.style,
  ...(m.sdtPath ? { newSdtPath: m.sdtPath } : {}),
});

/** Text typed exactly at the split point belongs to the first half. Of two splits at
 *  one point, the "right" one divides the second half. Two that make the same second half, as
 *  when both reject that paragraphs were joined, divide it once. */
function transformSplit(given: OpOf<"splitParagraph">, b: Op, side: Side): Op[] {
  if (b.type === "splitParagraph" && b.newBlockId === given.newBlockId) return [];
  const a = placed(given, b);
  if (b.type === "splitParagraph" && side === "right" && b.at.blockId === a.at.blockId && b.at.offset === a.at.offset) {
    return [{ ...a, at: { blockId: b.newBlockId, offset: 0 } }];
  }
  const at = shiftPos(a.at, b, "right");
  if (!at) return [];
  if (b.type === "insertBlock" && b.moved && b.block.id === at.blockId) return [{ ...a, index: b.index }];
  // A section break set meanwhile stays at the end of the paragraph: with the second half only.
  if (b.type === "setParaStyle" && b.blockId === at.blockId && b.patch.sectionBreak && !a.newStyle) {
    return [{ ...a, at }, { type: "setParaStyle", blockId: b.blockId, patch: {}, unset: ["sectionBreak"] }];
  }
  return [{ ...a, at }];
}

type ParaStyleOp = OpOf<"setParaStyle">;
const setsBreak = (op: ParaStyleOp): boolean => "sectionBreak" in op.patch || op.unset?.includes("sectionBreak") === true;

/** The record of `under` with what `over` changes in it. */
function mergedBreak(under: ParaStyleOp, over: ParaStyleOp): NonNullable<ParaStyle["sectionBreak"]> {
  const [u, o] = [under.patch.sectionBreak!, over.patch.sectionBreak!];
  const changed = (k: string): boolean => over.breakChanges!.includes(k);
  const props = [...Object.entries(u.props ?? {}).filter(([k]) => !changed(k)), ...Object.entries(o.props ?? {}).filter(([k]) => changed(k))];
  return { type: changed("type") ? o.type : u.type, props: Object.fromEntries(props) };
}

/** The setup of the last section, likewise. */
function transformSectionProps(a: OpOf<"setSectionProps">, b: Op, side: Side): Op[] {
  if (b.type !== "setSectionProps") return [a];
  const [under, over] = side === "right" ? [b, a] : [a, b];
  if (!over.changes) return side === "right" ? [a] : [];
  const geometry = { ...under.geometry, ...Object.fromEntries(Object.entries(over.geometry).filter(([k]) => over.changes!.includes(k))) };
  const changes = side === "right" ? a.changes : a.changes?.filter((k) => !b.changes!.includes(k));
  return changes?.length === 0 ? [] : [{ ...a, geometry, ...(changes ? { changes } : {}) }];
}

function transformParaStyle(a: ParaStyleOp, b: Op, side: Side): Op[] {
  if (b.type === "removeBlock" && b.blockId === a.blockId && !b.moved) return [];
  if (b.type === "mergeParagraphs" && b.second?.blockId === a.blockId) return []; // the first one's style stays
  // Both halves were the paragraph being styled, unless the split chose a style.
  if (b.type === "splitParagraph" && b.at.blockId === a.blockId && !b.newStyle) {
    const { sectionBreak, ...patch } = a.patch;
    const head: Op = sectionBreak ? { ...a, patch, unset: [...(a.unset ?? []), "sectionBreak"] } : a;
    return [head, { ...a, blockId: b.newBlockId }];
  }
  if (b.type === "setParaStyle" && b.blockId === a.blockId) {
    const taken = new Set<string>(side === "left" ? [...Object.keys(b.patch), ...(b.unset ?? [])] : []);
    if (setsBreak(a) && setsBreak(b)) {
      const [mine, theirs] = [a.patch.sectionBreak, b.patch.sectionBreak];
      const [under, over] = side === "right" ? [b, a] : [a, b];
      if (mine && theirs && over.breakChanges) {
        const breakChanges = side === "right" ? a.breakChanges : a.breakChanges?.filter((k) => !b.breakChanges!.includes(k));
        a = { ...a, patch: { ...a.patch, sectionBreak: mergedBreak(under, over) }, ...(breakChanges ? { breakChanges } : {}) };
        if (breakChanges?.length !== 0) taken.delete("sectionBreak");
      } else if (mine && !theirs && a.breakChanges) taken.add("sectionBreak"); // the section is gone
      else if (theirs && !mine && b.breakChanges) taken.delete("sectionBreak");
    }
    if (taken.size === 0) return [a];
    const patch = Object.fromEntries(Object.entries(a.patch).filter(([k]) => !taken.has(k)));
    const unset = a.unset?.filter((k) => !taken.has(k));
    if (Object.keys(patch).length === 0 && !unset?.length) return [];
    return [{ ...a, patch, ...(unset ? { unset } : {}) }];
  }
  return [a];
}

function transformMerge(a: OpOf<"mergeParagraphs">, b: Op, side: Side): Op[] {
  if (!a.second) return [a];
  const second = a.second;
  if (b.type === "removeBlock") return !b.moved && (b.blockId === a.firstBlockId || b.blockId === second.blockId) ? [] : [a];
  if (b.type === "mergeParagraphs" && b.second?.blockId === second.blockId) {
    if (side === "right" || b.firstBlockId === a.firstBlockId) return []; // it has been merged already
    // Into another paragraph, but ours was first: take it back out and merge it here.
    return [unmerge(b.firstBlockId, b.second), a];
  }
  if (b.type === "mergeParagraphs" && b.second?.blockId === a.firstBlockId && b.firstBlockId === second.blockId) {
    // The same two the other way round: who made `a` saw them in another order.
    return side === "right" ? [] : [unmerge(b.firstBlockId, b.second), a];
  }
  if (b.type === "mergeParagraphs" && b.second && b.firstBlockId === a.firstBlockId) {
    // Both append to one paragraph: the "left" text comes first.
    const theirs = b.second;
    if (side === "right") return [{ ...a, second: { ...second, offset: second.offset + theirs.length } }];
    return [
      unmerge(b.firstBlockId, theirs),
      a,
      { ...b, second: { ...theirs, offset: theirs.offset + second.length } },
    ];
  }
  // The seam sits at the very end of the first paragraph, wherever that goes.
  let seam = shiftPos({ blockId: a.firstBlockId, offset: second.offset }, b, "right")!;
  if (b.type === "splitParagraph" && b.at.blockId === a.firstBlockId) {
    seam = { blockId: b.newBlockId, offset: second.offset - b.at.offset };
  } else if (b.type === "setRuns" && !b.range && b.blockId === a.firstBlockId) {
    seam = { ...seam, offset: lengthOf(b.runs) };
  }
  // And the second paragraph has whatever text it has by now.
  let length = second.length;
  if (b.type === "splitParagraph" && b.at.blockId === second.blockId) length = b.at.offset;
  else if (b.type === "setRuns" && !b.range && b.blockId === second.blockId) length = lengthOf(b.runs);
  else if (b.type === "mergeParagraphs" && b.firstBlockId === second.blockId) length += b.second?.length ?? 0;
  else if (b.type !== "mergeParagraphs") length = shiftPos({ blockId: second.blockId, offset: length }, b, "right")!.offset;
  return [{ ...a, firstBlockId: seam.blockId, second: { ...second, offset: seam.offset, length } }];
}

/** `a` with the place of its block (`index`, where it is known) as it is after `b`. */
function placed<T extends OpOf<"removeBlock" | "splitParagraph">>(a: T, b: Op): T {
  if (a.index === undefined) return a;
  const by = b.type === "insertBlock" && (b.where ?? "body") === "body" && b.index <= a.index ? 1
    : (b.type === "removeBlock" || b.type === "splitParagraph") && b.index !== undefined && b.index < a.index ? (b.type === "removeBlock" ? -1 : 1) : 0;
  return by ? { ...a, index: a.index + by } : a;
}

function transformRemove(a: OpOf<"removeBlock">, b: Op): Op[] {
  switch (b.type) {
    case "removeBlock": // deleting it goes before moving it
      return b.blockId === a.blockId && (a.moved || !b.moved) ? [] : [placed(a, b)];
    case "splitParagraph": // both halves of what was to be removed
      return b.at.blockId === a.blockId ? [a, { ...a, blockId: b.newBlockId }] : [placed(a, b)];
    case "mergeParagraphs": {
      if (!b.second) return [a];
      const { blockId, offset, length } = b.second;
      // Joined with another one, it isn't moved: the op that puts it in hasn't got all its text.
      if (a.moved) return blockId === a.blockId || b.firstBlockId === a.blockId ? [] : [a];
      // Only the text that came from the removed paragraph goes.
      if (blockId === a.blockId) {
        return length > 0 ? [{ type: "deleteRange", blockId: b.firstBlockId, start: offset, end: offset + length }] : [];
      }
      if (b.firstBlockId === a.blockId) {
        return [unmerge(a.blockId, b.second), a];
      }
      return [a];
    }
    default:
      return [placed(a, b)];
  }
}

/** Shift an index past an insertion or removal at `at`; null if it was removed. */
const shiftIndex = (i: number, at: number, inserted: boolean, side: Side): number | null =>
  inserted ? (at < i || (at === i && side === "right") ? i + 1 : i) : at < i ? i - 1 : at === i ? null : i;

function transformRowOp(a: OpOf<"insertTableRow" | "removeTableRow" | "setTableRow" | "setRowHeight">, b: Op, side: Side): Op[] {
  if ((b.type !== "insertTableRow" && b.type !== "removeTableRow") || b.tableId !== a.tableId) return [a];
  const adding = a.type === "insertTableRow";
  // An op on an existing row always moves with it; only insertions can tie.
  const i = shiftIndex(a.rowIndex, b.rowIndex, b.type === "insertTableRow", adding ? side : "right");
  if (i === null) return adding ? [a] : [];
  return [{ ...a, rowIndex: i }];
}

function transformColumnOp(a: OpOf<"insertTableColumn" | "removeTableColumn">, b: Op, side: Side): Op[] {
  if ((b.type !== "insertTableColumn" && b.type !== "removeTableColumn") || b.tableId !== a.tableId) return [a];
  const adding = a.type === "insertTableColumn";
  const i = shiftIndex(a.colIndex, b.colIndex, b.type === "insertTableColumn", adding ? side : "right");
  if (i === null) return adding ? [a] : [];
  return [{ ...a, colIndex: i }];
}

/** A bookmark set on text that has moved meanwhile, as rebaseBookmarks moves it. */
function transformBookmark(a: OpOf<"setBookmark">, b: Op): Op[] {
  if (!a.range) return [a];
  const start = mapPositionThrough(a.range.start, [b]);
  if (a.range.whole) {
    return [{ ...a, range: { start: { blockId: start.blockId, offset: 0 }, end: mapPositionThrough(a.range.end, [b]), whole: true } }];
  }
  const hidden = isHiddenBookmark(a.name) && a.range.end.offset > (a.range.end.blockId === a.range.start.blockId ? a.range.start.offset : 0);
  const end = hidden ? (shiftPos(a.range.end, b, "left") ?? a.range.end) : mapPositionThrough(a.range.end, [b]);
  const { lost: was, ...rest } = a.range;
  const { anchor, lost } = mapPlace({ anchor: rest, ...(was ? { lost: was } : {}) }, mappersOf([b])[0]!, { start, end });
  return [{ ...a, range: { ...rest, start: anchor.start, end: anchor.end, ...(lost ? { lost } : {}) } }];
}

const contentOf = (b: Block): string =>
  JSON.stringify({ ...b, id: "", revision: 0 }, (_, v: unknown) =>
    v && typeof v === "object" && !Array.isArray(v) ? Object.fromEntries(Object.entries(v).sort(([a], [b]) => (a < b ? -1 : 1))) : v);
/** Whether two blocks are the same but for their ids. */
export const sameContent = (a: Block, b: Block): boolean => contentOf(a) === contentOf(b);

const isListEntry = (b: Block): boolean => b.kind === "paragraph" && (b.style.tocEntry !== undefined || b.style.namedStyle === "tocTitle");

/** A block on its way to another place, after what somebody else did in it. Null if they did
 *  something else. */
function transformMoved(a: OpOf<"insertBlock">, b: Op, side: Side): Op[] | null {
  const { id } = a.block;
  if (b.type === "removeBlock") return b.blockId === id && !b.moved ? [] : null;
  // Two who move the same block: it goes where the later one puts it.
  if (b.type === "insertBlock") return b.moved && b.block.id === id ? (side === "right" ? [{ type: "removeBlock", blockId: id, moved: true, index: b.index }, a] : []) : null;
  if (b.type === "mergeParagraphs" && b.second && (b.firstBlockId === id || b.second.blockId === id)) return [];
  if (b.type === "splitParagraph" && b.at.blockId === id) {
    const halves = applyOp({ blocks: [a.block], section: {} } as unknown as Document, b).doc.blocks;
    return halves.map((block, i) => ({ ...a, index: a.index + i, block, ...(i > 0 && a.after !== undefined ? { after: id } : {}) }));
  }
  const block = edited(a.block, b);
  return block === a.block ? null : [{ ...a, block }];
}

/** Two that put in the same block (an entry of the contents that both update, a page that
 *  both move) put it in once, where the first has it. If they differ, only an entry: the
 *  other block can have text that somebody has typed. The index goes by other insertions
 *  only; the neighbours say more, see placeBlocks. */
function transformInsertBlock(given: OpOf<"insertBlock">, b: Op, side: Side): Op[] {
  const moved = given.moved && transformMoved(given, b, side);
  if (moved) return moved;
  const by = (b.type === "removeBlock" || b.type === "splitParagraph") && b.index !== undefined && b.index < given.index && (given.where ?? "body") === "body" ? (b.type === "removeBlock" ? -1 : 1) : 0;
  const a = by ? { ...given, index: given.index + by } : given;
  const [parted, joined] = b.type === "splitParagraph" && !b.tailAfter ? [b.at.blockId, b.newBlockId] : b.type === "mergeParagraphs" && b.second ? [b.second.blockId, b.firstBlockId] : [];
  if (parted !== undefined && joined !== undefined && (a.after === parted || (a.before === parted && b.type === "mergeParagraphs"))) {
    // The blocks of a page that moves stay behind one another.
    if (a.moved && a.after === parted) return [{ ...a, after: joined }];
    // The other half may stand further up or down, so the other neighbour tells more.
    const { after, before, ...rest } = a;
    const other = after === parted ? before : after;
    if (other === undefined) return [{ ...rest, after: joined }];
    return [after === parted ? { ...rest, before: other } : { ...rest, after: other }];
  }
  if (b.type !== "insertBlock") return [a];
  const together = (b.where ?? "body") === (a.where ?? "body");
  if (a.block.id === b.block.id) {
    const same = sameContent(a.block, b.block);
    if (same || (isListEntry(a.block) && isListEntry(b.block))) {
      return side === "right" || (same && together && a.index === b.index) ? [] : [{ type: "removeBlock", blockId: b.block.id }, a];
    }
  }
  if (!together) return [a];
  const next = { ...a, index: shiftIndex(a.index, b.index, true, side)! };
  // One was put next to the block that the other moves: that one goes on without it.
  if ([a.after, a.before].includes(b.block.id) || [b.after, b.before].includes(a.block.id)) return [next];
  // Two between the same blocks: the "left" one comes first.
  if (side === "right" && a.after !== undefined && a.after === b.after) next.after = b.block.id;
  if (side === "left" && a.before !== undefined && a.before === b.before) next.before = b.block.id;
  return [next];
}

/** Styles, one at a time or, from an older editor, all at once. Taking one away because
 *  nobody uses it gives way to whoever sets it meanwhile. */
function transformStyles(a: OpOf<"setStyle" | "setDefaultStyle" | "setStylesheet">, b: Op, side: Side): Op[] {
  if (b.type !== "setStyle" && b.type !== "setDefaultStyle" && b.type !== "setStylesheet") return [a];
  const id = a.type === "setStyle" ? a.id : undefined;
  if (a.type === "setStyle" && a.unused) {
    return (b.type === "setStyle" && b.id === id && b.style) || (b.type === "setStylesheet" && b.stylesheet.styles.some((s) => s.id === id)) ? [] : [a];
  }
  if (side === "right" || (b.type === "setStyle" && b.unused)) return [a];
  if (b.type === "setStylesheet") return [];
  if (a.type === "setStylesheet") return [{ ...a, stylesheet: restyleSheet(a.stylesheet, b) }];
  return a.type === b.type && a.id === b.id ? [] : a.type === "setDefaultStyle" && b.type === "setDefaultStyle" ? [] : [a];
}

/** What an op replaces as a whole, for ops that do. */
function slotOf(op: Op): string | null {
  switch (op.type) {
    case "setEquation":
    case "setEquationAlign":
    case "setEquationScale":
    case "setCustomBlockData":
    case "setTableColFractions":
    case "setTableWidthMode":
    case "setTablePreferredWidth":
    case "setTableAlign":
      return op.blockId;
    case "setRowHeight":
      return `${op.tableId}:${op.rowIndex}`;
    case "setTableStyleRef":
      return op.tableId;
    case "setListDefinition":
      return op.listId;
    case "setSectionBand":
      return op.band;
    case "setFootnote":
    case "setEndnote":
      return op.noteId;
    case "setSdtProps":
    case "setField":
      return op.id;
    case "setSource":
      return op.tag;
    case "setBookmark":
      return op.name;
    case "setTableStyleSheet":
    case "setCitationSettings":
    case "setTocInstruction":
    case "setWatermark":
    case "setWordGoal":
    case "setDocument":
      return "";
    case "setTocList":
      return op.tocId;
    default:
      return null;
  }
}

/** Runs without text in the place of a range delete it. */
const asDelete = (op: Op): OpOf<"deleteRange"> | null =>
  op.type === "setRuns" && op.range && lengthOf(op.runs) === 0 ? { type: "deleteRange", blockId: op.blockId, ...op.range } : null;

/** Transform `a` to apply after `b`. Returns 0+ ops, to be applied in order. */
export function transformOp(a: Op, b: Op, side: Side): Op[] {
  const [gone, removed] = [asDelete(a), asDelete(b)];
  if (removed) return transformOp(a, removed, side);
  if (gone) return (transformDelete(gone, b, side) as OpOf<"deleteRange">[]).map(({ blockId, start, end }) => ({ type: "setRuns", blockId, runs: [], range: { start, end } }));
  if (side === "left" && a.type === b.type) {
    const slot = slotOf(a);
    // A source that is only sent along takes the place of none.
    const yields = a.type === "setSource" && b.type === "setSource" && a.source && !a.lost && b.lost;
    if (slot !== null && slot === slotOf(b) && !yields) return [];
  }
  const inTable = transformTables(a, b, side);
  if (inTable) return inTable;
  switch (a.type) {
    case "splitParagraph":
      return transformSplit(a, b, side);
    case "setParaStyle":
      return transformParaStyle(a, b, side);
    case "setSectionProps":
      return transformSectionProps(a, b, side);
    case "setImageProps":
    case "setShapeProps":
    case "setTableProps": {
      if (side === "right" || b.type !== a.type || b.blockId !== a.blockId) return [a];
      const patch = Object.fromEntries(Object.entries(a.patch).filter(([k]) => !(k in b.patch)));
      return Object.keys(patch).length > 0 ? [{ ...a, patch } as Op] : [];
    }
    case "insertText":
    case "insertRuns": {
      const theirs = (b.type === "insertText" || b.type === "insertRuns") && b.continues === true;
      const at = shiftPos(a.at, b, (a.continues === true) === theirs ? side : theirs ? "right" : "left");
      return at ? [at === a.at ? a : { ...a, at }] : [];
    }
    case "deleteRange":
      return transformDelete(a, b, side);
    case "setRuns":
      return transformSetRuns(a, b, side);
    case "mergeParagraphs":
      return transformMerge(a, b, side);
    case "setBookmark":
      return transformBookmark(a, b);
    case "setStyle":
    case "setDefaultStyle":
    case "setStylesheet":
      return transformStyles(a, b, side);
    case "removeBlock":
      return transformRemove(a, b);
    case "insertBlock":
      return transformInsertBlock(a, b, side);
    case "insertTableRow":
    case "removeTableRow":
    case "setTableRow":
    case "setRowHeight":
      return transformRowOp(a, b, side);
    case "insertTableColumn":
    case "removeTableColumn":
      return transformColumnOp(a, b, side);
    default:
      return [a];
  }
}

/** Transform two sequences made against the same document past each other. Each op
 *  of a sequence builds on the ones before it, so the other side has to be carried
 *  through as well: `as[1]` meets `bs` as `as[0]` left it, not as `bs` was written.
 *  Returns [as after bs, bs after as]. */
export function transformBoth(as: readonly Op[], bs: readonly Op[], side: Side): [Op[], Op[]] {
  const [[left], right] = transformEdits([as], bs, side);
  return [left!, right];
}

/** The same for a sequence of edits that stay apart. Not one call for each: what a restored
 *  version takes from an edit depends on those before it. */
export function transformEdits(edits: readonly (readonly Op[])[], bs: readonly Op[], side: Side): [Op[][], Op[]] {
  const past = (as: readonly (readonly Op[])[], others: readonly Op[]): [Op[][], Op[]] => {
    let via = [...others];
    const moved = as.map((ops) => {
      const [left, rest] = pastEachOther(ops, via, side);
      via = rest;
      return left;
    });
    return [moved, via];
  };
  const both = past(edits, bs);
  if (!bs.some((b) => b.type === "setDocument" && b.replaced)) return both;
  let left: readonly (readonly Op[])[] = edits;
  for (const b of bs) left = past(b.type === "setDocument" && b.replaced ? left.map(sparing(b.doc, b.replaced, b.kept)) : left, [b])[0];
  return [left.map((ops) => [...ops]), both[1]];
}

function pastEachOther(as: readonly Op[], bs: readonly Op[], side: Side): [Op[], Op[]] {
  const other: Side = side === "left" ? "right" : "left";
  const outA: Op[] = [];
  let restB: readonly Op[] = bs;
  for (const a of as) {
    let curA: Op[] = [a];
    const nextB: Op[] = [];
    for (const b of restB) {
      const [a2, b2]: [Op[], Op[]] =
        curA.length === 1
          ? [transformOp(curA[0]!, b, side), transformOp(b, curA[0]!, other)]
          : pastEachOther(curA, [b], side);
      curA = a2;
      nextB.push(...b2);
    }
    outA.push(...curA);
    restB = nextB;
  }
  return [outA, [...restB]];
}

/** Where a stored position (a comment's anchor) is after `ops`, matching the
 *  mapPosition that applying them gives. One whose paragraph was removed is returned
 *  as it was. */
export function mapPositionThrough(p: DocPosition, ops: readonly Op[]): DocPosition {
  return ops.reduce((pos, op) => {
    if (op.type === "splitParagraph" && op.at.blockId === pos.blockId && op.at.offset === pos.offset) {
      return { blockId: op.newBlockId, offset: 0 };
    }
    return shiftPos(pos, op, "right") ?? pos;
  }, p);
}

/** The same, one op at a time, for what has to look at each step (mapReviewAnchor). */
export const mappersOf = (ops: readonly Op[]): MapPosition[] => ops.map((op) => {
  const inserted = insertedBy(op);
  const texts = op.type === "setTableRow" ? op.change?.texts : undefined;
  return Object.assign((p: DocPosition) => mapPositionThrough(p, [op]), { ...(inserted ? { inserted } : {}), ...(texts ? { steps: mappersOf(texts) } : {}), edit: { op } });
});

/** Transform `ops` to apply after `against`. */
export function transformOps(ops: readonly Op[], against: readonly Op[], side: Side): Op[] {
  return transformBoth(ops, against, side)[0];
}
