// Edits from before a version was restored, by somebody who was offline then. Where that version
// says something else in a paragraph, an offset from before means nothing: what they deleted there
// could be anything now. So they take nothing from what others wrote there. What they typed
// themselves is kept, between the same words if those are still there, and is still theirs to correct.

import type { Block, Document, Run, TableBlock } from "./model/document";
import { stretchesIn } from "./kept";
import { insertedBy, sliceRuns, type Kept, type Op } from "./model/ops";
import { paragraphsOf, textOfRuns } from "./model/text";

/** The paragraphs and tables of `after` that say something else than in `before`, or weren't there. */
export function textsReplaced(before: Document, after: Document): string[] {
  const [was, is] = [before, after].map((doc) => {
    const said = new Map(paragraphsOf(doc).map((p) => [p.id, textOfRuns(p.runs)]));
    const tables = (blocks: readonly Block[]): void => {
      for (const t of blocks.filter((b): b is TableBlock => b.kind === "table")) {
        said.set(t.id, JSON.stringify(t.rows.map((r) => r.cells.map((c) => c.id))));
        for (const r of t.rows) for (const c of r.cells) tables(c.blocks);
      }
    };
    tables(doc.blocks);
    return said;
  });
  return [...is!].filter(([id, text]) => was!.get(id) !== text).map(([id]) => id);
}

/** What is left of the text of the paragraphs in `replaced`, for those that were there before. */
export function textsKept(before: Document, after: Document, replaced: readonly string[]): Kept[] {
  const [was, is] = [before, after].map((doc) => new Map(paragraphsOf(doc).map((p) => [p.id, p])));
  const left = { cells: 20_000_000 }; // about 0.1 s
  return replaced.flatMap((id) => {
    const [a, b] = [was!.get(id), is!.get(id)];
    if (!a || !b) return [];
    const text = textOfRuns(a.runs);
    return [{ id, length: text.length, stretches: stretchesIn(text, textOfRuns(b.runs), left) }];
  });
}

/** A stretch of a paragraph as its author has it. */
interface Part {
  /** The paragraph it is in where nothing was taken away. */
  in: string;
  length: number;
  /** They typed it, or it is as it was. */
  own?: boolean;
  /** Which deletion of theirs took it, or UNSEEN. What isn't their own is still there. */
  deleted?: number;
  /** The restored paragraph isn't that long. */
  missing?: boolean;
}

/** They haven't seen this: it came back, or the restored paragraph is longer than the one they joined to another. */
const UNSEEN = -1;

const seen = (p: Part): number => (p.deleted ? 0 : p.length);
const real = (p: Part): number => (p.missing || (p.own && p.deleted) ? 0 : p.length);
const lengthIn = (blockId: string, parts: readonly Part[]): number => parts.reduce((n, p) => n + (p.in === blockId ? real(p) : 0), 0);

/** The index of the part that begins at `offset`, dividing the one that it is in. */
function cutAt(parts: Part[], offset: number): number {
  let i = 0;
  for (; offset > 0 && i < parts.length; i++) {
    const part = parts[i]!;
    if (seen(part) > offset) {
      parts.splice(i, 1, { ...part, length: offset }, { ...part, length: part.length - offset });
      offset = 0;
    } else offset -= seen(part);
  }
  return i;
}

/** Where the part at `i` begins, or would. */
function placeAt(parts: readonly Part[], i: number): { blockId: string; offset: number } {
  const blockId = (parts[i - 1] ?? parts[i])!.in;
  return { blockId, offset: lengthIn(blockId, parts.slice(0, i)) };
}

/** For one edit after the other: its operations without what takes text from the paragraphs and
 *  tables in `replaced` once `restored` is there, and with the rest where it is without that. */
export function sparing(restored: Document, replaced: readonly string[], kept: readonly Kept[] = []): (ops: readonly Op[]) => Op[] {
  const spared = new Set(replaced);
  const known = new Map(kept.map((k) => [k.id, k]));
  const followed = new Map<string, Part[]>(paragraphsOf(restored).filter((p) => spared.has(p.id)).map(({ id, runs }) => {
    const length = textOfRuns(runs).length;
    const parts: Part[] = [];
    const was = known.get(id);
    let [from, to] = [0, 0];
    /** What came back isn't known to them, and what is gone is still there for them. */
    const changed = (wasTo: number, isTo: number): void => {
      if (isTo > to) parts.push({ in: id, length: isTo - to, deleted: UNSEEN });
      if (wasTo > from) parts.push({ in: id, length: wasTo - from, missing: true });
    };
    for (const s of was?.stretches ?? []) {
      if (!(s.length > 0 && s.was >= from && s.is >= to && s.was + s.length <= was!.length && s.is + s.length <= length)) continue;
      changed(s.was, s.is);
      parts.push({ in: id, length: s.length });
      [from, to] = [s.was + s.length, s.is + s.length];
    }
    if (was) changed(was.length, length);
    else parts.push({ in: id, length });
    return [id, [...parts, { in: id, length: Infinity, missing: true }]];
  }));
  /** Paragraphs that these edits made. */
  const made = new Set<string>();
  /** Tables that something was to go from. If it comes back, it is there already. */
  const stayed = new Set<string>();
  /** Paragraphs they removed: with which deletion, and whether it is really gone. */
  const removed = new Map<string, { deletion: number; gone: boolean }>();
  let deletions = 0;

  /** Take a stretch out, as far as it is their own. */
  const take = (parts: Part[], start: number, end: number): Op[] => {
    const [from, to] = [cutAt(parts, start), cutAt(parts, end)];
    const taken: Op[] = [];
    deletions++;
    for (let i = to - 1; i >= from; i--) {
      const part = parts[i]!;
      if (part.deleted) continue;
      if (part.own && part.length > 0) {
        const { blockId, offset } = placeAt(parts, i + 1);
        taken.push({ type: "deleteRange", blockId, start: offset - part.length, end: offset });
      }
      parts[i] = { ...part, deleted: deletions };
    }
    return taken;
  };

  /** Bring back what a deletion took: their own, as it is in `runs`. The rest is there. */
  const bringBack = (parts: Part[], deletion: number, runs: Run[]): Op[] => {
    const brought: Op[] = [];
    let from = 0;
    for (const [i, part] of parts.entries()) {
      if (part.deleted !== deletion) continue;
      const { deleted: _, ...back } = part;
      if (part.own && part.length > 0) {
        const at = placeAt(parts, i);
        brought.push({ type: "insertRuns", at, runs: sliceRuns(runs, from, from + part.length), back: true });
        back.in = at.blockId;
      }
      parts[i] = back;
      from += part.length;
    }
    return brought;
  };

  /** The deletion that took `length` letters from right behind `i`, the last if there are several. */
  const deletionAt = (parts: readonly Part[], i: number, length: number): number | undefined => {
    const lengths = new Map<number, number>();
    for (const p of parts.slice(i)) {
      if (!p.deleted) break;
      if (p.deleted === UNSEEN) continue;
      lengths.set(p.deleted, (lengths.get(p.deleted) ?? 0) + p.length);
    }
    return [...lengths].filter(([, n]) => n === length).map(([deletion]) => deletion).sort((a, b) => b - a)[0];
  };

  return (ops) => {
    const out: Op[] = [];
    for (const op of ops) {
      const typed = insertedBy(op);
      if (typed && (op.type === "insertText" || op.type === "insertRuns")) {
        const parts = followed.get(op.at.blockId);
        if (parts) {
          const i = cutAt(parts, op.at.offset);
          const deletion = op.type === "insertRuns" && op.back && op.suggestion === undefined ? deletionAt(parts, i, typed.length) : undefined;
          if (deletion && op.type === "insertRuns") {
            out.push(...bringBack(parts, deletion, op.runs));
            continue;
          }
          const at = placeAt(parts, i);
          parts.splice(i, 0, { in: at.blockId, length: typed.length, own: true });
          out.push({ ...op, at });
        } else out.push(op);
        continue;
      }
      switch (op.type) {
        case "deleteRange": {
          const parts = followed.get(op.blockId);
          out.push(...(parts ? take(parts, op.start, op.end) : [op]));
          break;
        }
        case "setRuns": {
          const parts = followed.get(op.blockId);
          if (!parts) out.push(op);
          else if (op.range) {
            const length = textOfRuns(op.runs).length;
            if (length === 0) {
              out.push(...take(parts, op.range.start, op.range.end));
              break;
            }
            const [from, to] = [cutAt(parts, op.range.start), cutAt(parts, op.range.end)];
            // A new look for what they typed. Others' text it would write over.
            if (to === from + 1 && parts[from]!.own) {
              const { blockId, offset } = placeAt(parts, to);
              out.push({ ...op, blockId, range: { start: offset - parts[from]!.length, end: offset } });
              parts[from] = { ...parts[from]!, length };
            }
          }
          break;
        }
        case "splitParagraph": {
          const parts = followed.get(op.at.blockId);
          if (!parts) {
            made.add(op.newBlockId);
            out.push(op);
            break;
          }
          let i = cutAt(parts, op.at.offset);
          // They had joined these two, and took that back.
          const again = parts.findIndex((p, k) => k >= i && p.in === op.newBlockId);
          const apart = again >= 0;
          // Between them can be what doesn't show, such as an empty paragraph. That stays with the first.
          if (apart && parts.slice(i, again).every((p) => seen(p) === 0)) i = again;
          const at = placeAt(parts, i);
          const rest = parts.splice(i).map((p) => (!apart && p.in === at.blockId ? { ...p, in: op.newBlockId } : p));
          followed.set(op.newBlockId, rest.length > 0 ? rest : [{ in: op.newBlockId, length: 0 }]);
          if (parts.length === 0) parts.push({ in: at.blockId, length: 0 });
          if (!apart) {
            made.add(op.newBlockId);
            out.push({ ...op, at });
          }
          break;
        }
        case "mergeParagraphs": {
          const { firstBlockId, second } = op;
          if (!second || (!followed.has(firstBlockId) && !followed.has(second.blockId))) {
            if (second || !followed.has(firstBlockId)) out.push(op);
            break;
          }
          const first = followed.get(firstBlockId) ?? [{ in: firstBlockId, length: second.offset, own: true }];
          const start = first[0]!.in;
          const beyond = first.splice(cutAt(first, second.offset)).filter((p) => p.deleted || !p.missing);
          first.push(...beyond.map((p) => ({ ...p, deleted: p.deleted ?? UNSEEN })));
          if (first.length === 0) first.push({ in: start, length: 0 });
          const next = followed.get(second.blockId) ?? [{ in: second.blockId, length: second.length, own: true }];
          followed.delete(second.blockId);
          if (made.has(second.blockId)) {
            // Their own division, taken back.
            const { blockId, offset } = placeAt(first, first.length);
            out.push({ ...op, firstBlockId: blockId, second: { ...second, offset, length: lengthIn(second.blockId, next) } });
            for (const [i, p] of next.entries()) if (p.in === second.blockId) next[i] = { ...p, in: blockId };
          }
          followed.set(firstBlockId, [...first, ...next]);
          break;
        }
        case "removeBlock": {
          const parts = op.moved ? undefined : followed.get(op.blockId);
          if (!parts) {
            if (op.moved || !spared.has(op.blockId)) out.push(op);
            else stayed.add(op.blockId);
            break;
          }
          out.push(...take(parts, 0, Infinity));
          const gone = !spared.has(op.blockId) && lengthIn(op.blockId, parts) === 0;
          removed.set(op.blockId, { deletion: deletions, gone });
          if (gone) out.push(op);
          break;
        }
        case "insertBlock": {
          const was = op.moved ? undefined : removed.get(op.block.id);
          const parts = followed.get(op.block.id);
          if (was && parts && op.block.kind === "paragraph") {
            removed.delete(op.block.id);
            const { runs } = op.block;
            if (was.gone) out.push({ ...op, block: { ...op.block, runs: runs.slice(0, 1).map((r) => ({ ...r, text: "" })) } });
            out.push(...bringBack(parts, was.deletion, runs));
            break;
          }
          if (stayed.delete(op.block.id)) break;
          if (op.block.kind === "paragraph" && !op.moved) made.add(op.block.id);
          out.push(op);
          break;
        }
        case "removeTableRow":
        case "removeTableColumn":
        case "setTableRow":
        case "setTableStructure":
          if (!spared.has(op.tableId)) out.push(op);
          else stayed.add(op.tableId);
          break;
        case "insertTableRow":
        case "insertTableColumn":
          if (!stayed.has(op.tableId)) out.push(op);
          break;
        default:
          out.push(op);
      }
    }
    return out;
  };
}
