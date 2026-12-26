// Edits from before a version was restored, by somebody who was offline then. Where that version
// says something else in a paragraph, an offset from before means nothing: what they deleted there
// could be anything now. So they take nothing from what others wrote there. What they typed
// themselves is kept, and is still theirs to correct.

import type { Block, Document, TableBlock } from "./model/document";
import { insertedBy, type Op } from "./model/ops";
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

/** A stretch of a paragraph as its author has it. */
interface Part {
  /** The paragraph it is in where nothing was taken away. */
  in: string;
  length: number;
  /** They typed it. */
  own?: boolean;
  /** They deleted it, but it stays. */
  kept?: boolean;
  /** The restored paragraph isn't that long. */
  missing?: boolean;
}

const seen = (p: Part): number => (p.kept ? 0 : p.length);
const lengthIn = (blockId: string, parts: readonly Part[]): number => parts.reduce((n, p) => n + (p.in === blockId && !p.missing ? p.length : 0), 0);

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

/** `ops` without what takes text from the paragraphs and tables in `replaced` once `restored` is
 *  there, and with the rest where it is without that. */
export function sparing(ops: readonly Op[], restored: Document, replaced: readonly string[]): Op[] {
  const spared = new Set(replaced);
  const followed = new Map<string, Part[]>(paragraphsOf(restored).filter((p) => spared.has(p.id)).map(({ id, runs }) =>
    [id, [{ in: id, length: textOfRuns(runs).length }, { in: id, length: Infinity, missing: true }]]));
  /** Paragraphs that these edits made. */
  const made = new Set<string>();
  /** Blocks and tables that something was to go from. If it comes back, it is there already. */
  const stayed = new Set<string>();
  const out: Op[] = [];

  /** Take a stretch out, as far as it is their own. */
  const take = (parts: Part[], start: number, end: number): Op[] => {
    const [from, to] = [cutAt(parts, start), cutAt(parts, end)];
    const taken: Op[] = [];
    const { in: id } = parts[0]!;
    for (let i = to - 1; i >= from; i--) {
      const part = parts[i]!;
      if (part.kept) continue;
      if (part.own) {
        const { blockId, offset } = placeAt(parts, i + 1);
        taken.push({ type: "deleteRange", blockId, start: offset - part.length, end: offset });
        parts.splice(i, 1);
      } else parts[i] = { ...part, kept: true };
    }
    if (parts.length === 0) parts.push({ in: id, length: 0 });
    return taken;
  };

  for (const op of ops) {
    const typed = insertedBy(op);
    if (typed && (op.type === "insertText" || op.type === "insertRuns")) {
      const parts = followed.get(op.at.blockId);
      if (parts) {
        const i = cutAt(parts, op.at.offset);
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
        const i = cutAt(parts, op.at.offset);
        const at = placeAt(parts, i);
        // They had joined these two, and took that back.
        const apart = parts.slice(i).some((p) => p.in === op.newBlockId);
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
        const first = followed.get(firstBlockId) ?? [{ in: firstBlockId, length: second.offset }];
        const start = first[0]!.in;
        let end = cutAt(first, second.offset);
        while (first[end]?.kept) end++;
        first.splice(end);
        if (first.length === 0) first.push({ in: start, length: 0 });
        const next = followed.get(second.blockId) ?? [{ in: second.blockId, length: second.length, ...(made.has(second.blockId) ? { own: true } : {}) }];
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
      case "removeBlock":
        if (op.moved || !spared.has(op.blockId)) out.push(op);
        else stayed.add(op.blockId);
        break;
      case "insertBlock":
        if (stayed.delete(op.block.id)) break;
        if (op.block.kind === "paragraph" && !op.moved) made.add(op.block.id);
        out.push(op);
        break;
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
}
