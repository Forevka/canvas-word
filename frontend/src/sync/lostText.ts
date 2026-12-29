// What somebody typed in a paragraph that others took away before it was saved.
import { paragraphsOf, textOfRuns, transformOps, type Document, type Op } from "@cw/shared";

/** Whether these can take away a paragraph with what others are typing in it. */
export const takesParagraphs = (ops: readonly Op[]): boolean =>
  ops.some((op) => op.type === "setDocument" || (op.type === "removeBlock" && !op.moved) || /^(removeTable(Row|Column)|setTable(Row|Structure)|setSectionBand|set(Foot|End)note)$/.test(op.type));

/** The paragraphs that `ops` remove, whether or not they put them back afterwards, as they were. */
function removedBy(ops: readonly Op[], doc: Document): Set<string> {
  const ids = new Set(ops.flatMap((op) => (op.type === "removeBlock" && !op.moved ? [op.blockId] : [])));
  if (ids.size === 0) return ids;
  const left = new Set(paragraphsOf({ ...doc, blocks: doc.blocks.filter((b) => !ids.has(b.id)) }).map((p) => p.id));
  return new Set([...ids, ...paragraphsOf(doc).flatMap((p) => (left.has(p.id) ? [] : [p.id]))]);
}

/** The text in `mine` that isn't in `saved` and has no place in `now`. `undo` leads from `mine`
 *  back to `saved`, `via` on to `now`, which is `theirs` with what is left of ours. */
export function lostText(saved: Document, mine: Document, undo: Op[], via: Op[], theirs: Document, now: Document): string {
  const textsOf = (doc: Document): Map<string, string> => new Map(paragraphsOf(doc).map((p) => [p.id, textOfRuns(p.runs)]));
  const [was, is, ours, others] = [textsOf(saved), textsOf(now), textsOf(mine), textsOf(theirs)];
  const removed = removedBy(via, mine);
  // Typed where a paragraph had been joined to this one, say, and that is a paragraph again.
  const cameTo = [...is].filter(([id, text]) => text !== others.get(id) && (!ours.has(id) || ours.get(id) === was.get(id))).map(([, text]) => text);
  const lost: string[] = [];
  for (const [blockId, text] of ours) {
    if ((is.has(blockId) && !removed.has(blockId)) || text === was.get(blockId)) continue;
    /** How much of a stretch is in a document after `ops`, going by what deleting it becomes. */
    const left = (start: number, end: number, ops: Op[], texts: Map<string, string>): number =>
      transformOps([{ type: "deleteRange", blockId, start, end }], ops, "right").reduce((n, op) => n + (op.type === "deleteRange" && texts.has(op.blockId) ? op.end - op.start : 0), 0);
    const lostIn = (start: number, end: number): string => {
      const old = left(start, end, undo, was);
      if (old === end - start) return "\0";
      const kept = left(start, end, via, is); // joined to another paragraph, say
      if (kept === end - start) return "\0";
      if (old + kept === 0) return text.slice(start, end);
      const middle = (start + end) >> 1;
      return lostIn(start, middle) + lostIn(middle, end);
    };
    const pieces = text === "" ? [] : lostIn(0, text.length).split(/\0+/);
    const said = pieces.map((s) => s.trim()).filter((s) => s && !cameTo.some((there) => there.includes(s))).join(" \u2026 ");
    if (said) lost.push(said);
  }
  return lost.join("\n");
}
