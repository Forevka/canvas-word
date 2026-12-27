// What somebody typed in a paragraph that others took away before it was saved.
import { paragraphsOf, textOfRuns, transformOps, type Document, type Op } from "@cw/shared";

/** Whether these can take away a paragraph with what others are typing in it. */
export const takesParagraphs = (ops: readonly Op[]): boolean =>
  ops.some((op) => op.type === "setDocument" || (op.type === "removeBlock" && !op.moved) || /^(removeTable(Row|Column)|setTable(Row|Structure)|setSectionBand|set(Foot|End)note)$/.test(op.type));

/** The text in `mine` that isn't in `saved` and has no place in `now`. `undo` leads from `mine`
 *  back to `saved`, `via` on to `now`. */
export function lostText(saved: Document, mine: Document, undo: Op[], via: Op[], now: Document): string {
  const textsOf = (doc: Document): Map<string, string> => new Map(paragraphsOf(doc).map((p) => [p.id, textOfRuns(p.runs)]));
  const [was, is] = [textsOf(saved), textsOf(now)];
  const lost: string[] = [];
  for (const [blockId, text] of textsOf(mine)) {
    if (is.has(blockId) || text === was.get(blockId)) continue;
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
    const said = pieces.map((s) => s.trim()).filter(Boolean).join(" \u2026 ");
    if (said) lost.push(said);
  }
  return lost.join("\n");
}
