// What somebody typed in a paragraph that others took away before it was saved.
import { paragraphsOf, stretchesIn, textOfRuns, transformOps, type Document, type Op } from "@cw/shared";

/** Whether these can take away a paragraph with what others are typing in it. */
export const takesParagraphs = (ops: readonly Op[]): boolean =>
  ops.some((op) => op.type === "setDocument" || (op.type === "removeBlock" && !op.moved) || /^(removeTable(Row|Column)|setTable(Row|Structure)|setSectionBand|set(Foot|End)note)$/.test(op.type));

const textsOf = (doc: Document): Map<string, string> => new Map(paragraphsOf(doc).map((p) => [p.id, textOfRuns(p.runs)]));

/** What of the text of `doc` isn't in `before`, by paragraph. `undo` leads from the one back to the other. */
function addedTo(before: Document, doc: Document, undo: readonly Op[]): string[][] {
  const was = textsOf(before);
  return [...textsOf(doc)].map(([blockId, text]) => {
    if (text === "" || text === was.get(blockId)) return [];
    /** Without what was there before, going by what deleting a stretch becomes. */
    const added = (start: number, end: number): string => {
      const left = transformOps([{ type: "deleteRange", blockId, start, end }], undo, "right").reduce((n, op) => n + (op.type === "deleteRange" && was.has(op.blockId) ? op.end - op.start : 0), 0);
      if (left === 0) return text.slice(start, end);
      if (left === end - start) return "\0";
      const middle = (start + end) >> 1;
      return added(start, middle) + added(middle, end);
    };
    return added(0, text.length).split(/\0+/).flatMap((s) => s.trim() || []);
  });
}

/** What we typed in `mine` and is nowhere in `now`: there others' changes are in between, and it can be in
 *  another paragraph. `undo` leads from `mine` back to `saved`, and `undoNow` from `now` to `theirs`. */
export function lostText(saved: Document, mine: Document, undo: readonly Op[], theirs: Document, now: Document, undoNow: readonly Op[]): string {
  const ours = addedTo(saved, mine, undo);
  let there = addedTo(theirs, now, undoNow).flat();
  /** Without what is there as it was typed. Each is counted once: the same word can be typed twice. */
  const missing = ours.map((pieces) => pieces.map((s) => {
    const i = there.findIndex((x) => x.includes(s));
    if (i < 0) return s;
    const at = there[i]!.indexOf(s);
    there = [...there.slice(0, i), there[i]!.slice(0, at), there[i]!.slice(at + s.length), ...there.slice(i + 1)].filter(Boolean);
    return "";
  }));
  // Something else is in the middle of it now, or a part of it is gone.
  const rest = there.join("\n");
  return missing.map((pieces) => pieces.flatMap((s) => {
    let from = 0;
    const gone = [...(s && rest ? stretchesIn(s, rest) : []), { was: s.length, length: 0 }].map(({ was, length }) => {
      const before = s.slice(from, was);
      from = was + length;
      return before.trim();
    });
    return gone.filter(Boolean);
  }).join(" \u2026 ")).filter(Boolean).join("\n");
}
