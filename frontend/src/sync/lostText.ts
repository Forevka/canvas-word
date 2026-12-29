// What somebody typed in a paragraph that others took away before it was saved.
import { paragraphsOf, stretchesIn, textOfRuns, transformOps, type Document, type Op } from "@cw/shared";
import { undoing } from "./edits";

/** Whether these can take away a paragraph with what others are typing in it. */
export const takesParagraphs = (ops: readonly Op[]): boolean =>
  ops.some((op) => op.type === "setDocument" || (op.type === "removeBlock" && !op.moved) || /^(removeTable(Row|Column)|setTable(Row|Structure)|setSectionBand|set(Foot|End)note)$/.test(op.type));

const textsOf = (doc: Document): Map<string, string> => new Map(paragraphsOf(doc).map((p) => [p.id, textOfRuns(p.runs)]));

const sameRange = (a: Op, b: Op): boolean =>
  a.type === "deleteRange" && b.type === "deleteRange" && a.blockId === b.blockId && a.start === b.start && a.end === b.end;

/** Those of `ops` that change what deleting `whole` becomes: the others change it for no part of it either. */
function touching(whole: Op, ops: readonly Op[]): Op[] {
  let now = [whole];
  return ops.filter((op) => {
    const then = transformOps(now, [op], "right");
    const same = then.length === now.length && then.every((x, i) => sameRange(x, now[i]!));
    now = then;
    return !same;
  });
}

/** What of the text of `doc` isn't in `before`, by paragraph. `ops` lead from the one to the other. Paragraphs
 *  that are the same in `other` are left out: somebody may have typed for hours, and each takes a while. */
function addedTo(before: Document, doc: Document, ops: readonly Op[], other: Document): string[][] {
  const [was, elsewhere] = [textsOf(before), textsOf(other)];
  const typedIn = [...textsOf(doc)].filter(([id, text]) => text !== "" && text !== was.get(id) && text !== elsewhere.get(id));
  if (typedIn.length === 0) return [];
  const undo = undoing(before, ops);
  return typedIn.map(([blockId, text]) => {
    const whole: Op = { type: "deleteRange", blockId, start: 0, end: text.length };
    const here = touching(whole, undo);
    /** Without what was there before, going by what deleting a stretch becomes. */
    const added = (start: number, end: number): string => {
      const left = transformOps([{ type: "deleteRange", blockId, start, end }], here, "right").reduce((n, op) => n + (op.type === "deleteRange" && was.has(op.blockId) ? op.end - op.start : 0), 0);
      if (left === 0) return text.slice(start, end);
      if (left === end - start) return "\0";
      const middle = (start + end) >> 1;
      return added(start, middle) + added(middle, end);
    };
    return added(0, text.length).split(/\0+/).flatMap((s) => s.trim() || []);
  });
}

/** What we typed in `mine` and is nowhere in `now`: there others' changes are in between, and it can be in
 *  another paragraph. `ops` lead from `saved` to `mine`, and `left`, what became of them, from `theirs` to `now`. */
export function lostText(saved: Document, mine: Document, ops: readonly Op[], theirs: Document, now: Document, left: readonly Op[]): string {
  const ours = addedTo(saved, mine, ops, now);
  if (!ours.some((pieces) => pieces.length > 0)) return "";
  let there = addedTo(theirs, now, left, mine).flat();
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
