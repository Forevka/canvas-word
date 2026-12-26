// Local edits on their way to the server. Each stays by itself, also when others' edits come
// first: if the server refuses one of them, the rest can still be saved.
import { applyOps, placeBlocks, restoreBookmarks, transformBoth, tryApplyEdit, type Document, type Op } from "@cw/shared";

export interface Edit {
  /** They count up, but not without gaps: others can undo all of what one did. */
  no: number;
  ops: Op[];
}

export const opsOf = (edits: readonly Edit[] = []): Op[] => edits.flatMap((e) => e.ops);

/** `edits` past `others`, and `others` past `edits`. */
export function pastOthers(edits: readonly Edit[], others: readonly Op[]): [Edit[], Op[]] {
  let via = [...others];
  const moved = edits.map((e) => {
    const [ops, rest] = transformBoth(e.ops, via, "right");
    via = rest;
    return { ...e, ops };
  });
  return [moved, via];
}

/** See placeBlocks. */
export const placeEdits = (doc: Document, edits: readonly Edit[]): Edit[] =>
  edits.map((e) => {
    const ops = placeBlocks(doc, e.ops);
    doc = applyOps(doc, ops);
    return { ...e, ops };
  });

/** What takes `ops`, made on `doc`, back again. */
export function undoing(doc: Document, ops: readonly Op[]): Op[] {
  const back: Op[] = [];
  for (const op of ops) {
    const res = tryApplyEdit(doc, op);
    if (!res) continue;
    back.unshift(res.inverse, ...restoreBookmarks(doc, res));
    doc = res.doc;
  }
  return back;
}
