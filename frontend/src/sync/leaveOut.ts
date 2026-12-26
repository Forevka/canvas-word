// An edit that the server will never store, taken out again from under those made after it.
import { placeBlocks, restoreBookmarks, transformBoth, tryApplyEdit, type Document, type Op } from "@cw/shared";

/** `doc` is the document that `refused` was made on, and `later` was made after it. `rest` is
 *  what `later` is without it, and `via` leads from the document with both to that with `rest`. */
export function leaveOut(doc: Document, refused: readonly Op[], later: readonly Op[]): { rest: Op[]; via: Op[] } {
  const back: Op[] = [];
  let now = doc;
  for (const op of refused) {
    const res = tryApplyEdit(now, op);
    if (!res) continue;
    back.unshift(res.inverse, ...restoreBookmarks(now, res));
    now = res.doc;
  }
  const [rest, via] = transformBoth(later, back, "right");
  return { rest: placeBlocks(doc, rest), via };
}
