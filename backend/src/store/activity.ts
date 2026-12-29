// The history of a document as people read it: a page of what was done in one go (see sittingsOf in
// shared), read from the newest edit back, and never all of the log.

import { SITTING_MOST, SITTING_REACH, sittingsOf, type Sitting } from "@cw/shared";
import type { ChangeStore, DocumentActivity } from "./ChangeStore";

/** What was there is kept as a version of this name when another takes its place (realtime/documents.ts).
 *  The history goes by it to say which it was. */
export const BEFORE = "Before restoring";
export const BEFORE_FILE = "Before replacing it with a Word file";

/** So many edits are read at first, and each time twice as many. */
const FIRST = 1_000;
/** One request reads no further once it has so many: enough for at least one sitting, however long. */
export const READ_MOST = 2 * SITTING_MOST + SITTING_REACH;

export interface SittingsPage extends Omit<DocumentActivity, "entries"> {
  sittings: Sitting[];
  /** What comes before this edit is the next page. Null at the beginning of the document. */
  next: number | null;
  /** The server's clock: nothing in the history is later. */
  now: number;
}

/** The `limit` newest sittings before edit `before`, or fewer if they are very long. */
export async function readSittings(store: ChangeStore, docId: string, limit: number, before?: number): Promise<SittingsPage | null> {
  let edits: DocumentActivity["entries"] = [];
  for (let stretch = FIRST; ; stretch *= 2) {
    const from = edits.at(-1)?.seq ?? before;
    const read = await store.getActivity(docId, { limit: stretch, ...(from === undefined ? {} : { before: from }) });
    if (!read) return null;
    const { entries, ...about } = read;
    edits = [...edits, ...entries];
    const complete = entries.length < stretch;
    const page = sittingsOf(edits, limit, complete);
    if (complete || page.sittings.length === limit || edits.length >= READ_MOST) {
      return { ...about, ...page, sittings: await named(store, docId, page.sittings), now: Date.now() };
    }
  }
}

/** Says of each version that took the place of everything what it was. */
async function named(store: ChangeStore, docId: string, sittings: Sitting[]): Promise<Sitting[]> {
  if (!sittings.some((s) => s.whole)) return sittings;
  const versions = await store.listVersions(docId);
  return sittings.map((s) => {
    const before = s.whole && versions.find((v) => v.version === s.from && (v.name === BEFORE_FILE || v.name.startsWith(BEFORE)))?.name;
    if (!before) return s;
    const name = /\u201c(.*)\u201d$/s.exec(before)?.[1];
    return before === BEFORE_FILE ? { ...s, whole: "file" } : { ...s, whole: "restored", ...(name ? { name } : {}) };
  });
}
