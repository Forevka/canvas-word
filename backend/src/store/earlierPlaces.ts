// Where the words that comments are about were at an earlier version. That takes every edit since,
// which can be tens of thousands: they are gone through in portions, from the newest back, so that
// only one portion is in memory, and others get their turn in between.
import {
  deserializeDocument, mapThread, tryApplyEdit,
  type Change, type CommentThread, type Document, type Op,
} from "@cw/shared";
import type { ChangeStore } from "./ChangeStore";
import { CHECKPOINT_EVERY, type LoadedDocument } from "./history";
import { BusyError, withStored } from "./refused";
import { Turns } from "./turns";

class Until extends Turns {
  constructor(private readonly until: number) {
    super();
  }
  override next(): Promise<void> {
    if (Date.now() > this.until) throw new BusyError("This takes too long: the document has changed very much since that version. Nothing was changed.");
    return super.next();
  }
}

/** The paragraph whose text is all that an op changes. */
const within = (op: Op): string | null =>
  op.type === "insertText" || op.type === "insertRuns" ? op.at.blockId : op.type === "deleteRange" || op.type === "setRuns" ? op.blockId : null;

/** Every id in an op, along with other words. A whole document has none that others go by. */
function namedIn(v: unknown, into: Set<string>): void {
  if (typeof v === "string") into.add(v);
  else if (typeof v === "object" && v !== null) for (const x of Object.values(v)) namedIn(x, into);
}

const blocksOf = ({ anchor, lost }: CommentThread): string[] =>
  [anchor.start.blockId, anchor.end.blockId, ...[...(lost?.start ?? []), ...(lost?.end ?? [])].map((p) => p.block)];

/** `threads` as they were before `ops`, which were made on `doc`. Typing in paragraphs that none
 *  of them is or comes to be in is left out: that is most of it, and each edit costs a look at the
 *  whole document. */
async function before(doc: Document, ops: readonly Op[], threads: readonly CommentThread[], turns: Turns): Promise<CommentThread[]> {
  const followed = new Set(threads.flatMap(blocksOf));
  for (const op of ops) if (within(op) === null && op.type !== "setDocument") namedIn(op, followed);
  for (;;) {
    const left = new Set<string>();
    const inverses: Op[] = [];
    let now = doc;
    for (const op of ops) {
      const id = within(op);
      if (id !== null && !followed.has(id)) {
        left.add(id);
        continue;
      }
      const res = tryApplyEdit(now, op);
      if (!res) continue;
      now = res.doc;
      inverses.push(res.inverse);
      if (turns.due) await turns.next();
    }
    let there = [...threads];
    const missed = new Set<string>();
    while (inverses.length > 0) {
      const res = tryApplyEdit(now, inverses.pop()!);
      if (!res) continue;
      now = res.doc;
      there = there.map((t) => {
        const was = mapThread(t, res.mapPosition);
        if (was !== t) for (const id of blocksOf(was)) if (left.has(id)) missed.add(id);
        return was;
      });
      if (turns.due) await turns.next();
    }
    if (missed.size === 0) return there;
    for (const id of missed) followed.add(id);
  }
}

/** The threads of version `now` with the places they had at `then`. Throws a BusyError after `until`. */
export async function threadsBefore(
  store: ChangeStore, docId: string, threads: readonly CommentThread[], now: number, then: LoadedDocument, until: number,
): Promise<CommentThread[]> {
  const turns = new Until(until);
  /** Versions on the way that no checkpoint has: documents from an older server have none. */
  const kept = new Map<number, Document>([[then.version, then.doc]]);
  const at = async (version: number): Promise<Document> => {
    const snap = kept.has(version) ? null : await store.getSnapshot(docId, version);
    const near = Math.max(...[...kept.keys()].filter((v) => v <= version));
    const useful = snap && snap.version > near;
    await turns.next();
    let doc = useful ? withStored(() => deserializeDocument(snap.snapshot)) : kept.get(near)!;
    await turns.next();
    for (let from = useful ? snap.version : near; from < version; ) {
      const to = Math.min(version, from - (from % CHECKPOINT_EVERY) + CHECKPOINT_EVERY);
      for (const op of opsOf(await store.getChanges(docId, from, to))) {
        doc = tryApplyEdit(doc, op)?.doc ?? doc;
        if (turns.due) await turns.next();
      }
      from = to;
      if (from < version) kept.set(from, doc);
    }
    return doc;
  };
  let there = [...threads];
  for (let to = now; to > then.version; ) {
    await turns.next();
    const from = Math.max(then.version, to - 1 - ((to - 1) % CHECKPOINT_EVERY));
    const ops = opsOf(await store.getChanges(docId, from, to));
    const blocks = new Set(there.flatMap(blocksOf));
    // With nothing but typing elsewhere, there is no need for the document.
    const matters = (id: string | null): boolean => id === null || blocks.has(id);
    if (ops.some((op) => matters(within(op)))) there = await before(await at(from), ops, there, turns);
    kept.delete(from);
    to = from;
  }
  return there;
}

const opsOf = (changes: readonly Change[]): Op[] => changes.flatMap((c) => c.ops);
