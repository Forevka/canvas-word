// The text of a document for a host's search index (shared documentText.ts), worked out in a
// worker and remembered.
import type { BakeMode } from "@cw/shared";
import { files, FileRefusedError, JobError, JobRefused, type WorkerPool } from "../isolate/pool";
import { logged, type Report } from "../report";
import type { ChangeStore } from "../store/ChangeStore";
import { loadWithReview } from "../store/history";

/** At most `max` characters, and never half of one. */
export const cut = (text: string, max: number): string => (text.length <= max ? text : text.slice(0, max).replace(/[\uD800-\uDBFF]$/, ""));

export interface DocumentText {
  version: number;
  text: string;
  /** Counted the way the editor's status bar does. */
  words: number;
}
type Known = DocumentText & { revision: string };

/** How many documents to remember whose text can't be had. */
const MAX_REFUSED = 10_000;

/** Remembers the texts asked for last, as long as nothing happens to those documents. */
export class DocumentTexts {
  private readonly known = new Map<string, Known>();
  private size = 0;
  /** Those that took too long or failed. An index asks again and again, and each time would
   *  cost as much as the first. Without an error it was one time, which can also be because the
   *  machine was busy or something else stopped the worker. */
  private readonly refused = new Map<string, { revision: string; error?: FileRefusedError }>();
  private readonly underway = new Map<string, Promise<DocumentText | null>>();

  constructor(
    private readonly report: Report = logged,
    private readonly pool: Pick<WorkerPool, "text"> = files,
    private readonly maxChars = 20_000_000,
  ) {}

  /** Null if there is no such document. Throws a FileRefusedError: with 503 it is worth
   *  asking again soon, with 422 only once the document has changed. */
  async get(store: ChangeStore, namespace: string, docId: string, tracked: BakeMode): Promise<DocumentText | null> {
    // First, so that what is remembered can be newer than the revision says, but never older.
    const revision = (await store.getBrief(docId))?.revision;
    if (revision === undefined) return null;
    const key = JSON.stringify([namespace, docId, tracked]);
    const no = this.refused.get(key);
    if (no?.revision === revision && no.error) throw no.error;
    if (no?.revision !== revision) this.refused.delete(key);
    const old = this.known.get(key);
    if (old) this.forget(key, old);
    if (old?.revision === revision) return this.keep(key, old);
    // Whoever gives up waiting and asks again waits for the same.
    const asked = JSON.stringify([key, revision]);
    let work = this.underway.get(asked);
    if (!work) {
      work = this.read(store, docId, key, revision, tracked).finally(() => this.underway.delete(asked));
      this.underway.set(asked, work);
    }
    return work;
  }

  private async read(store: ChangeStore, docId: string, key: string, revision: string, tracked: BakeMode): Promise<DocumentText | null> {
    const now = await loadWithReview(store, docId);
    if (!now) return null;
    try {
      const said = await this.pool.text({ doc: now.doc, review: now.review, tracked });
      this.refused.delete(key);
      return this.keep(key, { version: now.version, ...said, revision });
    } catch (e) {
      const ours = e instanceof JobError;
      if (!ours && !(e instanceof FileRefusedError && e.statusCode !== 503)) throw e;
      if (ours) this.report("could not work out the text of a document", e);
      const why = ours ? "it can't be worked out" : e.message;
      const sure = ours || e instanceof JobRefused || this.refused.has(key);
      const error = sure
        ? new FileRefusedError(`no text for this version of the document: ${why}. Ask again when it has changed`)
        : new FileRefusedError(`no text this time: ${why}. Ask again in a minute`, 503);
      this.refused.set(key, { revision, ...(sure ? { error } : {}) });
      for (const k of this.refused.keys()) {
        if (this.refused.size <= MAX_REFUSED) break;
        this.refused.delete(k);
      }
      throw error;
    }
  }

  private keep(key: string, entry: Known): DocumentText {
    const other = this.known.get(key); // asked for twice at once
    if (other) this.forget(key, other);
    this.known.set(key, entry);
    this.size += entry.text.length;
    for (const [k, e] of this.known) {
      if (this.size <= this.maxChars) break;
      this.forget(k, e);
    }
    return entry;
  }

  private forget(key: string, entry: DocumentText): void {
    this.known.delete(key);
    this.size -= entry.text.length;
  }
}
