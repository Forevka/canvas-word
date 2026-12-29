// Pictures of a document's pages, for a list of documents. Many are asked for at once, by people
// who only look, on a machine where others write: so they are drawn one after another, in a
// worker, and whoever would have to wait for long is told to come back.
import { createHash } from "node:crypto";
import { files, FileRefusedError, JobError, JobRefused, type WorkerPool } from "../isolate/pool";
import type { Picture } from "../isolate/picture";
import { logged, type Report } from "../report";
import type { ChangeStore } from "../store/ChangeStore";
import { resolveCustomFontBytes } from "./fontCache";
import { imageBytes, imageIds, loadFor } from "./serverExport";

/** To be raised when the same document gives another picture than before. */
const DRAWING = 1;
/** What a gallery shows at once. */
const MAX_WAITING = 40;
/** Longer than that and somebody has given up, or a proxy has. */
const MAX_WAIT_MS = 30_000;
/** All the images of a page together. The rest are drawn as empty boxes. */
const MAX_IMAGE_BYTES = 64 * 1024 * 1024;
/** How many pages to remember that can't be drawn. */
const MAX_REFUSED = 10_000;

export interface Wanted {
  docId: string;
  page: number;
  width: number;
}

export interface Drawn {
  /** Null if there is no such page. */
  picture: Picture | null;
  version: number;
  /** An image is missing that the document says it has. A new document can come before its images,
   *  and those don't change its tag. */
  lacking: boolean;
}

interface Waiting {
  since: number;
  gone: () => boolean;
  /** With false it has no turn. */
  go: (turn: boolean) => void;
  refuse: (e: Error) => void;
}

/** Not now, but in so many seconds. */
export class TryLater extends FileRefusedError {
  constructor(message: string, readonly seconds: number) {
    super(message, 503);
  }
}
const busy = (): TryLater => new TryLater("too many pictures are being drawn, try again in a few seconds", 5);

export class PagePictures {
  private drawing = false;
  private waiting: Waiting[] = [];
  /** By their tag: those that failed, and whether for good. A list of documents asks each time it
   *  is opened, and each time would hold up all the others. */
  private readonly refused = new Map<string, FileRefusedError | "once">();

  constructor(
    private readonly report: Report = logged,
    private readonly pool: Pick<WorkerPool, "picture"> = files,
    private readonly fetcher?: typeof fetch,
  ) {}

  /** Stands for the picture as it is now, or null if there is no such document. */
  async tag(store: ChangeStore, { docId, page, width }: Wanted): Promise<string | null> {
    const brief = await store.getBrief(docId);
    return brief && createHash("sha256").update(JSON.stringify([DRAWING, docId, brief.revision, page, width])).digest("base64url").slice(0, 27);
  }

  /** Null if there is no such document. `tag` has to be asked for before, so that a picture can be
   *  newer than it says, but never older. Undefined if nobody waits for it any more. Throws a
   *  FileRefusedError: with 503 it is worth asking again, with 422 only once the document has changed. */
  async get(store: ChangeStore, wanted: Wanted, tag: string, without: { history?: false; comments?: false }, gone: () => boolean): Promise<Drawn | null | undefined> {
    const no = this.refused.get(tag);
    if (no instanceof FileRefusedError) throw no;
    if (!(await this.turn(gone))) return undefined;
    try {
      return await this.draw(store, wanted, tag, without);
    } finally {
      this.next();
    }
  }

  /** Waits for its turn. False if nobody wants it any more: then it has none. */
  private turn(gone: () => boolean): Promise<boolean> {
    if (!this.drawing) {
      this.drawing = true;
      return Promise.resolve(true);
    }
    this.waiting = this.waiting.filter((w) => {
      if (w.gone()) w.go(false);
      return !w.gone();
    });
    if (this.waiting.length >= MAX_WAITING) return Promise.reject(busy());
    return new Promise((go, refuse) => this.waiting.push({ since: Date.now(), gone, go, refuse }));
  }

  private next(): void {
    for (let w = this.waiting.shift(); w; w = this.waiting.shift()) {
      if (w.gone()) w.go(false);
      else if (Date.now() - w.since > MAX_WAIT_MS) w.refuse(busy());
      else return w.go(true);
    }
    this.drawing = false;
  }

  private async draw(store: ChangeStore, { docId, page, width }: Wanted, tag: string, without: { history?: false; comments?: false }): Promise<Drawn | null> {
    const now = await loadFor(store, docId, without);
    if (!now) return null;
    const ids = imageIds(now);
    const fonts = await resolveCustomFontBytes((await store.getFontsConfig(docId)) ?? undefined, this.fetcher);
    let lacking = false;
    const imagesOf = async (wanted: string[]): Promise<Record<string, Uint8Array>> => {
      const images: Record<string, Uint8Array> = {};
      let left = MAX_IMAGE_BYTES;
      for (const id of wanted) {
        if (!ids.has(id) || left <= 0) continue;
        const bytes = await imageBytes(store, docId, id);
        lacking ||= !bytes;
        left -= bytes?.byteLength ?? 0;
        if (bytes && left >= 0) images[id] = bytes;
      }
      return images;
    };
    try {
      const picture = await this.pool.picture({ doc: now.doc, review: now.review, fonts, page, width }, imagesOf);
      this.refused.delete(tag);
      return { picture, version: now.version, lacking };
    } catch (e) {
      const ours = e instanceof JobError;
      if (!ours && !(e instanceof FileRefusedError && e.statusCode !== 503)) throw e;
      if (ours) this.report("could not draw a page of a document", e);
      // Once can also be because the machine was busy, or something else stopped the worker.
      const sure = ours || e instanceof JobRefused || this.refused.has(tag);
      const why = ours ? "something in it can't be drawn" : e.message;
      const error = sure
        ? new FileRefusedError(`no picture of this version of the document: ${why}. Ask again when it has changed`)
        : new TryLater(`no picture this time: ${why}. Ask again in a minute`, 60);
      this.refused.set(tag, sure ? error : "once");
      for (const k of this.refused.keys()) {
        if (this.refused.size <= MAX_REFUSED) break;
        this.refused.delete(k);
      }
      throw error;
    }
  }
}
