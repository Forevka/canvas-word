// Pictures of a document's pages, for a list of documents. Many are asked for at once, by people
// who only look, on a machine where others write: so they are drawn one after another, in a
// worker, and whoever would have to wait for long is told to come back.
import { createHash } from "node:crypto";
import type { CustomFontPayload } from "@forevka/wordcanvas/export";
import { files, FileRefusedError, JobError, JobRefused, type WorkerPool } from "../isolate/pool";
import type { Picture } from "../isolate/picture";
import { logged, type Report } from "../report";
import type { ChangeStore } from "../store/ChangeStore";
import { FACES, resolveCustomFontBytes } from "./fontCache";
import { imageBytes, imageIds, loadFor } from "./serverExport";

/** To be raised when the same document gives another picture than before. */
const DRAWING = 1;
/** What a gallery shows at once. */
const MAX_WAITING = 40;
/** Of those, how many documents are held at a time: one is being drawn, and the others are loaded
 *  meanwhile, so that nobody waits for the fonts of somebody else's. */
const IN_HAND = 4;
/** For all the fonts of a document together. It is drawn without those that take longer. */
const FONTS_MS = 5_000;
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
  /** An image or a font is missing that the document says it has. A new document can come before its
   *  images, and a font's server can be away; neither changes the version. */
  lacking: boolean;
}

/** What a picture is drawn from. */
interface Loaded {
  now: NonNullable<Awaited<ReturnType<typeof loadFor>>>;
  ids: Set<string>;
  fonts: CustomFontPayload | undefined;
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

/** So many at a time, and the others in the order they came. */
class Line {
  private taken = 0;
  private waiting: Waiting[] = [];

  constructor(private readonly places: number, private readonly room: number) {}

  /** Waits for its turn. False if nobody wants it any more: then it has none. */
  enter(gone: () => boolean, since: number): Promise<boolean> {
    if (this.taken < this.places) {
      this.taken++;
      return Promise.resolve(true);
    }
    this.waiting = this.waiting.filter((w) => {
      if (w.gone()) w.go(false);
      return !w.gone();
    });
    if (this.waiting.length >= this.room) return Promise.reject(busy());
    return new Promise((go, refuse) => this.waiting.push({ since, gone, go, refuse }));
  }

  leave(): void {
    for (let w = this.waiting.shift(); w; w = this.waiting.shift()) {
      if (w.gone()) w.go(false);
      else if (Date.now() - w.since > MAX_WAIT_MS) w.refuse(busy());
      else return w.go(true);
    }
    this.taken--;
  }
}

/** Why there is no picture, of that page and those after it. */
interface Refused {
  from: number;
  /** Once can also be because the machine was busy, or something else stopped the worker. */
  why: FileRefusedError | "once";
}

export class PagePictures {
  private readonly held = new Line(IN_HAND, MAX_WAITING - IN_HAND + 1);
  private readonly drawing = new Line(1, IN_HAND);
  /** By the version of the document, or that and the page if it is only about that one. A list of
   *  documents asks each time it is opened, and each time would hold up all the others. */
  private readonly refused = new Map<string, Refused>();

  constructor(
    private readonly report: Report = logged,
    private readonly pool: Pick<WorkerPool, "picture"> = files,
    private readonly fetcher?: typeof fetch,
  ) {}

  /** Stands for the document as it is now, and so for its pictures. Null if there is none. */
  async version(store: ChangeStore, docId: string): Promise<string | null> {
    const brief = await store.getBrief(docId);
    return brief && createHash("sha256").update(JSON.stringify([DRAWING, docId, brief.revision])).digest("base64url").slice(0, 27);
  }

  /** Null if there is no such document. `version` has to be asked for before, so that a picture can be
   *  newer than it says, but never older. Undefined if nobody waits for it any more. Throws a
   *  FileRefusedError: with 503 it is worth asking again, with 422 only once the document has changed. */
  async get(store: ChangeStore, wanted: Wanted, version: string, without: { history?: false; comments?: false }, gone: () => boolean): Promise<Drawn | null | undefined> {
    const since = Date.now();
    this.check(version, wanted.page);
    if (!(await this.held.enter(gone, since))) return undefined;
    try {
      const loaded = await this.load(store, wanted.docId, without);
      if (!loaded) return null;
      if (!(await this.drawing.enter(gone, since))) return undefined;
      try {
        this.check(version, wanted.page); // it was asked for in several widths
        return await this.draw(store, wanted, version, loaded);
      } finally {
        this.drawing.leave();
      }
    } finally {
      this.held.leave();
    }
  }

  private known(version: string, page: number): Refused | undefined {
    const all = this.refused.get(version);
    return this.refused.get(`${version} ${page}`) ?? (all && page >= all.from ? all : undefined);
  }

  private check(version: string, page: number): void {
    const no = this.known(version, page)?.why;
    if (no instanceof FileRefusedError) throw no;
  }

  private async load(store: ChangeStore, docId: string, without: { history?: false; comments?: false }): Promise<Loaded | null> {
    const now = await loadFor(store, docId, without);
    if (!now) return null;
    const config = (await store.getFontsConfig(docId)) ?? undefined;
    const fonts = await resolveCustomFontBytes(config, this.fetcher, AbortSignal.timeout(FONTS_MS));
    return { now, ids: imageIds(now), fonts, lacking: (fonts?.faces.length ?? 0) < (config?.fonts.length ?? 0) * FACES };
  }

  private async draw(store: ChangeStore, { docId, page, width }: Wanted, version: string, { now, ids, fonts, ...loaded }: Loaded): Promise<Drawn> {
    let { lacking } = loaded;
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
      if (this.known(version, page)?.from === page) this.refused.delete(version);
      return { picture, version: now.version, lacking };
    } catch (e) {
      const ours = e instanceof JobError;
      if (e instanceof FileRefusedError && e.statusCode === 503) throw busy(); // it is about other files, not this one
      if (!ours && !(e instanceof FileRefusedError)) throw e;
      if (ours) this.report("could not draw a page of a document", e);
      // The worker refuses a page for what is on it. What else fails is likely to while the document is
      // laid out, and that takes no less for the pages after this one.
      const onlyThis = e instanceof JobRefused;
      const sure = ours || onlyThis || this.known(version, page) !== undefined;
      const why = ours ? "something in it can't be drawn" : e.message;
      const error = sure
        ? new FileRefusedError(`no picture of this version of the document: ${why}. Ask again when it has changed`)
        : new TryLater(`no picture this time: ${why}. Ask again in a minute`, 60);
      this.refused.set(onlyThis ? `${version} ${page}` : version, { from: page, why: sure ? error : "once" });
      for (const k of this.refused.keys()) {
        if (this.refused.size <= MAX_REFUSED) break;
        this.refused.delete(k);
      }
      throw error;
    }
  }
}
