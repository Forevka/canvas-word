// Runs in processes of their own what a document can make slow: imports, exports, folding
// suggestions into the text, holding a file against the document it takes the place of, and
// working out what captions and references say. A file or a
// document from a stranger can be made to take forever or to need all memory, by accident or
// on purpose; here it costs one worker, which is replaced, and everybody else goes on editing.
//
// Not threads: their memory limit doesn't cover byte arrays, gives way to NODE_OPTIONS, and
// a thread could read the server's secrets.
import { fork, type ChildProcess } from "node:child_process";
import { createRequire } from "node:module";
import type { Socket } from "node:net";
import { fileURLToPath, pathToFileURL } from "node:url";
import type { CustomFontPayload } from "@forevka/wordcanvas/export";
import type { ImportLimits, runImport } from "@forevka/wordcanvas/import";
import type { Picture, PictureInput } from "./picture";
import type { BakeMode, Document, LaterVersion, ReviewLayer, TocOptions } from "@cw/shared";

interface Reviewed {
  doc: Document;
  review: ReviewLayer;
}

interface Jobs {
  import: { input: { bytes: Uint8Array; tracked: boolean; limits: ImportLimits }; output: ReturnType<typeof runImport> };
  export: { input: { doc: Document; format: "docx" | "pdf"; images: Record<string, Uint8Array>; fonts: CustomFontPayload | undefined; review?: ReviewLayer | undefined; /** Fold `review` in first. */ bake?: BakeMode; /** Fill the table of contents first. */ toc?: TocOptions }; output: { bytes: Uint8Array; /** Codes of what could not be written as it is. */ warnings: string[] } };
  bake: { input: { doc: Document; review: ReviewLayer; mode: BakeMode }; output: { doc: Document; review: ReviewLayer } };
  text: { input: { doc: Document; review: ReviewLayer; tracked: BakeMode }; output: { text: string; words: number } };
  /** Null if there is no such page. */
  picture: { input: PictureInput; output: Picture | null };
  later: { input: { now: Reviewed; file: Reviewed; own: Reviewed; siteId: string }; output: LaterVersion };
}

/** From the sources, a worker has to read TypeScript as well (later.ts). */
const FROM_SOURCES = import.meta.url.endsWith(".ts") ? ["--import", pathToFileURL(createRequire(import.meta.url).resolve("tsx")).href] : [];

/** Far more than these need. The callers of an index ask often, and so does a page full of pictures. */
const SHORT_MS: { [K in keyof Jobs]?: number } = { text: 20_000, picture: 15_000 };

/** Pictures have a process of their own, with less memory: PDFium takes some besides, and nobody waits
 *  for one as for a file. */
const PICTURE_MB = 512;

/** Whoever wants a file waits as long as it takes. Whoever only looks had better come again. */
const PATIENCE_MS: { [K in keyof Jobs]?: number } = { picture: 10_000 };

/** Gets a worker the images that it asks for. */
type ImagesOf = (ids: string[]) => Promise<Record<string, Uint8Array>>;

/** What the workers wrote to stderr in their last job, or the end of it. What comes late counts for
 *  the next one: only the log is wrong then. */
const lastWords = new WeakMap<ChildProcess, string>();
/** The kind of the last error in that, which is the one that ended it. Nothing else goes into the log: the
 *  message can quote the document, also with lines that look like Node's. */
export const errorIn = (stderr: string): string | undefined =>
  stderr.match(/^(?:Aggregate|Compile|Eval|Link|Range|Reference|Runtime|Syntax|Type|URI)?Error(?: \[ERR_[A-Z0-9_]+\])?(?=:|\r?$)/gm)?.at(-1);

/** The file is the problem, not the server. (With 503 it is neither: too much is going on.) */
export class FileRefusedError extends Error {
  constructor(message: string, readonly statusCode: 400 | 422 | 503 = 422) {
    super(message);
  }
}

const number = (name: string, fallback: number): number => {
  const n = Number(process.env[name]);
  return Number.isFinite(n) && n > 0 ? n : fallback;
};
const MB = 1024 * 1024;

export class WorkerPool {
  private readonly idle: Record<"files" | "pictures", ChildProcess[]> = { files: [], pictures: [] };
  private busy = 0;
  private readonly waiting: (() => void)[] = [];

  constructor(
    private readonly opts = {
      size: number("EXPORT_CONCURRENCY", 2),
      timeoutMs: number("FILE_JOB_TIMEOUT_MS", 60_000),
      memoryMb: number("FILE_JOB_MEMORY_MB", 1024),
      maxUnpackedMb: number("FILE_MAX_UNPACKED_MB", 300),
      queue: number("FILE_JOB_QUEUE", 200),
    },
  ) {}

  /** Read a .docx. `tracked` keeps its tracked changes and comments. */
  import(bytes: Uint8Array, tracked = false): Promise<Jobs["import"]["output"]> {
    // The limit on a worker's memory does not cover byte arrays, which is what is unpacked. And
    // it had better not be reached: some of it is for the worker itself.
    const limits = { unpacked: this.opts.maxUnpackedMb * MB, heap: this.opts.memoryMb * MB * 0.85 };
    return this.run("import", { bytes, tracked, limits });
  }
  export(input: Jobs["export"]["input"]): Promise<Jobs["export"]["output"]> {
    return this.run("export", input);
  }
  /** Accept or reject all suggestions. */
  async bake(doc: Document, review: ReviewLayer, mode: BakeMode): Promise<Jobs["bake"]["output"]> {
    return review.suggestions.length === 0 ? { doc, review } : this.run("bake", { doc, review, mode });
  }
  /** What a document says, and how many words that is. */
  text(input: Jobs["text"]["input"]): Promise<Jobs["text"]["output"]> {
    return this.run("text", input);
  }
  /** A page as a PNG. Only the images on that page are asked for. */
  picture(input: PictureInput, imagesOf: ImagesOf): Promise<Picture | null> {
    return this.run("picture", input, imagesOf);
  }
  /** What a document becomes with a file in its place (laterVersion). */
  later(now: Reviewed, file: Reviewed, own: Reviewed, siteId: string): Promise<Jobs["later"]["output"]> {
    const only = ({ doc, review }: Reviewed): Reviewed => ({ doc, review });
    return this.run("later", { now: only(now), file: only(file), own: only(own), siteId });
  }

  private async run<K extends keyof Jobs>(kind: K, input: Jobs[K]["input"], imagesOf?: ImagesOf): Promise<Jobs[K]["output"]> {
    if (this.busy >= this.opts.size) {
      if (this.waiting.length >= this.opts.queue) throw new FileRefusedError("too many files are being worked on, try again in a minute", 503);
      await this.turn(PATIENCE_MS[kind]); // keeps the place it is given
    } else this.busy++;
    const idle = this.idle[kind === "picture" ? "pictures" : "files"];
    let worker: ChildProcess | undefined;
    let healthy = false;
    try {
      worker = idle.pop() ?? this.start(idle); // which can fail, as when the machine has no memory left
      const output = await this.work(worker, kind, input, imagesOf);
      healthy = true;
      return output;
    } catch (e) {
      // The worker reported it, so it is fine.
      healthy = e instanceof JobError || e instanceof JobRefused;
      throw e;
    } finally {
      if (worker && healthy) idle.push(worker);
      else worker?.kill("SIGKILL");
      const next = this.waiting.shift();
      if (next) next();
      else this.busy--;
    }
  }

  private turn(patience?: number): Promise<void> {
    return new Promise<void>((resolve, reject) => {
      const go = (): void => (clearTimeout(timer), resolve());
      const timer = patience && setTimeout(() => {
        this.waiting.splice(this.waiting.indexOf(go), 1);
        reject(new FileRefusedError("large files are being worked on, try again in a few seconds", 503));
      }, patience);
      this.waiting.push(go);
    });
  }

  private start(idle: ChildProcess[]): ChildProcess {
    const memoryMb = idle === this.idle.pictures ? Math.min(PICTURE_MB, this.opts.memoryMb) : this.opts.memoryMb;
    const worker = fork(fileURLToPath(new URL("./worker.mjs", import.meta.url)), {
      execArgv: [`--max-old-space-size=${memoryMb}`, ...FROM_SOURCES],
      env: {}, // nothing here is any of its business
      serialization: "advanced", // like postMessage: byte arrays stay byte arrays
      stdio: ["ignore", "inherit", "pipe", "ipc"],
    });
    worker.stderr?.setEncoding("utf8").on("data", (s: string) => lastWords.set(worker, `${lastWords.get(worker) ?? ""}${s}`.slice(-4000)));
    rest(worker);
    worker.on("error", () => undefined); // told to whoever waits for it, below
    // If it dies between two jobs, forget it.
    worker.on("exit", () => { const i = idle.indexOf(worker); if (i >= 0) idle.splice(i, 1); });
    return worker;
  }

  private work<K extends keyof Jobs>(worker: ChildProcess, kind: K, input: Jobs[K]["input"], imagesOf?: ImagesOf): Promise<Jobs[K]["output"]> {
    worker.ref();
    worker.channel?.ref();
    (worker.stderr as Socket | null)?.ref();
    lastWords.delete(worker);
    return new Promise<Jobs[K]["output"]>((resolve, reject) => {
      const timer = setTimeout(() => done(() => reject(new FileRefusedError("this file takes too long to process"))), Math.min(this.opts.timeoutMs, SHORT_MS[kind] ?? Infinity));
      const onMessage = (m: { output?: Jobs[K]["output"]; error?: string; refused?: 400 | 422; wants?: string[] }): void => {
        if (m.wants) {
          const send = (images: Record<string, Uint8Array>): void => void (settled || worker.send({ images }, (e) => e && onError(e)));
          return void (imagesOf?.(m.wants) ?? Promise.resolve({})).then(send, onError);
        }
        done(() => (m.error === undefined ? resolve(m.output!) : reject(m.refused ? new JobRefused(m.error, m.refused) : new JobError(m.error))));
      };
      const onError = (e: Error): void => done(() => reject(e));
      // Node aborts when its memory runs out, and the system kills whoever takes too much.
      const onExit = (code: number | null, signal: string | null): void => done(() => reject(signal === "SIGABRT" || signal === "SIGKILL" || code === 134
        ? new FileRefusedError("this file needs too much memory to process") : new Error([`a file worker ended with ${signal ?? code}`, errorIn(lastWords.get(worker) ?? "")].filter(Boolean).join(": "))));
      let settled = false; // the worker may be at another job by now
      const done = (settle: () => void): void => {
        settled = true;
        clearTimeout(timer);
        worker.off("message", onMessage).off("error", onError).off("close", onExit);
        rest(worker);
        settle();
      };
      worker.on("message", onMessage).on("error", onError).on("close", onExit); // when all it wrote is here
      worker.send({ kind, input }, (e) => e && onError(e));
    });
  }

  async close(): Promise<void> {
    for (const idle of Object.values(this.idle)) for (const w of idle.splice(0)) w.kill();
  }
}

/** One that waits for work doesn't keep the server alive. */
function rest(worker: ChildProcess): void {
  worker.unref();
  worker.channel?.unref();
  (worker.stderr as Socket | null)?.unref();
}

/** The job failed, in an orderly way. That is a fault of ours, and it would fail again. */
export class JobError extends Error {}
/** The importer says that this is not a document it can read. */
export class JobRefused extends FileRefusedError {}

/** One for the process: the limits are about the machine. */
export const files = new WorkerPool();
