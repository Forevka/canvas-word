// Runs in processes of their own what a document can make slow: imports, exports, folding
// suggestions into the text, and working out what captions and references say. A file or a
// document from a stranger can be made to take forever or to need all memory, by accident or
// on purpose; here it costs one worker, which is replaced, and everybody else goes on editing.
//
// Not threads: their memory limit doesn't cover byte arrays, gives way to NODE_OPTIONS, and
// a thread could read the server's secrets.
import { fork, type ChildProcess } from "node:child_process";
import { fileURLToPath } from "node:url";
import type { CustomFontPayload } from "@forevka/wordcanvas/export";
import type { runImport } from "@forevka/wordcanvas/import";
import type { BakeMode, Document, ReviewLayer, TocOptions } from "@cw/shared";

interface Jobs {
  import: { input: { bytes: Uint8Array; tracked: boolean }; output: ReturnType<typeof runImport> };
  export: { input: { doc: Document; format: "docx" | "pdf"; images: Record<string, Uint8Array>; fonts: CustomFontPayload | undefined; review?: ReviewLayer | undefined; /** Fold `review` in first. */ bake?: BakeMode; /** Fill the table of contents first. */ toc?: TocOptions }; output: { bytes: Uint8Array; /** Codes of what could not be written as it is. */ warnings: string[] } };
  bake: { input: { doc: Document; review: ReviewLayer; mode: BakeMode }; output: { doc: Document; review: ReviewLayer } };
  text: { input: { doc: Document; review: ReviewLayer; tracked: BakeMode }; output: { text: string; words: number } };
}

/** Far more than any text needs. The callers of an index ask often. */
const TEXT_TIMEOUT_MS = 20_000;

/** The file is the problem, not the server. (With 503 it is neither: too much is going on.) */
export class FileRefusedError extends Error {
  constructor(message: string, readonly statusCode: 400 | 413 | 422 | 503 = 422) {
    super(message);
  }
}

const number = (name: string, fallback: number): number => {
  const n = Number(process.env[name]);
  return Number.isFinite(n) && n > 0 ? n : fallback;
};
const MB = 1024 * 1024;

export class WorkerPool {
  private readonly idle: ChildProcess[] = [];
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
    // Before it is unpacked: the limit on a worker's memory does not cover byte arrays.
    const unpacked = unpackedSize(bytes);
    if (unpacked > this.opts.maxUnpackedMb * MB) return Promise.reject(new FileRefusedError("this file is too large when unpacked", 413));
    return this.run("import", { bytes, tracked });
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

  private async run<K extends keyof Jobs>(kind: K, input: Jobs[K]["input"]): Promise<Jobs[K]["output"]> {
    if (this.busy >= this.opts.size) {
      if (this.waiting.length >= this.opts.queue) throw new FileRefusedError("too many files are being worked on, try again in a minute", 503);
      await new Promise<void>((resolve) => this.waiting.push(resolve)); // keeps the place it is given
    } else this.busy++;
    const worker = this.idle.pop() ?? this.start();
    let healthy = false;
    try {
      const output = await this.work(worker, kind, input);
      healthy = true;
      return output;
    } catch (e) {
      // The worker reported it, so it is fine.
      healthy = e instanceof JobError || e instanceof JobRefused;
      throw e;
    } finally {
      if (healthy) this.idle.push(worker);
      else worker.kill("SIGKILL");
      const next = this.waiting.shift();
      if (next) next();
      else this.busy--;
    }
  }

  private start(): ChildProcess {
    const worker = fork(fileURLToPath(new URL("./worker.mjs", import.meta.url)), {
      execArgv: [`--max-old-space-size=${this.opts.memoryMb}`],
      env: {}, // nothing here is any of its business
      serialization: "advanced", // like postMessage: byte arrays stay byte arrays
      stdio: ["ignore", "inherit", "ignore", "ipc"], // Node's account of running out of memory is long
    });
    rest(worker);
    worker.on("error", () => undefined); // told to whoever waits for it, below
    // If it dies between two jobs, forget it.
    worker.on("exit", () => { const i = this.idle.indexOf(worker); if (i >= 0) this.idle.splice(i, 1); });
    return worker;
  }

  private work<K extends keyof Jobs>(worker: ChildProcess, kind: K, input: Jobs[K]["input"]): Promise<Jobs[K]["output"]> {
    worker.ref();
    worker.channel?.ref();
    return new Promise<Jobs[K]["output"]>((resolve, reject) => {
      const timer = setTimeout(() => done(() => reject(new FileRefusedError("this file takes too long to process"))), kind === "text" ? Math.min(this.opts.timeoutMs, TEXT_TIMEOUT_MS) : this.opts.timeoutMs);
      const onMessage = (m: { output?: Jobs[K]["output"]; error?: string; refused?: 400 | 422 }): void =>
        done(() => (m.error === undefined ? resolve(m.output!) : reject(m.refused ? new JobRefused(m.error, m.refused) : new JobError(m.error))));
      const onError = (e: Error): void => done(() => reject(e));
      // Node aborts when its memory runs out, and the system kills whoever takes too much.
      const onExit = (code: number | null, signal: string | null): void => done(() => reject(signal === "SIGABRT" || signal === "SIGKILL" || code === 134
        ? new FileRefusedError("this file needs too much memory to process") : new Error(`a file worker ended with ${signal ?? code}`)));
      const done = (settle: () => void): void => {
        clearTimeout(timer);
        worker.off("message", onMessage).off("error", onError).off("exit", onExit);
        rest(worker);
        settle();
      };
      worker.on("message", onMessage).on("error", onError).on("exit", onExit);
      worker.send({ kind, input }, (e) => e && onError(e));
    });
  }

  async close(): Promise<void> {
    for (const w of this.idle.splice(0)) w.kill();
  }
}

/** One that waits for work doesn't keep the server alive. */
function rest(worker: ChildProcess): void {
  worker.unref();
  worker.channel?.unref();
}

/** The job failed, in an orderly way. That is a fault of ours, and it would fail again. */
export class JobError extends Error {}
/** The importer says that this is not a document it can read. */
class JobRefused extends FileRefusedError {}

/** What a ZIP says its files add up to. The reader allocates exactly that. 0 for anything
 *  that isn't a ZIP, which the import refuses itself.
 *
 *  The end record has the number of files twice, and one that lies may give two answers. So
 *  neither is believed: whatever looks like an entry of the directory counts. */
export function unpackedSize(zip: Uint8Array): number {
  const v = new DataView(zip.buffer, zip.byteOffset, zip.byteLength);
  let end = zip.length - 22;
  while (end >= 0 && end > zip.length - 65_558 && v.getUint32(end, true) !== 0x06054b50) end--;
  if (end < 0 || v.getUint32(end, true) !== 0x06054b50) return 0;
  let at = v.getUint32(end + 16, true);
  let total = 0;
  while (at + 46 <= zip.length && v.getUint32(at, true) === 0x02014b50) {
    total += v.getUint32(at + 24, true);
    at += 46 + v.getUint16(at + 28, true) + v.getUint16(at + 30, true) + v.getUint16(at + 32, true);
  }
  return total;
}

/** One for the process: the limits are about the machine. */
export const files = new WorkerPool();
