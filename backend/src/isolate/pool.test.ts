import type { ChildProcess } from "node:child_process";
import { blankDocument, type Document } from "@cw/shared";
import { strToU8, zipSync } from "fflate";
import { afterAll, describe, expect, it, vi } from "vitest";
import { errorIn, FileRefusedError, WorkerPool } from "./pool";

vi.setConfig({ testTimeout: 300_000 }); // to start a worker takes a while on a busy computer
const pools: WorkerPool[] = [];
const make = (over: Partial<{ size: number; timeoutMs: number; memoryMb: number; maxUnpackedMb: number; queue: number }> = {}): WorkerPool => {
  const p = new WorkerPool({ size: 1, timeoutMs: 100_000, memoryMb: 512, maxUnpackedMb: 300, queue: 10, ...over });
  pools.push(p);
  return p;
};
afterAll(() => Promise.all(pools.map((p) => p.close())));

/** The processes that a pool starts from now on. */
const started = (pool: WorkerPool): ChildProcess[] => {
  const inside = pool as unknown as { start(idle: ChildProcess[]): ChildProcess };
  const start = inside.start.bind(pool);
  const all: ChildProcess[] = [];
  inside.start = (idle) => {
    all.push(start(idle));
    return all.at(-1)!;
  };
  return all;
};

const doc = (paragraphs = 1): Document => {
  const d = blankDocument();
  const [p] = d.blocks as [Extract<Document["blocks"][number], { kind: "paragraph" }>];
  const style = p.runs[0]?.style ?? { fontFamily: "Georgia", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
  return { ...d, blocks: Array.from({ length: paragraphs }, (_, i) => ({ ...p, id: `p${i}`, runs: [{ text: `Paragraph ${i} with some words in it.`, style }] })) } as Document;
};
const job = (d: Document, format: "docx" | "pdf" = "docx") => ({ doc: d, format, images: {}, fonts: undefined });
const magic = ({ bytes }: { bytes: Uint8Array }): string => String.fromCharCode(...bytes.subarray(0, 2));

/** A Word document with this in it. */
const word = (body: string): Uint8Array =>
  zipSync({
    "[Content_Types].xml": strToU8("<Types/>"),
    "word/document.xml": strToU8(`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}</w:body></w:document>`),
  });

describe("the file workers", () => {
  it("read and write files, several at a time and more than fit", async () => {
    const pool = make({ size: 2 });
    const made = await Promise.all(Array.from({ length: 6 }, (_, i) => pool.export(job(doc(3), i % 2 ? "pdf" : "docx"))));
    expect(made.map((m) => magic(m))).toEqual(["PK", "%P", "PK", "%P", "PK", "%P"]);
    expect((await pool.import(made[0]!.bytes)).doc.blocks).toHaveLength(3);
  });

  it("work out texts and fold in suggestions", async () => {
    const pool = make();
    const at = { start: { blockId: "p0", offset: 0 }, end: { blockId: "p0", offset: 10 } };
    const review = { docId: "", baseVersion: 0, threads: [], suggestions: [{ id: "s", kind: "delete" as const, anchor: at, author: { id: "a", firstName: "A", lastName: "" }, createdAt: 1 }] };
    expect(await pool.text({ doc: doc(), review, tracked: "accept" })).toEqual({ text: "0 with some words in it.", words: 6 });
    expect((await pool.text({ doc: doc(), review, tracked: "reject" })).words).toBe(7);
    const left = await pool.bake(doc(), review, "accept");
    expect([left.doc.blocks[0], left.review.suggestions]).toMatchObject([{ runs: [{ text: "0 with some words in it." }] }, []]);
    // More than the server would want to hold.
    const long = doc();
    (long.blocks[0] as { runs: { text: string }[] }).runs[0]!.text = "x".repeat(33 * 1024 * 1024);
    await expect(pool.text({ doc: long, review: { ...review, suggestions: [] }, tracked: "accept" })).rejects.toMatchObject({ statusCode: 422, message: expect.stringContaining("too much text") });
    expect((await pool.text({ doc: doc(), review, tracked: "accept" })).words).toBe(6);
  });

  it("report what can't be read, and go on", async () => {
    const pool = make();
    await expect(pool.import(new TextEncoder().encode("not a document"))).rejects.toMatchObject({ statusCode: 400 });
    // Ours, not the file's.
    const broken = (pool as unknown as { run(kind: string, input: object): Promise<unknown> }).run("no such job", {});
    await expect(broken).rejects.toThrow();
    await expect(broken).rejects.not.toBeInstanceOf(FileRefusedError);
    expect(magic(await pool.export(job(doc())))).toBe("PK");
  });

  it("refuse what would fill the memory, and go on", async () => {
    const pool = make({ maxUnpackedMb: 1 });
    const text = word(`<w:p><w:r><w:t>${"word ".repeat(400_000)}</w:t></w:r></w:p>`);
    expect(text.length).toBeLessThan(20_000);
    await expect(pool.import(text)).rejects.toMatchObject({ statusCode: 422, message: expect.stringContaining("too large") });
    const small = make();
    // 60 kB, which took more than a gigabyte.
    await expect(small.import(word("<w:p/>".repeat(4_000_000)))).rejects.toMatchObject({ statusCode: 422, message: expect.stringContaining("too much") });
    expect((await small.import(word("<w:p/>".repeat(300_000)))).doc.blocks).toHaveLength(300_000);
  });

  it("don't believe what a ZIP says about its sizes", async () => {
    const zip = word(`<w:p><w:r><w:t>${"word ".repeat(400_000)}</w:t></w:r></w:p>`);
    const v = new DataView(zip.buffer, zip.byteOffset);
    for (let at = v.getUint32(zip.length - 6, true); v.getUint32(at, true) === 0x02014b50; at += 46 + v.getUint16(at + 28, true)) v.setUint32(at + 24, 100, true);
    await expect(make({ maxUnpackedMb: 1 }).import(zip)).rejects.toMatchObject({ statusCode: 422 });
    expect((await make().import(zip)).doc.blocks).toMatchObject([{ runs: [{ text: expect.stringMatching(/^(word ){400000}$/) }] }]);
  });

  it("are stopped when they take too long or need too much, and others are not affected", async () => {
    const slow = make();
    await slow.export(job(doc())); // started, so that only the work counts
    const { opts } = slow as unknown as { opts: { timeoutMs: number } };
    opts.timeoutMs = 500;
    // 3 kB that take seconds to read: with a large one, this thread would be busy sending it.
    const endless = slow.import(word("<w:p/>".repeat(300_000)));
    opts.timeoutMs = 100_000; // the next one has to start another worker
    const next = slow.export(job(doc()));
    let ticks = 0;
    const clock = setInterval(() => ticks++, 20);
    await expect(endless).rejects.toMatchObject({ statusCode: 422, message: expect.stringContaining("too long") });
    clearInterval(clock);
    expect(ticks, "this thread kept running").toBeGreaterThan(0); // how often depends on what else is running
    expect(magic(await next)).toBe("PK");

    // Less, and it couldn't start here: from the sources a worker has tsx, whose thread has the same limit.
    const small = make({ memoryMb: 256 });
    await small.export(job(doc()));
    await expect(small.export(job(doc(120_000), "pdf"))).rejects.toMatchObject({ statusCode: 422, message: expect.stringContaining("memory") });
  });

  it("say why one ended, if it wasn't for the document, and go on", async () => {
    const pool = make();
    const workers = started(pool);
    // While it loads what it needs for its first job, so that it ends in the middle of that one.
    const failed = pool.export(job(doc(3))).then(() => undefined, (e: Error) => e);
    workers[0]!.send({ images: {} }); // nobody asked for them
    const e = await failed;
    expect(e).not.toBeInstanceOf(FileRefusedError);
    expect(e!.message).toBe("a file worker ended with 1: TypeError");
    expect(magic(await pool.export(job(doc())))).toBe("PK");
  });

  it("say of an error only its kind, not what it quotes from a document", () => {
    const said = (message: string): string => `file:///app/worker.mjs:64\n  if (images) return supplied(images);\n              ^\n\n${message}\n    at process.<anonymous> (file:///app/worker.mjs:64:22)\n\nNode.js v22.16.0\n`;
    const quoted = ["Anna", "", "at dinner with Anna 10:30:00", "    at file:///Anna's-secret:1:2", "    at Anna (/home/anna.js:1:2)", "AnnaError: Anna", "Error [Anna]: Anna", "TypeErrorAnna", " TypeError: Anna"].join("\n");
    expect(errorIn(said(`RangeError: ${quoted}`))).toBe("RangeError");
    expect(errorIn(said(`Error [ERR_WORKER_OUT_OF_MEMORY]: ${quoted}`).replaceAll("\n", "\r\n"))).toBe("Error [ERR_WORKER_OUT_OF_MEMORY]");
    // One that was only told of comes before the one that ended it.
    expect(errorIn(`Error: Anna\n    at x (file:///app/a.js:1:2)\n${said("TypeError: Anna")}`)).toBe("TypeError");
    expect(errorIn(said(`RuntimeError: ${quoted}`))).toBe("RuntimeError"); // of WebAssembly
    expect(errorIn(said(`Error [ERR_HTTP2_ERROR]: ${quoted}`))).toBe("Error [ERR_HTTP2_ERROR]");
    expect(errorIn(quoted)).toBeUndefined();
  });

  it("go on with exports while a picture hangs, and stop that one", async () => {
    const pool = make({ size: 2, timeoutMs: 6_000 });
    const workers = started(pool);
    await Promise.all([pool.export(job(doc())), pool.export(job(doc()))]); // both have started
    const d = doc();
    d.blocks.push({ kind: "image", id: "i", revision: 0, src: "x", widthPx: 10, heightPx: 10, align: "left" } as Document["blocks"][number]);
    const input = { doc: d, review: { docId: "", baseVersion: 0, suggestions: [], threads: [] }, fonts: undefined, page: 1, width: 100 };
    let over = false;
    const picture = pool.picture(input, () => new Promise(() => undefined)).finally(() => (over = true)); // its image never comes
    const refused = expect(picture).rejects.toMatchObject({ statusCode: 422, message: expect.stringContaining("too long") });
    for (let i = 0; i < 3; i++) expect(magic(await pool.export(job(doc(), "pdf")))).toBe("%P");
    expect(over).toBe(false);
    await refused;
    expect(workers.map((w) => w.killed)).toEqual([false, false, true]);
    expect((await pool.picture({ ...input, doc: doc() }, async () => ({})))!.width).toBe(100);
  });

  it("draw pictures in a process with less memory, one of those that may work at a time", async () => {
    const pool = make({ size: 1, memoryMb: 700 });
    const workers = started(pool);
    const input = { doc: doc(), review: { docId: "", baseVersion: 0, suggestions: [], threads: [] }, fonts: undefined, page: 1, width: 100 };
    const order: string[] = [];
    const pictured = { ...input, doc: { ...doc(), blocks: [{ kind: "image", id: "i", revision: 0, src: "x", widthPx: 10, heightPx: 10, align: "left" }] } as Document };
    const picture = pool.picture(pictured, async () => (order.push(`${workers.length} at work`), {})).then(() => order.push("picture"));
    const file = pool.export(job(doc())).then(() => order.push("file"));
    await Promise.all([picture, file]);
    expect(order).toEqual(["1 at work", "picture", "file"]);
    // Both are kept.
    await pool.picture(input, async () => ({}));
    await pool.export(job(doc()));
    expect(workers.map((w) => w.spawnargs.find((a) => a.startsWith("--max-old-space-size")))).toEqual(["--max-old-space-size=512", "--max-old-space-size=700"]);
  });

  it("don't let a picture wait long for large files, while a file waits as long as it takes", async () => {
    const pool = make();
    const inner = pool as unknown as { busy: number; waiting: unknown[]; run: (kind: string, input: unknown) => Promise<unknown> };
    await pool.export(job(doc()));
    vi.useFakeTimers();
    try {
      inner.busy = 1; // somebody else's
      const picture = inner.run("picture", {});
      const file = pool.export(job(doc()));
      const refused = expect(picture).rejects.toMatchObject({ statusCode: 503 });
      expect(inner.waiting).toHaveLength(2);
      await vi.advanceTimersByTimeAsync(9_999);
      expect(inner.waiting).toHaveLength(2);
      await vi.advanceTimersByTimeAsync(1);
      await refused;
      await vi.advanceTimersByTimeAsync(3_600_000);
      expect(inner.waiting).toHaveLength(1);
      vi.useRealTimers();
      (inner.waiting.shift() as () => void)();
      expect(magic(await file)).toBe("PK");
      expect(inner.busy).toBe(0);
    } finally {
      vi.useRealTimers();
    }
  });

  it("go on when one couldn't be started", async () => {
    const pool = make();
    const start = vi.spyOn(pool as unknown as { start: () => unknown }, "start").mockImplementationOnce(() => { throw Object.assign(new Error("spawn ENOMEM"), { code: "ENOMEM" }); });
    const first = pool.export(job(doc()));
    const second = pool.export(job(doc())); // waits for the only place
    await expect(first).rejects.toMatchObject({ code: "ENOMEM" });
    expect(magic(await second)).toBe("PK");
    expect((pool as unknown as { busy: number }).busy).toBe(0);
    expect(start).toHaveBeenCalledTimes(2);
  });

  it("refuse work when too much is waiting", async () => {
    const pool = make({ queue: 1 });
    const [a, b, c] = [pool.export(job(doc())), pool.export(job(doc())), pool.export(job(doc()))];
    await expect(c).rejects.toMatchObject({ statusCode: 503 });
    expect([magic(await a), magic(await b)]).toEqual(["PK", "PK"]);
  });
});
