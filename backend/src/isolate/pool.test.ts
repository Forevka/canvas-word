import { blankDocument, type Document } from "@cw/shared";
import { afterAll, describe, expect, it } from "vitest";
import { FileRefusedError, unpackedSize, WorkerPool } from "./pool";

const pools: WorkerPool[] = [];
const make = (over: Partial<{ size: number; timeoutMs: number; memoryMb: number; maxUnpackedMb: number; queue: number }> = {}): WorkerPool => {
  const p = new WorkerPool({ size: 1, timeoutMs: 20_000, memoryMb: 512, maxUnpackedMb: 300, queue: 10, ...over });
  pools.push(p);
  return p;
};
afterAll(() => Promise.all(pools.map((p) => p.close())));

const doc = (paragraphs = 1): Document => {
  const d = blankDocument();
  const [p] = d.blocks as [Extract<Document["blocks"][number], { kind: "paragraph" }>];
  const style = p.runs[0]?.style ?? { fontFamily: "Georgia", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
  return { ...d, blocks: Array.from({ length: paragraphs }, (_, i) => ({ ...p, id: `p${i}`, runs: [{ text: `Paragraph ${i} with some words in it.`, style }] })) } as Document;
};
const job = (d: Document, format: "docx" | "pdf" = "docx") => ({ doc: d, format, images: {}, fonts: undefined });
const magic = ({ bytes }: { bytes: Uint8Array }): string => String.fromCharCode(...bytes.subarray(0, 2));

/** A ZIP whose directory says its one file is this large. */
function claims(size: number): Uint8Array {
  const v = new DataView(new ArrayBuffer(46 + 1 + 22));
  v.setUint32(0, 0x02014b50, true);
  v.setUint32(24, size, true);
  v.setUint16(28, 1, true);
  v.setUint32(47, 0x06054b50, true);
  v.setUint16(47 + 10, 1, true);
  return new Uint8Array(v.buffer);
}

describe("the file workers", () => {
  it("read and write files, several at a time and more than fit", async () => {
    const pool = make({ size: 2 });
    const made = await Promise.all(Array.from({ length: 6 }, (_, i) => pool.export(job(doc(3), i % 2 ? "pdf" : "docx"))));
    expect(made.map((m) => magic(m))).toEqual(["PK", "%P", "PK", "%P", "PK", "%P"]);
    expect((await pool.import(made[0]!.bytes)).doc.blocks).toHaveLength(3);
    expect(unpackedSize(made[0]!.bytes)).toBeGreaterThan(1000);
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

  it("don't unpack what would fill the memory", async () => {
    const pool = make({ maxUnpackedMb: 1 });
    await expect(pool.import(claims(2 ** 31))).rejects.toMatchObject({ statusCode: 413 });
    expect([unpackedSize(new Uint8Array()), unpackedSize(new Uint8Array(100)), unpackedSize(claims(5))]).toEqual([0, 0, 5]);
  });

  it("don't believe a ZIP that gives two numbers of files", async () => {
    const zip = Uint8Array.from((await make().export(job(doc()))).bytes);
    const honest = unpackedSize(zip);
    expect(honest).toBeGreaterThan(1000);
    const v = new DataView(zip.buffer, zip.byteOffset);
    for (const [here, all] of [[9, 1], [1, 9], [0, 0]]) {
      v.setUint16(zip.length - 22 + 8, here!, true);
      v.setUint16(zip.length - 22 + 10, all!, true);
      expect(unpackedSize(zip)).toBe(honest);
    }
  });

  it("are stopped when they take too long or need too much, and others are not affected", async () => {
    const slow = make({ timeoutMs: 1_500 });
    await slow.export(job(doc())); // started, so that only the work counts
    const endless = slow.export(job(doc(60_000), "pdf"));
    const next = slow.export(job(doc()));
    let ticks = 0;
    const clock = setInterval(() => ticks++, 20);
    await expect(endless).rejects.toMatchObject({ statusCode: 422, message: expect.stringContaining("too long") });
    clearInterval(clock);
    expect(ticks, "this thread kept running").toBeGreaterThan(20);
    expect(magic(await next)).toBe("PK");

    const small = make({ memoryMb: 24 });
    await expect(small.export(job(doc(60_000), "pdf"))).rejects.toMatchObject({ statusCode: 422, message: expect.stringContaining("memory") });
  }, 40_000);

  it("refuse work when too much is waiting", async () => {
    const pool = make({ queue: 1 });
    const [a, b, c] = [pool.export(job(doc())), pool.export(job(doc())), pool.export(job(doc()))];
    await expect(c).rejects.toMatchObject({ statusCode: 503 });
    expect([magic(await a), magic(await b)]).toEqual(["PK", "PK"]);
  });
});
