// Do collaborators always end up with the same document? Real SyncClients talk to the
// real server over real sockets, making random edits, while latency varies,
// connections drop at the worst moments, and the server restarts.
//
// This lives outside src/ because it pulls in the editor's sync layer from source.
// Set SEEDS to run more rounds, or SEED to repeat one.
import type { AddressInfo } from "node:net";
import type { FastifyInstance } from "fastify";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import {
  acceptAllSuggestions, adoptDocument, applyEdit, applyReviewOp, captionNumberSpec, completeOp, emptyReview, freshId, mapReviewAnchors, rejectAllSuggestions, resolveReferences, serializeDocument, textOfRuns, tryApplyEdit,
  type Block, type Change, type CharStyle, type Document, type Op, type Paragraph, type ReviewLayer, type ReviewOp, type TableBlock,
} from "@cw/shared";
import { afterAll, afterEach, beforeAll, describe, expect, it, vi } from "vitest";
import { WebSocket as NodeWebSocket } from "ws";
import { SyncClient, type ConnectionState, type SyncEditor } from "../../frontend/src/sync/SyncClient";
import { intercept } from "../../frontend/src/review/intercept";
import { createApp } from "../src/app";
import { newApiToken } from "../src/auth/apiToken";
import { createPool } from "../src/db";
import { RedisRooms } from "../src/realtime/RedisRooms";
import { PgChangeStore, type ChangeStore } from "../src/store/ChangeStore";
import { CHECKPOINT_EVERY, loadWithReview } from "../src/store/history";
import { MemoryChangeStore } from "../src/store/memoryStore";

// ---- a repeatable random source ------------------------------------------------

class Rng {
  constructor(private s: number) {}
  next(): number {
    this.s = (this.s + 0x6d2b79f5) | 0;
    let t = Math.imul(this.s ^ (this.s >>> 15), 1 | this.s);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 2 ** 32;
  }
  int(n: number): number {
    return Math.floor(this.next() * n);
  }
  pick<T>(xs: readonly T[]): T {
    return xs[this.int(xs.length)]!;
  }
  chance(p: number): boolean {
    return this.next() < p;
  }
}
const sleep = (ms: number): Promise<void> => new Promise((r) => setTimeout(r, ms));

// ---- a slow, unreliable socket -------------------------------------------------

let net = new Rng(1);
/** Chance that sending or receiving a message kills the connection. */
let dropRate = 0;
const sockets = new Set<FlakySocket>();
class FlakySocket {
  static OPEN = 1;
  onopen: (() => void) | null = null;
  onmessage: ((e: { data: string }) => void) | null = null;
  onclose: ((e: { code: number; reason: string }) => void) | null = null;
  private readonly ws: NodeWebSocket;
  private out: Promise<void> = Promise.resolve();
  private in: Promise<void> = Promise.resolve();
  constructor(url: string) {
    sockets.add(this);
    this.ws = new NodeWebSocket(url);
    this.ws.on("open", () => this.onopen?.());
    this.ws.on("error", () => {});
    this.ws.on("message", (d) => {
      const data = String(d);
      this.in = this.in.then(() => sleep(net.int(4))).then(() => {
        if (net.chance(dropRate)) this.kill();
        else if (this.readyState === 1) this.onmessage?.({ data });
      });
    });
    this.ws.on("close", (code, reason) => {
      sockets.delete(this);
      this.onclose?.({ code, reason: String(reason) });
    });
  }
  get readyState(): number {
    return this.ws.readyState;
  }
  send(d: string): void {
    this.out = this.out.then(() => sleep(net.int(4))).then(() => {
      if (this.ws.readyState !== 1) return;
      this.ws.send(d);
      // Dies after the server got it but before the answer: the nasty case.
      if (net.chance(dropRate)) this.kill();
    });
  }
  close(): void {
    this.ws.close();
  }
  kill(): void {
    this.ws.terminate();
  }
}

// ---- an editor without a screen ------------------------------------------------

const S: CharStyle = { fontFamily: "Georgia", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
const P = { align: "left" as const, lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };
const para = (id: string, text: string): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: S }], style: P });
const table = (id: string): TableBlock =>
  ({ kind: "table", id, revision: 0, colFractions: [0.5, 0.5], rows: [0, 1].map((r) => ({ cells: [0, 1].map((c) => ({ id: `${id}-${r}${c}`, blocks: [para(`${id}-p${r}${c}`, "cell")] })) })) }) as unknown as TableBlock;
const startDoc = (): Document =>
  ({
    section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
    blocks: [para("a", "The first paragraph."), para("b", "A second one here."), table("t"), para("c", "And the last.")],
    bookmarks: { mark: { start: { blockId: "b", offset: 2 }, end: { blockId: "b", offset: 8 } } },
  }) as Document;

const paragraphs = (blocks: Block[]): Paragraph[] =>
  blocks.flatMap((b) => (b.kind === "paragraph" ? [b] : b.kind === "table" ? b.rows.flatMap((r) => r.cells.flatMap((c) => paragraphs(c.blocks))) : []));
const allText = (d: Document): string => paragraphs(d.blocks).map((p) => textOfRuns(p.runs)).join("\n");

class HeadlessEditor implements SyncEditor {
  doc: Document;
  review: ReviewLayer;
  sync!: SyncClient;
  states: ConnectionState[] = [];
  refused: string[] = [];
  constructor(doc: Document, docId: string) {
    this.doc = doc;
    this.review = emptyReview(docId);
  }
  getDocument(): Document {
    return this.doc;
  }
  applyRemote(next: Document, via: Op[]): void {
    let d = this.doc;
    for (const op of via) d = this.moveAnchors(d, op);
    this.doc = adoptDocument(this.doc, next);
  }
  private moveAnchors(d: Document, op: Op): Document {
    const res = tryApplyEdit(d, op);
    if (res) this.review = mapReviewAnchors(this.review, res.mapPosition);
    return res?.doc ?? d;
  }
  getReview(): ReviewLayer {
    return this.review;
  }
  seedReview(layer: ReviewLayer): void {
    this.review = layer;
  }
  applyRemoteReviewOp(op: ReviewOp): void {
    this.review = applyReviewOp(this.review, op).layer;
  }
  setPeerPresence(): void {}
  removePeer(): void {}

  edit(...ops: Op[]): void {
    const done: Op[] = [];
    for (const raw of ops) {
      const op = completeOp(this.doc, raw);
      const res = applyEdit(this.doc, op);
      this.doc = res.doc;
      this.review = mapReviewAnchors(this.review, res.mapPosition);
      done.push(op);
    }
    this.sync.localEdit(done);
  }
  comment(op: ReviewOp): void {
    this.applyRemoteReviewOp(op);
    this.sync.localReviewOp(op);
  }
}

// ---- random editing ------------------------------------------------------------

let words = 0;
/** What the editor sends for a caption. The number is only what this client sees now. */
function insertCaption(e: HeadlessEditor, index: number): void {
  const [id, fieldId] = [freshId(), freshId()];
  const caption: Paragraph = { ...para(id, ""), runs: [{ text: "Figure ", style: S }, { text: "1", style: { ...S, fieldId } }, { text: ": A caption", style: S }] };
  e.edit(
    { type: "setField", id: fieldId, def: { id: fieldId, name: "SEQ", kind: "builtin", instruction: "SEQ Figure", spec: captionNumberSpec("Figure") } },
    { type: "insertBlock", index, block: caption },
  );
}

/** One random edit. `keep` leaves out everything that removes text, and returns the
 *  word it typed, if any. */
function randomEdit(e: HeadlessEditor, rng: Rng, keep: boolean): string | null {
  const ps = paragraphs(e.doc.blocks);
  const p = rng.pick(ps);
  const text = textOfRuns(p.runs);
  // Between words, so that a word typed here is not inside another.
  const spots = [0, ...[...text.matchAll(/ /g)].map((m) => m.index + 1), text.length];
  const at = { blockId: p.id, offset: rng.pick(spots) };
  const roll = rng.int(keep ? 11 : 18);
  if (roll <= 3) {
    // Several ops in one edit, each building on the last.
    const word = `w${words++}x`;
    let offset = at.offset;
    const ops: Op[] = [...`${word} `].map((ch) => ({ type: "insertText", at: { blockId: p.id, offset: offset++ }, text: ch }));
    e.edit(...ops);
    return word;
  }
  if (roll === 4) e.edit({ type: "splitParagraph", at, newBlockId: freshId() });
  else if (roll === 5 || roll === 6) {
    const body = e.doc.blocks;
    const i = body.findIndex((b, k) => k > 0 && b.kind === "paragraph" && body[k - 1]!.kind === "paragraph");
    if (i > 0) e.edit({ type: "mergeParagraphs", firstBlockId: body[i - 1]!.id });
  } else if (roll === 7 || roll === 8) {
    const [from, to] = [Math.min(at.offset, text.length), text.length];
    e.edit({ type: "setRuns", blockId: p.id, runs: [{ text: text.slice(0, from), style: S }, { text: text.slice(from, to), style: { ...S, bold: rng.chance(0.5) } }].filter((r) => r.text) });
  } else if (roll === 9) {
    e.edit({ type: "setParaStyle", blockId: p.id, patch: rng.chance(0.5) ? { list: { listId: "l", level: rng.int(3) } } : ({ list: undefined } as never) });
  } else if (roll === 10) {
    const where = e.doc.blocks;
    if (rng.chance(0.5)) insertCaption(e, rng.int(where.length + 1));
    else e.edit({ type: "insertBlock", index: rng.int(where.length + 1), block: para(freshId(), "new block ") });
  } else if (roll <= 13) {
    const end = rng.pick(spots);
    if (end !== at.offset) e.edit({ type: "deleteRange", blockId: p.id, start: Math.min(at.offset, end), end: Math.max(at.offset, end) });
  } else if (roll === 14) {
    if (e.doc.blocks.length > 3) e.edit({ type: "removeBlock", blockId: rng.pick(e.doc.blocks).id });
  } else {
    const t = e.doc.blocks.find((b): b is TableBlock => b.kind === "table");
    if (!t) return null;
    const row = (): TableBlock["rows"][number] => ({ cells: t.rows[0]!.cells.map(() => ({ id: freshId(), blocks: [para(freshId(), "row")] })) }) as never;
    if (roll === 15) e.edit({ type: "insertTableRow", tableId: t.id, rowIndex: rng.int(t.rows.length + 1), row: row() });
    else if (roll === 16 && t.rows.length > 1) e.edit({ type: "removeTableRow", tableId: t.id, rowIndex: rng.int(t.rows.length) });
    else e.edit({ type: "setRowHeight", tableId: t.id, rowIndex: rng.int(t.rows.length), height: { value: rng.int(90), rule: "atLeast" } as never });
  }
  return null;
}

// ---- the harness ---------------------------------------------------------------

const pool = createPool();
const dbUp = !process.env.SKIP_DB_TESTS && (await pool.query("SELECT 1").then(() => true, () => false));
afterAll(() => pool.end());

const realWebSocket = globalThis.WebSocket;
beforeAll(() => void ((globalThis as { WebSocket: unknown }).WebSocket = FlakySocket));
afterAll(() => void (globalThis.WebSocket = realWebSocket));

const open: Session[] = [];
afterEach(async () => {
  dropRate = 0;
  await Promise.all(open.splice(0).map((s) => s.stop()));
});

/** One server, or several that share a store and find each other through Redis. */
class Session {
  readonly editors: HeadlessEditor[] = [];
  private readonly ports: number[];
  readonly apps: FastifyInstance[] = [];
  private readonly prefix = `t-${freshId()}:`;
  docId = "";
  constructor(readonly store: ChangeStore, servers = 1) {
    open.push(this);
    this.ports = Array<number>(servers).fill(0);
  }
  async start(): Promise<void> {
    for (let i = 0; i < this.ports.length; i++) await this.startOne(i);
    if (!this.docId) this.docId = (await this.store.createDocument(serializeDocument(startDoc()))).docId;
  }
  private async startOne(i: number): Promise<void> {
    const shared = this.ports.length > 1 ? { rooms: new RedisRooms(process.env.REDIS_URL!, { prefix: this.prefix }) } : {};
    const { app } = await createApp(this.store, { authorize: null, ...shared });
    await app.listen({ port: this.ports[i]!, host: "127.0.0.1" });
    this.ports[i] = (app.server.address() as AddressInfo).port;
    this.apps[i] = app;
  }
  /** Restart one server; the others carry on. */
  async restart(): Promise<void> {
    await this.apps[0]!.close();
    await this.startOne(0);
  }
  async join(): Promise<HeadlessEditor> {
    const port = this.ports[this.editors.length % this.ports.length]!;
    const url = `http://127.0.0.1:${port}/docs/${this.docId}`;
    const get = async <T>(path: string): Promise<T> => {
      const res = await fetch(url + path);
      if (!res.ok) throw new Error(`${path}: ${res.status}`);
      return (await res.json()) as T;
    };
    const { doc, version } = await get<{ doc: Document; version: number }>("/document");
    const e = new HeadlessEditor(doc, this.docId);
    e.sync = new SyncClient({
      wsUrl: `ws://127.0.0.1:${port}`,
      docId: this.docId,
      editor: e,
      startVersion: version,
      fetchChanges: async (since) => (await get<{ changes: Change[] }>(`/changes?since=${since}`)).changes,
      fetchReview: () => get<{ layer: ReviewLayer; version: number }>("/review"),
      onStatus: (s) => e.states.push(s.state),
      onRefused: (code, message) => e.refused.push(`${code} ${message}`),
    });
    e.sync.connect();
    this.editors.push(e);
    return e;
  }
  /** Wait until every client has everything, with the network behaving. */
  async settle(): Promise<void> {
    dropRate = 0;
    const deadline = Date.now() + 60_000; // more than a busy computer takes
    for (;;) {
      const head = await this.store.getHead(this.docId);
      const done = this.editors.every((e) => {
        const { state, pending } = e.sync.status();
        // Online comes first, then the comments and suggestions are fetched.
        return state === "online" && pending === 0 && e.sync.getVersion() === head && e.sync["reviewReady"];
      });
      if (done) {
        await sleep(40); // let the last review broadcasts land
        if ((await this.store.getHead(this.docId)) === head) return;
      }
      if (Date.now() > deadline) {
        const waiting = this.editors.map((e) => {
          const { inflight, buffer, outboundReview, ws, admitted, catchingUp, held, attempts, retryTimer, ackTimer, readyTimer, failures, reviewReady } = e.sync as unknown as Record<string, any>;
          return { ...e.sync.status(), version: e.sync.getVersion(), refused: e.refused, sent: inflight && { id: inflight.id, onThisSocket: inflight.sentOn === ws }, queued: buffer.length, reviews: [...outboundReview.values()].map((o) => o.after), socket: ws?.readyState, admitted, catchingUp, held: held.length, attempts, retry: !!retryTimer, answer: !!ackTimer, ready: !!readyTimer, failures: [...failures.values()], reviewReady };
        });
        throw new Error(`not settled after a minute: head ${head}, ${JSON.stringify(waiting)}`);
      }
      this.editors.forEach((e) => e.sync.retryNow());
      await sleep(10);
    }
  }
  async stop(): Promise<void> {
    this.editors.forEach((e) => e.sync.destroy());
    await Promise.all(this.apps.map((a) => a.close()));
  }
}

/** Compare documents by content: revision numbers are local, and an absent field is
 *  the same as an undefined one. */
const content = (v: unknown): unknown => JSON.parse(JSON.stringify(v, (k, x: unknown) => (k === "revision" ? undefined : x))) as unknown;

const seeds = process.env.SEED ? [Number(process.env.SEED)] : Array.from({ length: Number(process.env.SEEDS ?? 4) }, (_, i) => i + 1);

async function chaos(s: Session, seed: number, opts: { keep: boolean; edits: number; drops: number }): Promise<string[]> {
  const rng = new Rng(seed * 7919);
  net = new Rng(seed);
  await s.start();
  for (let i = 0; i < 3; i++) await s.join();
  dropRate = opts.drops;
  const typed: string[] = [];
  for (let i = 0; i < opts.edits; i++) {
    const word = randomEdit(rng.pick(s.editors), rng, opts.keep);
    if (word) typed.push(word);
    if (opts.drops && rng.chance(0.02)) for (const sock of sockets) if (rng.chance(0.5)) sock.kill();
    if (opts.drops && i === Math.floor(opts.edits / 2)) await s.restart();
    if (rng.chance(0.4)) await sleep(rng.int(6));
  }
  await s.settle();
  return typed;
}

async function expectSame(s: Session): Promise<Document> {
  const server = (await loadWithReview(s.store, s.docId))!;
  for (const e of s.editors) {
    expect(e.refused).toEqual([]);
    expect(content(e.doc)).toEqual(content(server.doc));
    // Nobody sends a number: each works out the same ones, without a gap. An emptied paragraph
    // can keep the mark of one that was there.
    const emptied = new Set(paragraphs(e.doc.blocks).filter((p) => textOfRuns(p.runs) === "").map((p) => p.id));
    const numbers = paragraphs(resolveReferences(e.doc).doc.blocks).filter((p) => !emptied.has(p.id))
      .flatMap((p) => p.runs).filter((r) => r.style.fieldId !== undefined).map((r) => r.text);
    expect(numbers).toEqual(numbers.map((_, i) => String(i + 1)));
  }
  return server.doc;
}

describe("convergence", () => {
  it.each(seeds)("any edits, good network (seed %i)", async (seed) => {
    const s = new Session(new MemoryChangeStore());
    await chaos(s, seed, { keep: false, edits: 120, drops: 0 });
    await expectSame(s);
  }, 100_000);

  it.each(seeds)("any edits, dropped connections and a restart (seed %i)", async (seed) => {
    const s = new Session(new MemoryChangeStore());
    await chaos(s, seed, { keep: false, edits: 120, drops: 0.02 });
    await expectSame(s);
  }, 100_000);

  // Splitting, merging, restyling and moving things around never eats typed text.
  it.each(seeds)("every typed word survives, intact and once (seed %i)", async (seed) => {
    const s = new Session(new MemoryChangeStore());
    const typed = await chaos(s, seed, { keep: true, edits: 150, drops: 0.02 });
    const text = allText(await expectSame(s));
    expect(typed.length).toBeGreaterThan(20);
    for (const w of typed) expect(text.split(w).length - 1, `"${w}" in ${text}`).toBe(1);
  }, 100_000);

  it.runIf(dbUp).each(seeds.slice(0, 3))("the same against Postgres (seed %i)", async (seed) => {
    const s = new Session(new PgChangeStore(pool));
    await chaos(s, seed, { keep: false, edits: 100, drops: 0.02 });
    await expectSame(s);
    await pool.query("DELETE FROM documents WHERE id = $1", [s.docId]);
  }, 100_000);

  it.runIf(dbUp && process.env.REDIS_URL).each(seeds)("spread over two servers, one of which restarts (seed %i)", async (seed) => {
    const s = new Session(new PgChangeStore(pool), 2);
    await chaos(s, seed, { keep: false, edits: 100, drops: 0.02 });
    await expectSame(s);
    await pool.query("DELETE FROM documents WHERE id = $1", [s.docId]);
  }, 100_000);
});

describe("suggestions", () => {
  it.each(seeds)("never take in what somebody else types beside or within them (seed %i)", async (seed) => {
    const s = new Session(new MemoryChangeStore());
    const rng = new Rng(seed * 31);
    net = new Rng(seed);
    await s.start();
    for (let i = 0; i < 3; i++) await s.join();
    dropRate = 0.03;
    const [ann, ben, cleo] = s.editors as [HeadlessEditor, HeadlessEditor, HeadlessEditor];
    const typed = /[\u4e00-\u9fff]/g; // each word is a letter of its own, four times
    let now = 1;
    const suggest = (e: HeadlessEditor, op: Op): void => {
      const name = e === ann ? "ann" : "ben";
      const r = intercept({ ops: [op], origin: "typing", selectionAfter: null }, e.review, e.doc, { id: name, firstName: name, lastName: "" }, now++);
      if (r.core.ops.length > 0) e.edit(...r.core.ops);
      r.reviewOps.forEach((x) => e.comment(x));
    };
    const [plain, suggested]: [string[], string[]] = [[], []];
    for (let i = 0; i < 120; i++) {
      const e = rng.pick(s.editors);
      const p = rng.pick(paragraphs(e.doc.blocks));
      const text = textOfRuns(p.runs);
      const ends = e.review.suggestions.flatMap((x) => [x.anchor.start, x.anchor.end]).filter((x) => x.blockId === p.id).map((x) => x.offset);
      let offset = ends.length > 0 && rng.chance(0.7) ? rng.pick(ends) : rng.int(text.length + 1);
      const roll = rng.int(10);
      if (roll === 0) e.edit({ type: "splitParagraph", at: { blockId: p.id, offset }, newBlockId: freshId() });
      else if (roll <= 3 && e !== cleo) {
        const old = [...text.matchAll(/[ -~]+/g)];
        const m = old.length > 0 && rng.pick(old);
        if (m) suggest(e, { type: "deleteRange", blockId: p.id, start: m.index + rng.int(m[0].length), end: m.index + m[0].length });
      } else {
        const letter = String.fromCharCode(0x4e00 + i);
        (e === cleo ? plain : suggested).push(letter);
        for (let k = 0; k < 4; k++) {
          const op: Op = { type: "insertText", at: { blockId: p.id, offset: offset++ }, text: letter };
          if (e === cleo) e.edit(op);
          else suggest(e, op);
        }
      }
      if (rng.chance(0.4)) await sleep(rng.int(6));
    }
    await s.settle();
    await s.join(); // somebody who gets it all from the server
    await s.settle();
    const doc = await expectSame(s);
    const { review } = (await loadWithReview(s.store, s.docId))!;
    const sorted = (l: ReviewLayer): unknown => content([...l.suggestions].sort((a, b) => (a.id < b.id ? -1 : 1)));
    for (const e of s.editors) expect(sorted({ ...e.review, suggestions: e.review.suggestions.filter((x) => review.suggestions.some((y) => y.id === x.id)) })).toEqual(sorted(review));
    const after = (settle: typeof acceptAllSuggestions): string => allText(settle(doc, review)!.ops.reduce((d, op) => applyEdit(d, op).doc, doc));
    const [accepted, refused] = [after(acceptAllSuggestions), after(rejectAllSuggestions)];
    const count = (text: string, letter: string): number => text.split(letter).length - 1;
    expect(plain.length).toBeGreaterThan(10);
    expect(suggested.length).toBeGreaterThan(10);
    for (const w of [...plain, ...suggested]) expect(count(accepted, w), `"${w}" in ${accepted}`).toBe(4);
    for (const w of plain) expect(count(refused, w), `"${w}" in ${refused}`).toBe(4);
    expect(refused.replace(typed, (w) => (plain.includes(w) ? "" : w)).replace(/\n/g, "")).toBe(allText(startDoc()).replace(/\n/g, ""));
  }, 100_000);
});

describe("comments", () => {
  /** The text a thread is attached to, in a given document. */
  const quoted = (d: Document, l: ReviewLayer, id: string): string => {
    const { start, end } = l.threads.find((t) => t.id === id)!.anchor;
    const p = paragraphs(d.blocks).find((x) => x.id === start.blockId);
    expect(end.blockId).toBe(start.blockId);
    return p ? textOfRuns(p.runs).slice(start.offset, end.offset) : "";
  };
  const commentOn = (e: HeadlessEditor, word: string): string => {
    const p = paragraphs(e.doc.blocks).find((x) => textOfRuns(x.runs).includes(word))!;
    const start = textOfRuns(p.runs).indexOf(word);
    const id = freshId();
    e.comment({
      type: "addThread",
      t: { id, status: "open", anchor: { start: { blockId: p.id, offset: start }, end: { blockId: p.id, offset: start + word.length } }, comments: [] },
    });
    return id;
  };

  it.each(seeds)("stay on their words for everyone, however they got them (seed %i)", async (seed) => {
    const s = new Session(new MemoryChangeStore());
    const rng = new Rng(seed);
    net = new Rng(seed);
    await s.start();
    for (let i = 0; i < 3; i++) await s.join();
    dropRate = 0.03;
    const placed: Array<[string, string]> = [];
    for (let i = 0; i < 80; i++) {
      const e = rng.pick(s.editors);
      // Only typing and splitting, so that the commented word itself stays whole.
      const p = rng.pick(paragraphs(e.doc.blocks));
      const text = textOfRuns(p.runs);
      const spots = [0, ...[...text.matchAll(/ /g)].map((m) => m.index + 1)];
      if (rng.chance(0.2)) e.edit({ type: "splitParagraph", at: { blockId: p.id, offset: rng.pick(spots) }, newBlockId: freshId() });
      else {
        const word = `w${words++}x`;
        e.edit({ type: "insertText", at: { blockId: p.id, offset: rng.pick(spots) }, text: `${word} ` });
        // Right after typing it, so the comment depends on an edit nobody has yet.
        if (rng.chance(0.4)) placed.push([commentOn(e, word), word]);
      }
      if (rng.chance(0.4)) await sleep(rng.int(6));
    }
    await s.settle();
    const doc = await expectSame(s);
    const { review } = (await loadWithReview(s.store, s.docId))!;
    const late = await s.join();
    await s.settle();
    expect(placed.length).toBeGreaterThan(5);
    for (const [id, word] of placed) {
      expect(quoted(doc, review, id), "server").toBe(word);
      for (const e of s.editors) expect(quoted(e.doc, e.review, id), e === late ? "late joiner" : "editor").toBe(word);
    }
  }, 100_000);
});

describe.runIf(process.env.REDIS_URL)("two servers", () => {
  it("show each other's people, and see changes without having to ask", async () => {
    const s = new Session(new MemoryChangeStore(), 2);
    await s.start();
    const [a, b] = [await s.join(), await s.join()];
    await s.settle();
    const fetched = vi.spyOn((b.sync as unknown as { opts: { fetchChanges: () => unknown } }).opts, "fetchChanges");
    a.edit({ type: "insertText", at: { blockId: "a", offset: 0 }, text: "hello " });
    a.comment({ type: "addThread", t: { id: "t1", status: "open", anchor: { start: { blockId: "a", offset: 0 }, end: { blockId: "a", offset: 5 } }, comments: [] } });
    for (let i = 0; i < 200 && !(allText(b.doc).startsWith("hello") && b.review.threads.length === 1); i++) await sleep(10);
    expect(allText(b.doc)).toMatch(/^hello The first/);
    expect(b.review.threads).toHaveLength(1);
    expect(fetched).not.toHaveBeenCalled();
  }, 100_000);
});

describe("being offline", () => {
  it("what is typed stays where two people joined the same paragraphs in opposite directions", async () => {
    const s = new Session(new MemoryChangeStore());
    const doc = { ...startDoc(), blocks: [para("p0", "Zero. "), para("p", "One. "), para("q", "Two. ")], bookmarks: {} } as Document;
    s.docId = (await s.store.createDocument(serializeDocument(doc))).docId;
    await s.start();
    const [anna, ben] = [await s.join(), await s.join()];
    // An editor from before 0.14 doesn't say what a new block is next to.
    const send = anna.sync.localEdit.bind(anna.sync);
    anna.sync.localEdit = (ops) => send(ops.map((op) => {
      if (op.type !== "insertBlock") return op;
      const { after: _, before: __, ...older } = op;
      return older;
    }));
    await s.settle();
    const stored = (n: number): Promise<void> => expect.poll(() => s.store.getHead(s.docId)).toBe(n);
    // What Anna sends arrives, but she gets no answer.
    const ws = (anna.sync as unknown as { ws: FlakySocket }).ws;
    ws.onmessage = () => {};
    ben.edit({ type: "mergeParagraphs", firstBlockId: "p0" });
    await stored(1);
    anna.edit({ type: "insertBlock", index: 2, block: para("x", "New. ") }); // before "Two."
    await stored(2);
    await expect.poll(() => ben.doc.blocks.map((b) => b.id)).toEqual(["p0", "q", "x"]); // after it for Ben
    ben.edit({ type: "mergeParagraphs", firstBlockId: "q" });
    await stored(3);
    anna.edit({ type: "mergeParagraphs", firstBlockId: "x" });
    anna.edit(...[..."typed "].map((text, i): Op => ({ type: "insertText", at: { blockId: "x", offset: "New. ".length + i }, text })));
    ws.kill();
    await s.settle();
    const text = allText(await expectSame(s));
    for (const word of ["New. ", "Two. ", "typed "]) expect(text.split(word), word).toHaveLength(2);
  });

  it("keeps edits and comments, says so, and delivers them later", async () => {
    const s = new Session(new MemoryChangeStore());
    await s.start();
    const [a, b] = [await s.join(), await s.join()];
    await s.settle();
    dropRate = 1; // nothing gets through
    a.edit({ type: "insertText", at: { blockId: "a", offset: 0 }, text: "offline " });
    a.comment({ type: "addThread", t: { id: "t1", status: "open", anchor: { start: { blockId: "a", offset: 0 }, end: { blockId: "a", offset: 7 } }, comments: [] } });
    await expect.poll(() => a.sync.status()).toMatchObject({ state: "reconnecting", pending: 2 });
    dropRate = 0;
    await s.settle();
    expect(allText(b.doc)).toContain("offline The first");
    expect(b.review.threads).toHaveLength(1);
    expect(a.sync.status()).toEqual({ state: "online", pending: 0 });
  }, 100_000);

  it("a reply to a comment that was deleted meanwhile comes back to its author", async () => {
    const s = new Session(new MemoryChangeStore());
    await s.start();
    const [a, b] = [await s.join(), await s.join()];
    await s.settle();
    a.comment({ type: "addThread", t: { id: "t1", status: "open", anchor: { start: { blockId: "a", offset: 0 }, end: { blockId: "a", offset: 3 } }, comments: [] } });
    await s.settle();
    (a.sync as unknown as { ws: FlakySocket }).ws.kill();
    b.comment({ type: "removeThread", id: "t1" });
    await expect.poll(async () => (await s.store.getReviewOps(s.docId)).length).toBe(2);
    a.comment({ type: "addComment", threadId: "t1", c: { id: "c1", author: { id: "ann", firstName: "Ann", lastName: "" }, body: [{ text: "Wait", style: S }], createdAt: 1 } });
    await s.settle();
    expect(a.refused).toEqual(["409 This comment was deleted."]);
    expect([a.review.threads, b.review.threads]).toEqual([[], []]);
    expect(a.sync.status()).toEqual({ state: "online", pending: 0 });
  }, 100_000);

  it("a comment made while someone was away is there when they return", async () => {
    const s = new Session(new MemoryChangeStore());
    await s.start();
    const [a, b] = [await s.join(), await s.join()];
    await s.settle();
    const held = (b.sync as unknown as { ws: FlakySocket }).ws;
    held.kill();
    a.comment({ type: "addThread", t: { id: "t1", status: "open", anchor: { start: { blockId: "a", offset: 0 }, end: { blockId: "a", offset: 3 } }, comments: [] } });
    await s.settle();
    expect(b.review.threads).toHaveLength(1);
  }, 100_000);
});

describe("long histories", () => {
  it("opens from a snapshot plus a bounded number of changes, comments included", async () => {
    const store = new MemoryChangeStore();
    const { docId } = await store.createDocument(serializeDocument(startDoc()));
    const { app } = await createApp(store, { authorize: null });
    try {
      const total = CHECKPOINT_EVERY * 3 + 20;
      const insert = (i: number): Change => ({
        id: `c${i}`, docId, baseVersion: i, siteId: "s", origin: "typing", ts: 1,
        ops: [{ type: "insertText", at: { blockId: "a", offset: 0 }, text: "x" }],
      });
      await store.appendReviewOp(docId, { id: "r", dependsOnSeq: 0, op: { type: "addThread", t: { id: "t", status: "open", anchor: { start: { blockId: "a", offset: 4 }, end: { blockId: "a", offset: 9 } }, comments: [] } } });
      for (let i = 0; i < total; i++) await app.inject({ method: "POST", url: `/docs/${docId}/changes`, payload: insert(i) });
      await expect.poll(async () => (await store.getReviewSnapshot(docId))?.version).toBe(CHECKPOINT_EVERY * 3);
      let read = 0;
      const counted = store.getChanges.bind(store);
      store.getChanges = async (...args) => {
        const r = await counted(...args);
        read += r.length;
        return r;
      };
      const now = (await loadWithReview(store, docId))!;
      expect(read).toBeLessThan(CHECKPOINT_EVERY);
      expect(now.version).toBe(total);
      expect(quotedText(now.doc, now.review)).toBe("first");
      expect(allText(now.doc)).toMatch(new RegExp(`^x{${total}}The first`));
      // Older versions stay reachable, from the snapshot before them.
      const old = await app.inject({ url: `/docs/${docId}/versions/3/document` });
      expect(allText((old.json() as { doc: Document }).doc)).toMatch(/^xxxThe first/);
    } finally {
      await app.close();
    }
  }, 30_000);
  it("places a comment made before the checkpoint but stored after it", async () => {
    const store = new MemoryChangeStore();
    const { docId } = await store.createDocument(serializeDocument(startDoc()));
    const { app } = await createApp(store, { authorize: null });
    try {
      const add = (i: number, op: Op) =>
        app.inject({ method: "POST", url: `/docs/${docId}/changes`, payload: { id: `c${i}`, docId, baseVersion: i, siteId: "s", origin: "typing", ts: 1, ops: [op] } });
      // "a" goes away, so an anchor in it has to end up in a paragraph that exists.
      await add(0, { type: "insertText", at: { blockId: "b", offset: 0 }, text: "zz " });
      await add(1, { type: "removeBlock", blockId: "a" });
      for (let i = 2; i < CHECKPOINT_EVERY; i++) await add(i, { type: "insertText", at: { blockId: "b", offset: 0 }, text: "x" });
      await expect.poll(() => store.getReviewSnapshot(docId)).toMatchObject({ version: CHECKPOINT_EVERY });
      const at = (blockId: string, from: number, to: number) => ({ start: { blockId, offset: from }, end: { blockId, offset: to } });
      await store.appendReviewOp(docId, { id: "1", dependsOnSeq: 0, op: { type: "addThread", t: { id: "t", status: "open", anchor: at("b", 2, 8), comments: [] } } });
      await store.appendReviewOp(docId, { id: "2", dependsOnSeq: 0, op: { type: "addThread", t: { id: "gone", status: "open", anchor: at("a", 0, 3), comments: [] } } });
      const now = (await loadWithReview(store, docId))!;
      expect(quotedText(now.doc, now.review)).toBe("second");
      expect(now.review.threads[1]!.anchor.start.blockId).toBe("b");
    } finally {
      await app.close();
    }
  }, 30_000);
  const quotedText = (d: Document, l: ReviewLayer): string => {
    const { start, end } = l.threads[0]!.anchor;
    return textOfRuns(paragraphs(d.blocks).find((p) => p.id === start.blockId)!.runs).slice(start.offset, end.offset);
  };
});

describe("versions", () => {
  it("restores one as a new change that everyone sees and can go back from", async () => {
    const s = new Session(new MemoryChangeStore());
    await s.start();
    const [a, b] = [await s.join(), await s.join()];
    await s.settle();
    const app = s.apps[0]!;
    const named = await app.inject({ method: "POST", url: `/docs/${s.docId}/versions`, payload: { name: "Before" } });
    expect(named.json()).toMatchObject({ name: "Before", version: 0 });
    a.edit({ type: "deleteRange", blockId: "a", start: 0, end: 10 });
    await s.settle();
    await app.inject({ method: "POST", url: `/docs/${s.docId}/versions/0/restore` });
    await s.settle();
    for (const e of [a, b]) expect(allText(e.doc)).toBe(allText(startDoc()));
    await app.inject({ method: "POST", url: `/docs/${s.docId}/versions/1/restore` });
    await s.settle();
    expect(allText(b.doc)).toMatch(/^paragraph\./);
    await expectSame(s);
    expect((await app.inject({ url: `/docs/${s.docId}/versions/99/document` })).statusCode).toBe(404);
  }, 100_000);
});

describe("a Word file in the place of the document", () => {
  it.each(seeds)("comes to everyone the same, whatever they are doing (seed %i)", async (seed) => {
    const rng = new Rng(seed * 104729);
    net = new Rng(seed);
    const s = new Session(new MemoryChangeStore());
    await s.start();
    for (let i = 0; i < 3; i++) await s.join();
    await s.settle();
    const app = s.apps[0]!;
    const { token, tokenHash, prefix } = newApiToken();
    await s.store.createApiToken({ name: "host", tokenHash, prefix });
    for (let round = 0; round < 6; round++) {
      const file = unzipSync(new Uint8Array((await app.inject({ url: `/docs/${s.docId}/export.docx?tracked=keep` })).rawPayload));
      const xml = strFromU8(file["word/document.xml"]!);
      const word = `word${round}x`;
      // In one paragraph or another, or as a new one in front.
      const texts = [...xml.matchAll(/<w:t(?: [^>]*)?>/g)];
      const at = texts.length > 0 && rng.chance(0.8) ? rng.pick(texts) : undefined;
      const edited = at ? xml.slice(0, at.index + at[0].length) + word + xml.slice(at.index + at[0].length) : xml.replace("<w:body>", `<w:body><w:p><w:r><w:t>${word}</w:t></w:r></w:p>`);
      const payload = Buffer.from(zipSync({ ...file, "word/document.xml": strToU8(edited) }));
      let done = false;
      const replaced = app.inject({ method: "POST", url: `/docs/${s.docId}/replace`, headers: { "x-api-key": token, "content-type": "application/octet-stream" }, payload }).then((res) => ((done = true), res));
      while (!done) {
        randomEdit(rng.pick(s.editors), rng, false);
        await sleep(rng.int(8));
      }
      const res = await replaced;
      expect(res.statusCode, res.body).toBe(200);
      expect(res.json()).toMatchObject({ changed: true });
      await s.settle();
      const { doc } = (await loadWithReview(s.store, s.docId))!;
      for (const e of s.editors) expect(content(e.doc)).toEqual(content(doc));
      const ids = paragraphs(doc.blocks).map((p) => p.id);
      expect(new Set(ids).size).toBe(ids.length);
    }
  }, 100_000);
});

describe("a document whose history no longer fits", () => {
  it("opens, skipping the edits that lost their target", async () => {
    const store = new MemoryChangeStore();
    const { docId } = await store.createDocument(serializeDocument(startDoc()));
    const log = (i: number, op: Op): Promise<Change> => store.appendChange(docId, { id: `${i}`, docId, baseVersion: i, siteId: "s", origin: "typing", ts: 1, ops: [op] });
    await log(0, { type: "removeBlock", blockId: "a" });
    await log(1, { type: "insertText", at: { blockId: "a", offset: 0 }, text: "lost" });
    await log(2, { type: "insertText", at: { blockId: "b", offset: 0 }, text: "kept " });
    expect(allText((await loadWithReview(store, docId))!.doc)).toMatch(/^kept A second/);
  });
});

