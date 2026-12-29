// Several people write at one spot at the same time. What each of them types has to stay in one
// piece, whatever the delays: with the real SyncClient, and the editor's rule for the caret.
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import * as Released from "../../../test-fixtures/released/editor-0.13.0.mjs";
import {
  applyOps, emptyReview, textOfRuns, transformBoth, transformOps, tryApplyEdit,
  type Block, type Change, type DocPosition, type Document, type Op, type Paragraph,
} from "@cw/shared";
import { endPast, peersPast, selectionPast, type PeerSelection } from "./caret";
import { SyncClient, type SyncClientOptions } from "./SyncClient";

function random(seed: number): (n: number) => number {
  let s = seed;
  return (n) => {
    s = (s + 0x6d2b79f5) | 0;
    let t = Math.imul(s ^ (s >>> 15), 1 | s);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return Math.floor((((t ^ (t >>> 14)) >>> 0) / 2 ** 32) * n);
  };
}
const para = (id: string, text: string): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: text ? [{ text, style: {} }] : [], style: {} }) as unknown as Paragraph;
const start = (): Document => ({
  section: { header: [para("head", "Head")] },
  blocks: [para("p", "Hello there."), para("empty", ""), { kind: "table", id: "t", revision: 0, rows: [{ cells: [{ id: "c", blocks: [para("cell", "Cell")] }] }] }],
  footnotes: { n: [para("note", "Note")] },
}) as unknown as Document;
/** Every paragraph, wherever it is. */
const paragraphs = (x: unknown): Paragraph[] =>
  Array.isArray(x) ? x.flatMap(paragraphs) : !x || typeof x !== "object" ? [] : (x as Block).kind === "paragraph" ? [x as Paragraph] : Object.values(x).flatMap(paragraphs);
const texts = (d: Document): string[] => paragraphs(d).map((p) => textOfRuns(p.runs));
const spots: DocPosition[] = [["p", 12], ["p", 5], ["p", 0], ["empty", 0], ["cell", 4], ["head", 4], ["note", 4]].map(([blockId, offset]) => ({ blockId, offset }) as DocPosition);

/** Orders the changes. What is sent waits on each line until the test lets it through. */
class Server {
  readonly log: Change[] = [];
  readonly lines: Line[] = [];
  constructor(public doc: Document) {}
  /** Its place among the lines stands for the tab. */
  tell(from: Line, selection: PeerSelection | null): void {
    for (const line of this.lines) if (line !== from) line.down.push(JSON.stringify({ type: "presence", siteId: `tab${this.lines.indexOf(from)}`, selection }));
  }
  take(from: Line, change: Change): void {
    const ops = transformOps(change.ops, this.log.slice(change.baseVersion).flatMap((c) => c.ops), "right");
    const stored = { ...change, ops, seq: this.log.length, siteId: `tab${this.lines.indexOf(from)}` };
    this.log.push(stored);
    this.doc = applyOps(this.doc, ops);
    for (const line of this.lines) line.down.push(JSON.stringify({ type: "change", change: stored }));
  }
}
let server: Server;
class Line {
  static OPEN = 1;
  readyState = 1;
  onopen: (() => void) | null = null;
  onmessage: ((ev: { data: string }) => void) | null = null;
  onclose: (() => void) | null = null;
  readonly up: string[] = [];
  readonly down: string[] = [];
  constructor() {
    server.lines.push(this);
  }
  send(text: string): void {
    this.up.push(text);
  }
  close(): void {
    this.readyState = 3;
  }
  toServer(): void {
    const msg = JSON.parse(this.up.shift() ?? "{}") as { type?: string; change?: Change; selection?: PeerSelection | null };
    if (msg.type === "hello") this.down.push(JSON.stringify({ type: "ready", protocol: 2, role: "write", head: server.log.length }));
    else if (msg.type === "submit") server.take(this, msg.change!);
    else if (msg.type === "presence") server.tell(this, msg.selection ?? null);
  }
  toClient(): void {
    const data = this.down.shift();
    if (data) this.onmessage?.({ data });
  }
}

class Typist {
  doc: Document;
  caret: DocPosition;
  /** What they typed, in one piece for each paragraph. */
  readonly pieces = [""];
  readonly line: Line;
  private readonly client: Pick<SyncClient, "localEdit" | "localPresence" | "connect" | "destroy">;
  /** Where the others are, as this tab shows it. */
  readonly peers = new Map<string, { selection: PeerSelection | null }>();
  private count = 0;
  constructor(readonly no: number, at: DocPosition, readonly older = false) {
    this.doc = server.doc;
    this.caret = at;
    const own = older ? Released : { SyncClient, tryApplyEdit };
    const options = {
      wsUrl: "ws://x", docId: "d", startVersion: 0, fetchChanges: async () => [],
      editor: {
        getDocument: () => this.doc,
        applyRemote: (next: Document, via: Op[], ownEnd: DocPosition | null = null, by?: string) => {
          let doc = this.doc;
          for (const op of via) {
            const res = own.tryApplyEdit(doc, op);
            if (!res) continue;
            doc = res.doc;
            peersPast(this.peers, res.mapPosition, by);
            this.caret = older ? res.mapPosition(this.caret) : selectionPast({ anchor: this.caret, focus: this.caret }, op, res.mapPosition, ownEnd, false).focus;
            if (ownEnd) ownEnd = endPast(ownEnd, op, res.mapPosition);
          }
          this.doc = next;
          this.tellCaret();
        },
        getReview: () => emptyReview("d"), seedReview: () => {}, applyRemoteReviewOp: () => {}, setPeerPresence: (siteId: string, _user: unknown, selection: PeerSelection | null) => void this.peers.set(siteId, { selection }), removePeer: () => {},
      },
    } satisfies SyncClientOptions;
    this.client = new own.SyncClient(options);
    this.client.connect();
    this.line = server.lines.at(-1)!;
    this.line.onopen?.();
  }
  private tellCaret(): void {
    this.client.localPresence({ anchor: this.caret, focus: this.caret });
  }
  private apply(op: Op, caret: DocPosition): void {
    const res = tryApplyEdit(this.doc, op)!;
    this.doc = res.doc;
    peersPast(this.peers, res.mapPosition);
    this.caret = caret;
    this.client.localEdit([op]);
    this.tellCaret();
  }
  /** The next letter: no two are the same. */
  type(): void {
    const letter = String.fromCharCode(0x4e00 + this.no * 0x400 + this.count++);
    this.pieces[this.pieces.length - 1] += letter;
    this.apply({ type: "insertText", at: this.caret, text: letter }, { ...this.caret, offset: this.caret.offset + 1 });
  }
  enter(): void {
    const newBlockId = `n${this.no}-${this.count++}`;
    this.pieces.push("");
    this.apply({ type: "splitParagraph", at: this.caret, newBlockId }, { blockId: newBlockId, offset: 0 });
  }
  back(): void {
    const last = this.pieces.at(-1)!;
    if (!last) return;
    this.pieces[this.pieces.length - 1] = last.slice(0, -1);
    const { blockId, offset } = this.caret;
    this.apply({ type: "deleteRange", blockId, start: offset - 1, end: offset }, { blockId, offset: offset - 1 });
  }
  toTheEnd(): void {
    const { blockId } = this.caret;
    this.caret = { blockId, offset: textOfRuns(paragraphs(this.doc).find((p) => p.id === blockId)!.runs).length };
    this.tellCaret();
  }
  leave(): void {
    this.client.destroy();
  }
}

beforeEach(() => {
  vi.useFakeTimers();
  vi.stubGlobal("WebSocket", Line);
});
afterEach(() => {
  vi.useRealTimers();
  vi.unstubAllGlobals();
});

const ROUNDS = 100;
/** Some put their caret at the end of the paragraph once others are writing there, and begin at once or a while later. */
async function session(seed: number, people: number, how: { enters?: boolean; older?: number } = {}): Promise<Typist[]> {
  const rnd = random(seed);
  server = new Server(start());
  const spot = spots[rnd(spots.length)]!;
  const all = Array.from({ length: people }, (_, i) => new Typist(i, spot, i < (how.older ?? 0)));
  for (const t of all) {
    t.line.toServer();
    t.line.toClient();
  }
  await vi.advanceTimersByTimeAsync(0);
  const comes = all.map(() => (rnd(2) ? 0 : rnd(100)));
  const begins = comes.map((n) => n + (n && rnd(2) ? rnd(60) : 0));
  for (let step = 0; step < 240; step++) {
    await vi.advanceTimersByTimeAsync(rnd(30));
    for (const who of all) if (step > 0 && comes[who.no] === step) who.toTheEnd();
    const t = all[rnd(people)]!;
    const what = rnd(10);
    if (what < 4) {
      if (step < begins[t.no]! || step > 200) continue;
      const act = rnd(20);
      if (how.enters && act === 0) t.enter();
      else if (act === 1 && !t.older) t.back(); // there, somebody else's letter can be before the caret
      else t.type();
    } else if (what < 7) t.line.toServer();
    else t.line.toClient();
  }
  const busy = (): boolean => all.some((t) => t.line.up.length + t.line.down.length > 0);
  // Nobody does anything more, so what is wrong now stays wrong. The last caret goes out a moment later.
  do {
    while (busy()) for (const t of all) (t.line.toServer(), t.line.toClient());
    await vi.advanceTimersByTimeAsync(100);
  } while (busy());
  for (const t of all) t.leave();
  return all;
}

describe("several people at one spot", () => {
  it.each([2, 4])("%i who type there: each one's text stays in one piece", async (people) => {
    for (let seed = 0; seed < ROUNDS; seed++) {
      const all = await session(seed, people);
      const now = texts(server.doc);
      for (const t of all) {
        expect(texts(t.doc), `seed ${seed}`).toEqual(now);
        expect(now.some((text) => text.includes(t.pieces[0]!)), `seed ${seed}: ${t.pieces[0]} in ${now.join("|")}`).toBe(true);
      }
    }
  });

  it.each([2, 4])("%i who also press Enter: what each types between two of them stays in one piece", async (people) => {
    for (let seed = 0; seed < ROUNDS; seed++) {
      const all = await session(seed, people, { enters: true });
      const now = texts(server.doc);
      for (const t of all) {
        expect(texts(t.doc), `seed ${seed}`).toEqual(now);
        for (const piece of t.pieces) expect(now.some((text) => text.includes(piece)), `seed ${seed}: ${piece} in ${now.join("|")}`).toBe(true);
      }
    }
  });

  it.each([2, 4])("%i who write and then stop: each sees the others' carets where they are", async (people) => {
    for (let seed = 0; seed < ROUNDS; seed++) {
      const all = await session(seed, people, { enters: true });
      for (const t of all) for (const other of all) if (other !== t) expect(t.peers.get(`tab${other.no}`)?.selection?.focus ?? "never told", `seed ${seed}: ${other.no} as ${t.no} sees it`).toEqual(t.peers.has(`tab${other.no}`) ? other.caret : "never told");
    }
  });

  it("with a tab from 0.13.0 among them, everybody has the same, with every letter once, and the others' text stays in one piece", async () => {
    for (let seed = 0; seed < ROUNDS; seed++) {
      const all = await session(seed, 3, { enters: true, older: 1 });
      const now = texts(server.doc);
      for (const t of all) expect(texts(t.doc), `seed ${seed}`).toEqual(now);
      const letters = now.join("").replace(/[ -~]/g, "");
      expect([...letters].sort().join("")).toBe(all.flatMap((t) => t.pieces.join("").split("")).sort().join(""));
      for (const t of all.slice(1)) for (const piece of t.pieces) expect(now.some((text) => text.includes(piece)), `seed ${seed}: ${piece} in ${now.join("|")}`).toBe(true);
    }
  });
});

it("a tab from 0.13.0 moves its own letters past continued text as the server does", () => {
  const own: Op[] = ["x", "y"].map((text, i) => ({ type: "insertText", at: { blockId: "p", offset: 3 + i }, text }));
  for (const offset of [2, 3, 4]) {
    const others: Op[] = [{ type: "insertText", at: { blockId: "p", offset }, text: "ab", continues: true }];
    expect(Released.transformBoth(own, others, "right")).toEqual(transformBoth(own, others, "right"));
  }
});
