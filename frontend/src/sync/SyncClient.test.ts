// The connection state machine, against a scripted socket and a fake clock. Whether
// collaborators converge is tested with real ones: backend/integration.
import { applyEdit, emptyReview, mappersOn, mapReviewAnchorsAll, PROTOCOL_VERSION, textOfRuns, WS_CLOSE, type Change, type CommentThread, type Document, type Op, type Paragraph, type ReviewLayer, type ReviewOp } from "@cw/shared";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { onlineBadge } from "./onlineBadge";
import { SyncClient, type ConnectionStatus, type SyncClientOptions, type SyncEditor } from "./SyncClient";

class FakeWS {
  static OPEN = 1;
  static all: FakeWS[] = [];
  static get last(): FakeWS {
    return FakeWS.all.at(-1)!;
  }
  readyState = 0;
  onopen: (() => void) | null = null;
  onmessage: ((ev: { data: string }) => void) | null = null;
  onclose: ((ev: { code: number; reason: string }) => void) | null = null;
  sent: Array<Record<string, unknown> & { type: string }> = [];
  constructor(readonly url: string) {
    FakeWS.all.push(this);
  }
  send(d: string): void {
    this.sent.push(JSON.parse(d) as never);
  }
  close(code = 1000, reason = ""): void {
    if (this.readyState === 3) return;
    this.readyState = 3;
    this.onclose?.({ code, reason });
  }
  open(): void {
    this.readyState = 1;
    this.onopen?.();
  }
  deliver(msg: object): void {
    this.onmessage?.({ data: JSON.stringify(msg) });
  }
  of(type: string): Array<Record<string, unknown>> {
    return this.sent.filter((m) => m.type === type);
  }
}

const doc = (): Document =>
  ({ section: {}, blocks: [{ kind: "paragraph", id: "p", revision: 0, runs: [{ text: "hello", style: {} }], style: {} } as unknown as Paragraph] }) as unknown as Document;
const type = (text: string): Op => ({ type: "insertText", at: { blockId: "p", offset: 0 }, text });
const remote = (seq: number, text = "r"): Change => ({ id: `r${seq}`, docId: "d", baseVersion: seq, seq, siteId: "x", origin: "typing", ts: 0, ops: [type(text)] });

let client: SyncClient;
const start = (opts: Partial<SyncClientOptions> = {}, editor: Partial<SyncEditor> = {}) => {
  let shown = doc();
  const statuses: ConnectionStatus[] = [];
  const refused: number[] = [];
  const text = (): string => (shown.blocks[0] as Paragraph).runs.map((r) => r.text).join("");
  client = new SyncClient({
    wsUrl: "ws://x",
    docId: "d",
    startVersion: 0,
    editor: {
      getDocument: () => shown,
      applyRemote: (next) => (shown = next),
      seedReview: () => {},
      applyRemoteReviewOp: () => {},
      setPeerPresence: () => {},
      removePeer: () => {},
      ...editor,
    },
    fetchChanges: async () => [],
    onStatus: (s) => statuses.push(s),
    onRefused: (code) => refused.push(code),
    ...opts,
  });
  client.connect();
  return { statuses, refused, text };
};
/** Let promises settle without moving the clock. */
const tick = (): Promise<void> => vi.advanceTimersByTimeAsync(0) as unknown as Promise<void>;
const admit = async (msg: object = { head: 0 }): Promise<FakeWS> => {
  await tick();
  const ws = FakeWS.last;
  ws.open();
  ws.deliver({ type: "ready", role: "write", ...msg });
  await tick();
  return ws;
};

beforeEach(() => {
  vi.useFakeTimers();
  vi.stubGlobal("WebSocket", FakeWS);
  FakeWS.all = [];
});
afterEach(() => {
  client.destroy();
  vi.useRealTimers();
  vi.unstubAllGlobals();
});

describe("connecting", () => {
  it("is online only once the server has let it in", async () => {
    start();
    await tick();
    FakeWS.last.open();
    expect(client.status().state).toBe("connecting");
    client.localEdit([type("x")]);
    expect(FakeWS.last.of("submit")).toHaveLength(0);
    FakeWS.last.deliver({ type: "ready", role: "write", head: 0 });
    await tick();
    expect(client.status()).toEqual({ state: "online", pending: 1 });
    expect(FakeWS.last.of("submit")).toHaveLength(1);
  });

  it("works with a server that predates the ready message", async () => {
    start();
    await tick();
    FakeWS.last.open();
    FakeWS.last.deliver({ type: "roster", entries: [] });
    await tick();
    expect(client.status().state).toBe("online");
    client.localReviewOp({ type: "removeThread", id: "t" });
    expect(client.status().pending).toBe(0); // it never confirms these, so don't wait
  });

  it("keeps a change that comes before the ready message, even one newer than that says", async () => {
    const { refused, text } = start({ startVersion: 5 });
    await tick();
    FakeWS.last.open();
    FakeWS.last.deliver({ type: "change", change: remote(5) });
    client.setPaused(true);
    client.setPaused(false);
    expect(text()).toBe("hello");
    await admit({ head: 5 });
    expect(refused).toEqual([]);
    expect(client.status().state).toBe("online");
    expect(client.getVersion()).toBe(6);
    expect(text()).toBe("rhello");
  });

  it("sends the token in the hello, not the URL, and renews it before it expires", async () => {
    const getToken = vi.fn(async (renew: boolean) => (renew ? "fresh" : "first"));
    start({ getToken });
    const ws = await admit({ head: 0, expiresAt: Date.now() + 300_000 });
    expect(ws.url).not.toContain("first");
    expect(ws.of("hello")[0]).toMatchObject({ token: "first" });
    await vi.advanceTimersByTimeAsync(269_000);
    expect(ws.of("auth")).toHaveLength(0);
    await vi.advanceTimersByTimeAsync(2_000);
    expect(ws.of("auth")).toEqual([{ type: "auth", token: "fresh" }]);
  });
});

describe("losing the connection", () => {
  it("retries with growing pauses, and calls it offline when it stays down", async () => {
    const { statuses } = start();
    (await admit()).close(1006);
    expect(client.status().state).toBe("reconnecting");
    for (let i = 0; i < 6; i++) {
      await vi.advanceTimersByTimeAsync(30_000);
      FakeWS.last.close(1006);
    }
    expect(client.status().state).toBe("offline");
    expect(statuses.map((s) => s.state)).toEqual(["online", "reconnecting", "offline"]);
    await vi.advanceTimersByTimeAsync(30_000);
    await admit();
    expect(client.status().state).toBe("online");
  });

  it("resends an unconfirmed edit under the same id", async () => {
    start();
    const first = await admit();
    client.localEdit([type("x")]);
    first.close(1006);
    client.localEdit([type("y")]);
    expect(client.status().pending).toBe(2);
    await vi.advanceTimersByTimeAsync(1_000);
    const second = await admit();
    const idOf = (ws: FakeWS): unknown => (ws.of("submit")[0]!.change as Change).id;
    expect(idOf(second)).toBe(idOf(first));
    expect(second.of("submit")).toHaveLength(1);
  });

  it("applies what it missed, once, and recognises its own edit in it", async () => {
    let id = "";
    const missed = (): Change[] => [remote(0, "a"), { ...remote(1, "x"), id }];
    const { text } = start({ fetchChanges: async (since) => missed().filter((c) => c.seq! >= since) });
    const first = await admit();
    client.localEdit([type("x")]);
    id = (first.of("submit")[0]!.change as Change).id;
    first.close(1006);
    await vi.advanceTimersByTimeAsync(1_000);
    await admit({ head: 2 });
    expect(client.getVersion()).toBe(2);
    expect(client.status()).toEqual({ state: "online", pending: 0 });
    expect(text()).toBe("xahello");
    expect(FakeWS.last.of("submit")).toHaveLength(0);
  });

  it("gives up on a silent server and reconnects", async () => {
    start();
    const ws = await admit();
    client.localEdit([type("x")]);
    await vi.advanceTimersByTimeAsync(16_000);
    expect(ws.readyState).toBe(3);
    expect(client.status()).toMatchObject({ pending: 1 });
  });

  it("fetches a change that never arrived instead of skipping it", async () => {
    const { text } = start({ fetchChanges: async (since) => [remote(0, "a"), remote(1, "b")].filter((c) => c.seq! >= since) });
    const ws = await admit();
    ws.deliver({ type: "change", change: remote(1, "b") });
    await tick();
    expect(text()).toBe("bahello");
    ws.deliver({ type: "change", change: remote(1, "b") }); // a repeat changes nothing
    expect(client.getVersion()).toBe(2);
  });
});

describe("being refused", () => {
  it("what was missed ends it, rather than asking for it forever", async () => {
    const fetchChanges = vi.fn(async () => { throw Object.assign(new Error("not open to you"), { status: 403 }); });
    const { refused } = start({ fetchChanges });
    await admit({ head: 2 });
    await vi.advanceTimersByTimeAsync(120_000);
    expect(client.status().state).toBe("failed");
    expect(refused).toEqual([WS_CLOSE.Forbidden]);
    expect(fetchChanges).toHaveBeenCalledTimes(1);
    expect(FakeWS.all).toHaveLength(1);
  });

  it("asks for a new token when the old one expired, and stops if that is refused too", async () => {
    const getToken = vi.fn(async () => "t");
    const { refused } = start({ getToken });
    (await admit()).close(WS_CLOSE.Unauthorized);
    await vi.advanceTimersByTimeAsync(1_000);
    expect(getToken).toHaveBeenLastCalledWith(true);
    expect(client.status().state).toBe("reconnecting");
    FakeWS.last.close(WS_CLOSE.Unauthorized);
    expect(client.status().state).toBe("failed");
    expect(refused).toEqual([WS_CLOSE.Unauthorized]);
    await vi.advanceTimersByTimeAsync(120_000);
    expect(FakeWS.all).toHaveLength(2);
  });

  it("stops at once when access is denied or an edit is rejected, keeping the edit", async () => {
    const { refused } = start();
    const ws = await admit();
    client.localEdit([type("x")]);
    ws.deliver({ type: "error", code: 403, message: "no", changeId: (ws.of("submit")[0]!.change as Change).id });
    expect(client.status()).toEqual({ state: "failed", pending: 1 });
    expect(refused).toEqual([403]);
  });

  it("hands back a refused comment and restores the overlay, while everything else goes on", async () => {
    const thread = (id: string): CommentThread => ({ id, anchor: { start: { blockId: "p", offset: 0 }, end: { blockId: "p", offset: 2 } }, status: "open", comments: [] });
    const seeded: ReviewLayer[] = [];
    const handed: Array<ReviewOp | undefined> = [];
    const fetchReview = vi.fn(async () => ({ layer: { ...emptyReview("d"), threads: [thread("theirs")] }, version: 0 }));
    start({ fetchReview, onRefused: (_code, _message, op) => handed.push(op) }, { seedReview: (layer) => seeded.push(layer) });
    const ws = await admit();
    const refusedOp: ReviewOp = { type: "addThread", t: thread("refused") };
    client.localReviewOp(refusedOp);
    client.localReviewOp({ type: "addThread", t: thread("other") });
    client.localEdit([type("x")]);
    expect(client.status().pending).toBe(3);
    const idOf = (n: number): string => (ws.of("review")[n]!.review as { id: string }).id;
    ws.deliver({ type: "error", code: 429, message: "too many", reviewId: idOf(0) });
    expect(client.status()).toEqual({ state: "online", pending: 2 });
    expect(handed).toEqual([refusedOp]);
    await tick();
    expect(seeded.at(-1)!.threads.map((t) => t.id)).toEqual(["theirs", "other"]);
    ws.deliver({ type: "reviewAck", reviewId: idOf(1) });
    ws.deliver({ type: "change", change: { ...(ws.of("submit")[0]!.change as Change), seq: 0 } });
    expect(client.status()).toEqual({ state: "online", pending: 0 });
    // A later comment on it is not held up, and a new connection sends nothing again.
    client.localReviewOp({ type: "addThread", t: thread("later") });
    ws.deliver({ type: "reviewAck", reviewId: idOf(2) });
    ws.close(1006);
    await vi.advanceTimersByTimeAsync(1_000);
    const next = await admit({ head: 1 });
    expect(next.of("review")).toEqual([]);
    expect(next.of("submit")).toEqual([]);
  });

  it("states its version, and stops if it is too old for the server", async () => {
    start();
    const ws = await admit();
    expect(ws.of("hello")[0]!.protocol).toBe(PROTOCOL_VERSION);
    ws.close(WS_CLOSE.UpgradeRequired);
    await vi.advanceTimersByTimeAsync(120_000);
    expect(client.status().state).toBe("failed");
    expect(FakeWS.all).toHaveLength(1);
  });

  it("retries an edit the server failed to store", async () => {
    start();
    const ws = await admit();
    client.localEdit([type("x")]);
    ws.deliver({ type: "error", code: 500, message: "internal error", changeId: (ws.of("submit")[0]!.change as Change).id });
    expect(client.status()).toEqual({ state: "reconnecting", pending: 1 });
  });

  /** A server that lets everybody in and fails to store what `fails` names. */
  const failing = async (fails: "submit" | "review"): Promise<{ tries: number; seconds: number }> => {
    const before = Date.now();
    let tries = 0;
    for (let ws = FakeWS.last; ; ws = FakeWS.last) {
      const [msg] = ws.of(fails) as [Record<"change" | "review", { id: string }>];
      tries++;
      ws.deliver({ type: "error", code: 500, message: "internal error", ...(fails === "submit" ? { changeId: msg.change.id } : { reviewId: msg.review.id }) });
      if (ws.readyState !== 3 || client.status().state === "failed") return { tries, seconds: (Date.now() - before) / 1000 };
      while (FakeWS.last === ws) await vi.advanceTimersByTimeAsync(1_000);
      await admit();
    }
  };

  it("stops when the server keeps failing to store an edit, and keeps that", async () => {
    const said: unknown[] = [];
    start({ onRefused: (...why) => said.push(why) });
    await admit();
    client.localEdit([type("x")]);
    const { tries, seconds } = await failing("submit");
    expect(tries).toBe(15);
    expect(seconds).toBeGreaterThan(120);
    expect(client.status()).toEqual({ state: "failed", pending: 1 });
    expect(said).toEqual([[500, "the server could not store your last change"]]);
    await vi.advanceTimersByTimeAsync(120_000);
    expect(FakeWS.all).toHaveLength(15);
  });

  it("hands back a comment that the server keeps failing to store, and goes on", async () => {
    const said: unknown[] = [];
    start({ onRefused: (...why) => said.push(why) });
    await admit();
    const op: ReviewOp = { type: "removeThread", id: "t" };
    client.localReviewOp(op);
    expect((await failing("review")).tries).toBe(15);
    expect(client.status()).toEqual({ state: "online", pending: 0 });
    expect(said).toEqual([[500, "the server could not store it", op]]);
    // Once something is stored, a lost connection is an ordinary one again.
    FakeWS.last.close(1006);
    await vi.advanceTimersByTimeAsync(1_000);
    expect(FakeWS.all).toHaveLength(16);
  });
});

describe("comments", () => {
  const threadAt = (start: number, end: number): ReviewOp => ({ type: "addThread", t: { id: "t", status: "open", anchor: { start: { blockId: "p", offset: start }, end: { blockId: "p", offset: end } }, comments: [] } as unknown as CommentThread });

  it("that wait don't have all edits that wait applied again at every key", async () => {
    let shown = doc();
    start({}, { getDocument: () => shown });
    await tick(); // no connection
    let applied = 0;
    const edit = (op: Op): void => {
      shown = applyEdit(shown, op).doc;
      client.localEdit([op]);
    };
    const first = type("x");
    edit(Object.defineProperty({ ...first }, "type", { enumerable: true, get: () => (applied++, first.type) }));
    client.localReviewOp(threadAt(1, 3));
    edit(type("y"));
    const once = applied;
    for (let i = 0; i < 100; i++) edit(type("z"));
    expect(applied).toBe(once);
    const ws = await admit();
    ws.deliver({ type: "change", change: { ...(ws.of("submit")[0]!.change as Change), seq: 0 } });
    await tick();
    expect((ws.of("review")[0]!.review as { op: ReviewOp }).op).toMatchObject({ t: { anchor: { start: { offset: 102 }, end: { offset: 104 } } } });
  });

  it("are where they are if all is worked out anew each time, whatever happens meanwhile", async () => {
    const play = async (seed: number, isAnew: boolean): Promise<unknown> => {
      const random = (n: number): number => (seed = (seed * 48271) % 2147483647) % n;
      let shown = doc();
      let head = 0;
      start({}, { getDocument: () => shown, applyRemote: (next) => (shown = next) });
      let ws = await admit();
      const submitted = (): Change | undefined => ws.of("submit").at(-1)?.change as Change | undefined;
      let acked: string | undefined;
      const length = (): number => (shown.blocks[0] as Paragraph).runs.reduce((n, r) => n + r.text.length, 0);
      for (let i = 0; i < 40; i++) {
        if (isAnew) (client as unknown as { latest?: unknown }).latest = undefined;
        const [what, n] = [random(6), length()];
        if (what === 0 && n > 2) client.localReviewOp(threadAt(random(n - 1), n - 1));
        else if (what === 1) ws.deliver({ type: "change", change: remote(head++, "rr") });
        else if (what === 2 && submitted() && submitted()!.id !== acked) {
          acked = submitted()!.id;
          ws.deliver({ type: "change", change: { ...submitted(), seq: head++ } });
        } else {
          const at = random(n + 1);
          const op: Op = what > 3 && n > at ? { type: "deleteRange", blockId: "p", start: at, end: Math.min(n, at + 1 + random(4)) } : { type: "insertText", at: { blockId: "p", offset: at }, text: "ab" };
          const done = applyEdit(shown, op);
          shown = done.doc;
          client.localEdit([op]);
          // Undone at once, what it held is back.
          if (random(3) === 0) {
            shown = applyEdit(shown, done.inverse).doc;
            client.localEdit([done.inverse]);
          }
        }
        await tick();
        ws = FakeWS.last;
      }
      while (submitted() && submitted()!.id !== acked) {
        acked = submitted()!.id;
        ws.deliver({ type: "change", change: { ...submitted(), seq: head++ } });
        await tick();
      }
      client.destroy();
      return [ws.of("review").map((m) => (m.review as { op: ReviewOp }).op), shown];
    };
    for (let seed = 1; seed <= 60; seed++) expect(await play(seed, false), `seed ${seed}`).toEqual(await play(seed, true));
  });

  it("on text that is deleted here know their words, for when it comes back", async () => {
    const got: ReviewOp[] = [];
    let shown = doc();
    start({}, { getDocument: () => shown, applyRemote: (next) => (shown = next), applyRemoteReviewOp: (op) => got.push(op) });
    const ws = await admit();
    const cut: Op = { type: "deleteRange", blockId: "p", start: 0, end: 5 };
    const { doc: without, inverse } = applyEdit(shown, cut);
    client.localEdit([cut]);
    shown = without;
    const at = (offset: number) => ({ blockId: "p", offset });
    ws.deliver({ type: "review", review: { id: "r", dependsOnSeq: 0, op: { type: "addThread", t: { id: "t", status: "open", anchor: { start: at(1), end: at(3) }, comments: [] } } } });
    const [op] = got as [Extract<ReviewOp, { type: "addThread" }>];
    expect(op.t.anchor).toEqual({ start: at(0), end: at(0) });
    const layer = { ...emptyReview("d"), threads: [op.t] };
    expect(mapReviewAnchorsAll(layer, mappersOn(without, [inverse]).mappers).threads[0]).toEqual({ ...op.t, anchor: { start: at(1), end: at(3) }, lost: undefined });
  });

  const thread = { type: "removeThread", id: "t" } as const;
  const sentId = (ws: FakeWS): string => (ws.of("review").at(-1)!.review as { id: string }).id;

  it("stay pending when the server fails to store them, and are sent again", async () => {
    start();
    const ws = await admit();
    client.localReviewOp(thread);
    const id = sentId(ws);
    ws.deliver({ type: "error", code: 500, message: "internal error", reviewId: id });
    expect(client.status()).toEqual({ state: "reconnecting", pending: 1 });
    await vi.advanceTimersByTimeAsync(1_000);
    const again = await admit();
    expect(sentId(again)).toBe(id);
    again.deliver({ type: "reviewAck", reviewId: id });
    expect(client.status()).toEqual({ state: "online", pending: 0 });
  });

  it("confirmed while the overlay is being fetched are still in it", async () => {
    let answer: (r: { layer: ReviewLayer; version: number }) => void = () => {};
    const seeded: ReviewLayer[] = [];
    start({ fetchReview: () => new Promise((r) => (answer = r)) }, { seedReview: (l) => seeded.push(l) });
    const ws = await admit();
    const at = { blockId: "p", offset: 0 };
    client.localReviewOp({ type: "addThread", t: { id: "mine", status: "open", anchor: { start: at, end: at }, comments: [] } });
    ws.deliver({ type: "reviewAck", reviewId: sentId(ws) });
    answer({ layer: { docId: "d", baseVersion: 0, suggestions: [], threads: [] }, version: 0 }); // read before it was stored
    await tick();
    expect(seeded.at(-1)!.threads.map((t) => t.id)).toEqual(["mine"]);
  });

  it.each(["comes", "fails"])("are loaded for a new connection when what the one before asked for %s later", async (how) => {
    const seeded: string[][] = [];
    const asked: Array<{ comes: () => void; fails: () => void }> = [];
    const fetchReview = (): Promise<{ layer: ReviewLayer; version: number }> => new Promise((resolve, reject) => {
      const layer = { docId: "d", baseVersion: 0, suggestions: [], threads: [{ id: `t${asked.length}` }] as never[] };
      asked.push({ comes: () => resolve({ layer, version: 0 }), fails: () => reject(new Error("gone")) });
    });
    start({ fetchReview }, { seedReview: (l) => seeded.push(l.threads.map((t) => t.id)) });
    (await admit()).close(1006);
    await vi.advanceTimersByTimeAsync(1_000);
    await admit();
    const logged = vi.spyOn(console, "error").mockImplementation(() => {});
    asked[0]![how as "comes"]();
    await tick();
    logged.mockRestore();
    expect(asked).toHaveLength(2);
    asked[1]!.comes();
    await tick();
    expect(seeded).toEqual([["t1"]]);
  });

  it("are asked for again, with longer pauses, when they can't be loaded, and nobody is told that there are none", async () => {
    const told: boolean[] = [];
    const seeded: string[][] = [];
    const applied: ReviewOp[] = [];
    let down = true;
    const fetchReview = vi.fn(async () => {
      if (down) throw new Error("/review: 503");
      return { layer: { ...emptyReview("d"), threads: [{ id: "t" }] as never[] }, version: 0 };
    });
    const logged = vi.spyOn(console, "error").mockImplementation(() => {});
    const random = vi.spyOn(Math, "random").mockReturnValue(1);
    start({ fetchReview, onReviewLoaded: (loaded) => told.push(loaded) }, { seedReview: (l) => seeded.push(l.threads.map((t) => t.id)), applyRemoteReviewOp: (op) => applied.push(op) });
    const ws = await admit();
    expect([fetchReview.mock.calls.length, told, client.status().state]).toEqual([1, [false], "online"]);
    ws.deliver({ type: "review", review: { op: { type: "removeThread", id: "x" }, dependsOnSeq: 0 } });
    await vi.advanceTimersByTimeAsync(500);
    expect(fetchReview).toHaveBeenCalledTimes(2);
    await vi.advanceTimersByTimeAsync(999);
    expect(fetchReview).toHaveBeenCalledTimes(2);
    await vi.advanceTimersByTimeAsync(1);
    expect(fetchReview).toHaveBeenCalledTimes(3);
    expect([seeded, applied]).toEqual([[], []]);
    down = false;
    await vi.advanceTimersByTimeAsync(2_000);
    expect([seeded, applied.length, told.at(-1)]).toEqual([[["t"]], 1, true]);
    await vi.advanceTimersByTimeAsync(60_000);
    expect(fetchReview).toHaveBeenCalledTimes(4);
    logged.mockRestore();
    random.mockRestore();
  });

  it("that come after the connection dropped don't bring it up to date before the next one", async () => {
    let answer: () => void = () => {};
    start({
      fetchReview: () => new Promise((r) => (answer = () => r({ layer: emptyReview("d"), version: 2 }))),
      fetchChanges: async (since) => [remote(1), remote(2)].filter((c) => c.seq! > since),
    });
    (await admit()).close(1006);
    answer();
    await tick();
    expect(client.status().state).toBe("reconnecting");
    await vi.advanceTimersByTimeAsync(1_000);
    await admit({ head: 1 }); // read before the second change was stored
    expect(client.status().state).toBe("online");
  });
});

describe("the right to comments and history", () => {
  it("is told to the app, and the overlay is loaded again when that to comments changes", async () => {
    const told: unknown[] = [];
    const seeded: string[][] = [];
    let threads = [{ id: "t" }];
    const answers: Array<() => void> = [];
    const fetchReview = vi.fn(() => {
      const layer = { docId: "d", baseVersion: 0, suggestions: [], threads: threads as never[] };
      return new Promise<{ layer: ReviewLayer; version: number }>((r) => answers.push(() => r({ layer, version: 0 })));
    });
    start({ fetchReview, onRole: (role, rights) => told.push([role, rights]) }, { seedReview: (l) => seeded.push(l.threads.map((t) => t.id)) });
    const ws = await admit();
    // Taken away while the first ones are still on their way.
    threads = [];
    ws.deliver({ type: "ready", role: "read", history: false, comments: false, head: 0 });
    answers[0]!();
    await tick();
    answers[1]!();
    await tick();
    expect(seeded).toEqual([["t"], []]);
    ws.deliver({ type: "ready", role: "read", comments: false, head: 0 });
    await tick();
    expect(fetchReview).toHaveBeenCalledTimes(2);
    ws.deliver({ type: "ready", role: "read", head: 0 });
    await tick();
    expect(fetchReview).toHaveBeenCalledTimes(3);
    expect(told).toEqual([
      ["write", { history: true, comments: true }],
      ["read", { history: false, comments: false }],
      ["read", { history: true, comments: false }],
      ["read", { history: true, comments: true }],
    ]);
  });
});

describe("while the editor shows a preview", () => {
  it("also waits if the preview began while a change's images were loading", async () => {
    let loaded: () => void = () => {};
    const media = { upload: () => undefined, download: () => new Promise<void>((r) => (loaded = r)), toWire: (o: Op[]) => o, fromWire: () => {} };
    const { text } = start({ media });
    const ws = await admit();
    ws.deliver({ type: "change", change: remote(0, "a") });
    client.setPaused(true);
    loaded();
    await tick();
    expect(text()).toBe("hello");
    client.setPaused(false);
    await tick();
    expect(text()).toBe("ahello");
  });

  it("holds remote changes and applies them afterwards", async () => {
    const { text } = start();
    const ws = await admit();
    client.setPaused(true);
    ws.deliver({ type: "change", change: remote(0, "a") });
    expect(text()).toBe("hello");
    client.setPaused(false);
    expect(text()).toBe("ahello");
  });
});

describe("images", () => {
  it("uploads before the edit that shows them, and downloads before applying", async () => {
    const steps: string[] = [];
    let uploaded: () => void = () => {};
    const { text } = start({
      media: {
        upload: () => new Promise<void>((r) => (uploaded = r)),
        download: async () => void steps.push("download"),
        toWire: (ops) => ops,
        fromWire: () => {},
      },
    });
    const ws = await admit();
    client.localEdit([type("x")]);
    await tick();
    expect(ws.of("submit")).toHaveLength(0);
    uploaded();
    await tick();
    expect(ws.of("submit")).toHaveLength(1);
    ws.deliver({ type: "change", change: remote(0, "a") });
    expect(text()).toBe("hello"); // still downloading (this editor doesn't show its own edits)
    await tick();
    expect(steps).toEqual(["download"]);
    expect(text()).toContain("a");
  });
});

describe("the save indicator", () => {
  it("says Saved only when the server has everything", () => {
    const states = ["connecting", "online", "reconnecting", "offline", "failed"] as const;
    for (const state of states) {
      for (const pending of [0, 2]) {
        const b = onlineBadge({ state, pending });
        expect(b.text === "Saved", `${state} ${pending}`).toBe(state === "online" && pending === 0);
        if (pending && state !== "online") expect(`${b.text} ${b.tip}`).toContain(state === "failed" ? "Disconnected" : "2 unsent changes");
      }
    }
    expect(onlineBadge({ state: "offline", pending: 1 }).text).toBe("Offline — 1 unsent change");
  });
});

describe("an earlier version that is restored while we are away", () => {
  const mark = (id: string, kind: "insert" | "delete", from: number, to: number): ReviewOp =>
    ({ type: "addSuggestion", s: { id, kind, anchor: { start: { blockId: "p", offset: from }, end: { blockId: "p", offset: to } }, author: { id: "ann", firstName: "Ann", lastName: "" }, createdAt: 1 } });
  const says = (text: string): Document => ({ ...doc(), blocks: [{ ...doc().blocks[0]!, runs: [{ text, style: {} }] }] }) as unknown as Document;
  const inserted = (offset: number, text: string): Op => ({ type: "insertText", at: { blockId: "p", offset }, text });

  /** "The NEW end", then "Later. " in front of it, and then what we do before we hear that the first is back. */
  const away = async (ops: Op[], decided: ReviewOp[]) => {
    let shown = says("Later. The NEW end");
    const refused: (string | undefined)[] = [];
    let loads = 0;
    start({
      startVersion: 1, startDocument: shown,
      fetchReview: async () => (loads++, { layer: emptyReview("d", 2), version: 2 }),
      onRefused: (code, _message, op) => refused.push(op && `${code} ${op.type} ${op.type === "addSuggestion" ? op.s.id : "id" in op ? op.id : ""}`),
    }, { getDocument: () => shown, applyRemote: (next) => (shown = next) });
    const ws = await admit({ head: 1 });
    for (const op of ops) {
      shown = applyEdit(shown, op).doc;
      client.localEdit([op]);
    }
    for (const op of decided) client.localReviewOp(op);
    const before = loads;
    ws.deliver({ type: "change", change: { ...remote(1), siteId: "server", ops: [{ type: "setDocument", doc: says("The NEW end"), replaced: ["p"] }] } });
    await tick();
    return { text: () => textOfRuns((shown.blocks[0] as Paragraph).runs), refused, reloaded: () => loads - before };
  };

  it("keeps its suggestions and their text, though we rejected one, and tells us", async () => {
    const { text, refused, reloaded } = await away([{ type: "deleteRange", blockId: "p", start: 11, end: 15 }], [{ type: "removeSuggestion", id: "new" }]);
    expect(text()).toBe("The NEW end");
    expect(refused).toEqual(["409 removeSuggestion new"]);
    expect(reloaded()).toBe(1);
  });

  it("leaves what we typed, as our suggestion, but nothing that we suggested for the text of others", async () => {
    const { text, refused } = await away(
      [inserted(0, "Mine ")],
      [mark("mine", "insert", 0, 5), mark("theirs", "delete", 5, 10), { type: "growSuggestion", id: "new", end: { blockId: "p", offset: 6 } }],
    );
    expect(text()).toBe("Mine The NEW end");
    expect(refused).toEqual(["409 addSuggestion theirs", "409 growSuggestion new"]);
  });

  it("lets us take back what we typed ourselves, sent or not", async () => {
    const { text } = await away([inserted(0, "Mine "), { type: "deleteRange", blockId: "p", start: 1, end: 7 }], []);
    expect(text()).toBe("MThe NEW end");
  });
});
