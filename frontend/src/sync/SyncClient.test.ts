// The connection state machine, against a scripted socket and a fake clock. Whether
// collaborators converge is tested with real ones: backend/integration.
import { applyEdit, applyOps, applyReviewOp, emptyReview, mappersOn, mapReviewAnchorsAll, PROTOCOL_VERSION, textOfRuns, transformOps, WS_CLOSE, type Change, type CommentThread, type Document, type Op, type Paragraph, type ReviewLayer, type ReviewOp } from "@cw/shared";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { onlineBadge } from "./onlineBadge";
import { SyncClient, type ConnectionStatus, type SyncClientOptions, type SyncEditor } from "./SyncClient";

/** How often an op was moved past another to see what became of a text. */
let looked = 0;
vi.mock("@cw/shared", async (original) => {
  const shared = await original<typeof import("@cw/shared")>();
  return { ...shared, transformOps: (...args: Parameters<typeof shared.transformOps>) => ((looked += args[1].length), shared.transformOps(...args)) };
});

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
      getReview: () => emptyReview("d"),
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

  it("tries again when the server neither lets it in nor refuses, and says that it is offline", async () => {
    const { statuses } = start();
    await tick();
    for (let i = 1; i <= 5; i++) {
      const silent = FakeWS.last;
      silent.open();
      await vi.advanceTimersByTimeAsync(29_900);
      expect(silent.readyState).toBe(1);
      await vi.advanceTimersByTimeAsync(100);
      expect(silent.readyState).toBe(3);
      while (FakeWS.last === silent) await vi.advanceTimersByTimeAsync(10);
    }
    expect(statuses.map((s) => s.state)).toEqual(["reconnecting", "offline"]);
    await admit();
    await vi.advanceTimersByTimeAsync(60_000);
    expect(client.status().state).toBe("online");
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

describe("renewing the token of 5 minutes on a computer whose clock is wrong", () => {
  const LIFE = 300_000;
  const HOUR = 3_600_000;
  /** When a new one is asked for in 20 minutes, in seconds. `off`: how far the clock is ahead. The server lets
   *  every one in, and says when it runs out as `says` does. */
  const asked = async (off: number, says: () => object, opts: Partial<SyncClientOptions> = {}, during?: (second: number) => void): Promise<number[]> => {
    const times: number[] = [];
    const start0 = performance.now();
    vi.setSystemTime(Date.now() + off);
    let ws: FakeWS | undefined;
    const ready = (): void => ws?.deliver({ type: "ready", role: "write", head: 0, expiresAt: Date.now() - off + LIFE, ...says() });
    start({ getToken: async (renew) => (renew && times.push(Math.round((performance.now() - start0) / 1000)), "t"), ...opts });
    ws = await admit({ head: 0, expiresAt: Date.now() - off + LIFE, ...says() });
    let answered = 0;
    for (let s = 0; s < 1200; s++) {
      during?.(s);
      await vi.advanceTimersByTimeAsync(1000);
      if (ws.of("auth").length > answered) {
        answered = ws.of("auth").length;
        ready();
      }
    }
    return times;
  };

  it("goes by how long the server says that it lasts", async () => {
    for (const off of [0, HOUR, -HOUR]) {
      expect(await asked(off, () => ({ expiresIn: LIFE }))).toEqual([270, 541, 812, 1083].map((x) => expect.closeTo(x, -1)));
      client.destroy();
    }
  });

  it("or by what the token says, where an older server doesn't", async () => {
    for (const off of [HOUR, -HOUR]) {
      expect(await asked(off, () => ({}), { tokenLeft: () => LIFE })).toHaveLength(4);
      client.destroy();
    }
  });

  it("asks twice a minute at most when nothing says it", async () => {
    const times = await asked(HOUR, () => ({}));
    expect(times[0]).toBeGreaterThanOrEqual(30);
    expect(times.length).toBeGreaterThan(20);
    expect(times.length).toBeLessThanOrEqual(40);
  });

  it("doesn't storm a host that gives the same one again, which is about to run out", async () => {
    let left = LIFE;
    const times = await asked(0, () => ({ expiresIn: left }), {}, () => (left = Math.max(1, left - 1000)));
    times.slice(1).forEach((x, i) => expect(x - times[i]!).toBeGreaterThanOrEqual(2));
  });

  /** A host that keeps a token until it has only `spare` left. The first one is `age` old. */
  const keeping = (spare: number, age = 0) => {
    let [n, came, ends] = [0, 0, performance.now() + LIFE - age];
    const left = (): number => ends - performance.now();
    return {
      left,
      getToken: async () => {
        if (left() < spare) [n, ends] = [n + 1, performance.now() + LIFE];
        came = performance.now();
        return `t${n}`;
      },
      /** What an editor makes of the token, which says how long it lasts in all. */
      tokenLeft: () => came + LIFE - performance.now(),
    };
  };

  it("gets the next one in time from a host that keeps its tokens until shortly before they end", async () => {
    for (const spare of [5_000, 10_000, 20_000]) for (const age of [0, 200_000, 285_000]) for (const older of [false, true]) {
      const { left, getToken, tokenLeft } = keeping(spare, age);
      const least: number[] = [];
      await asked(0, () => (older ? { expiresAt: Date.now() + left() } : { expiresIn: left() }), { getToken, tokenLeft }, () => void least.push(left()));
      expect(Math.min(...least), JSON.stringify({ spare, age, older })).toBeGreaterThan(0);
      client.destroy();
    }
  });

  it("renews one of 4 seconds in time, of which little more than 3 can be left when it comes", async () => {
    const left = { head: 0, expiresAt: Date.now() + 3_050, expiresIn: 3_050 };
    start({ getToken: async () => "t" });
    const ws = await admit(left);
    for (let n = 1; n <= 5; n++) {
      await vi.advanceTimersByTimeAsync(2_100); // two thirds through: the way to the server takes some time too
      expect(ws.of("auth")).toHaveLength(n);
      ws.deliver({ type: "ready", role: "write", ...left });
    }
  });

  it("isn't misled for long by a clock that is ahead by nearly as much as a token lasts", async () => {
    for (const ahead of [LIFE - 5_000, LIFE - 40_000]) {
      let n = 0;
      await asked(ahead, () => ({}), { getToken: async () => `t${n++}`, tokenLeft: () => LIFE });
      expect(n).toBeLessThanOrEqual(7);
      client.destroy();
    }
  });

  it("renews one that lasts only some seconds before it runs out", async () => {
    for (const [says, opts] of [[{ expiresIn: 9000 }, {}], [{}, { tokenLeft: () => 9000 }]] as const) {
      const times = await asked(HOUR, () => says, opts);
      times.forEach((x, i) => expect(x - (times[i - 1] ?? 0)).toBeLessThan(9));
      expect(times.length).toBeGreaterThan(130);
      expect(times.length).toBeLessThan(210);
      client.destroy();
    }
  });

  it("isn't changed by a clock that is set while the document is open", async () => {
    const set = (s: number): void => void ((s === 100 && vi.setSystemTime(Date.now() + HOUR)) || (s === 400 && vi.setSystemTime(Date.now() - 2 * HOUR)));
    expect(await asked(0, () => ({ expiresIn: LIFE }), {}, set)).toHaveLength(4);
  });

  it("asks at once when the server refuses one", async () => {
    const getToken = vi.fn(async () => "t");
    start({ getToken });
    const ws = await admit({ head: 0, expiresAt: Date.now() + LIFE, expiresIn: LIFE });
    await vi.advanceTimersByTimeAsync(272_000);
    expect(getToken).toHaveBeenCalledTimes(2);
    ws.close(WS_CLOSE.Unauthorized);
    await vi.advanceTimersByTimeAsync(1000);
    expect(getToken).toHaveBeenCalledTimes(3);
    expect(getToken).toHaveBeenLastCalledWith(true);
  });
});

describe("losing the connection", () => {
  it("deletes only its own letter when an older server comes back, which puts somebody else's first", async () => {
    const at = (offset: number, text: string): Op => ({ type: "insertText", at: { blockId: "p", offset }, text });
    let shown = doc();
    start({}, { getDocument: () => shown, applyRemote: (next) => (shown = next) });
    const edit = (op: Op): void => {
      shown = applyOps(shown, [op]);
      client.localEdit([op]);
    };
    const first = await admit({ head: 0, protocol: 2 });
    edit(at(5, "a"));
    first.deliver({ type: "change", change: { ...(first.of("submit")[0]!.change as Change), seq: 0 } });
    edit(at(6, "x"));
    expect((first.of("submit")[1]!.change as Change).ops).toEqual([{ ...at(6, "x"), continues: true }]);
    edit({ type: "deleteRange", blockId: "p", start: 6, end: 7 });
    first.close(1006);
    await vi.advanceTimersByTimeAsync(30_000);
    const second = await admit({ head: 1, protocol: 1 });
    second.deliver({ type: "change", change: { ...remote(1), ops: [at(6, "B")] } });
    second.deliver({ type: "change", change: { ...(second.of("submit")[0]!.change as Change), seq: 2, ops: [at(7, "x")] } });
    expect(textOfRuns((shown.blocks[0] as Paragraph).runs)).toBe("helloaB");
    expect((second.of("submit")[1]!.change as Change).ops).toEqual([{ type: "deleteRange", blockId: "p", start: 7, end: 8 }]);
  });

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

  it("is noticed when an edit gets no answer, though the old connection is slow to close", async () => {
    start();
    const first = await admit();
    first.close = () => {}; // a browser waits for the other side's goodbye
    client.localEdit([type("x")]);
    await vi.advanceTimersByTimeAsync(16_000);
    expect(client.status()).toEqual({ state: "reconnecting", pending: 1 });
    await vi.advanceTimersByTimeAsync(2_000);
    const next = await admit();
    expect(next.of("submit")[0]!.change).toMatchObject({ id: (first.of("submit")[0]!.change as Change).id });
    first.onclose?.({ code: 1006, reason: "" });
    expect(client.status().state).toBe("online");
  });

  it("is noticed at once when what was missed can't be fetched, though the connection is slow to close", async () => {
    let down = true;
    start({ fetchChanges: async () => { if (down) throw new Error("the server does not answer"); return [remote(0)]; } });
    await tick();
    FakeWS.last.close = () => {};
    await admit({ head: 1 });
    expect(client.status().state).toBe("reconnecting");
    down = false;
    await vi.advanceTimersByTimeAsync(1_000);
    expect(FakeWS.all).toHaveLength(2);
    await admit({ head: 1 });
    expect(client.status().state).toBe("online");
    expect(client.getVersion()).toBe(1);
  });

  it("is noticed at once when the browser goes offline, though the connection is slow to close", async () => {
    const browser = new EventTarget();
    vi.stubGlobal("window", browser);
    start();
    (await admit()).close = () => {};
    browser.dispatchEvent(new Event("offline"));
    expect(client.status().state).toBe("reconnecting");
    browser.dispatchEvent(new Event("online"));
    await admit();
    expect(FakeWS.all).toHaveLength(2);
    expect(client.status().state).toBe("online");
  });

  it("is taken up again as soon as somebody comes back to the tab, not after the pause", async () => {
    const tab = Object.assign(new EventTarget(), { hidden: true });
    vi.stubGlobal("window", new EventTarget());
    vi.stubGlobal("document", tab);
    start();
    (await admit()).close();
    expect(client.status().state).toBe("reconnecting");
    tab.dispatchEvent(new Event("visibilitychange"));
    expect(FakeWS.all).toHaveLength(1);
    tab.hidden = false;
    tab.dispatchEvent(new Event("visibilitychange"));
    await admit();
    expect(FakeWS.all).toHaveLength(2);
    expect(client.status().state).toBe("online");
  });

  it("asks for a new token after an old one was refused, also when somebody comes back before the pause is over", async () => {
    const tab = Object.assign(new EventTarget(), { hidden: false });
    vi.stubGlobal("window", new EventTarget());
    vi.stubGlobal("document", tab);
    const asked: boolean[] = [];
    start({ getToken: async (renew) => (asked.push(renew), "t") });
    (await admit()).close(4401);
    tab.dispatchEvent(new Event("visibilitychange"));
    await admit();
    expect(asked).toEqual([false, true]);
    expect(client.status().state).toBe("online");
  });

  it("stays online when a token that was asked for earlier fails later", async () => {
    const tab = Object.assign(new EventTarget(), { hidden: false });
    vi.stubGlobal("window", new EventTarget());
    vi.stubGlobal("document", tab);
    let refuse = (_: Error): void => {};
    let asks = 0;
    start({ getToken: () => (++asks === 1 ? new Promise((_, reject) => (refuse = reject)) : Promise.resolve("t")) });
    tab.dispatchEvent(new Event("visibilitychange"));
    await admit();
    refuse(new Error("too late"));
    await vi.advanceTimersByTimeAsync(0);
    expect(client.status().state).toBe("online");
  });

  it("doesn't use up its last chance on an old token that comes after one was refused", async () => {
    const tab = Object.assign(new EventTarget(), { hidden: false });
    vi.stubGlobal("window", new EventTarget());
    vi.stubGlobal("document", tab);
    let answer = (_: string): void => {};
    let asks = 0;
    start({ getToken: (renew) => (++asks === 1 ? new Promise((resolve) => (answer = resolve)) : Promise.resolve(renew ? "new" : "old")) });
    tab.dispatchEvent(new Event("visibilitychange"));
    (await admit()).close(4401);
    answer("old");
    await vi.advanceTimersByTimeAsync(0);
    expect(FakeWS.all).toHaveLength(1);
    await vi.advanceTimersByTimeAsync(1_000);
    await admit();
    expect(client.status().state).toBe("online");
  });

  it("stays turned away when a token that was asked for earlier fails later", async () => {
    const tab = Object.assign(new EventTarget(), { hidden: false });
    vi.stubGlobal("window", new EventTarget());
    vi.stubGlobal("document", tab);
    let refuse = (_: Error): void => {};
    let asks = 0;
    start({ getToken: () => (++asks === 1 ? new Promise((_, reject) => (refuse = reject)) : Promise.resolve("t")) });
    tab.dispatchEvent(new Event("visibilitychange"));
    (await admit()).close(4403);
    refuse(new Error("too late"));
    await vi.advanceTimersByTimeAsync(0);
    expect(client.status().state).toBe("failed");
  });

  it("for longer than the token lasts costs no further wait: a new one is asked for at once", async () => {
    const asked: boolean[] = [];
    start({ getToken: async (renew) => (asked.push(renew), "t") });
    (await admit()).close(1006);
    for (let i = 0; i < 7; i++) {
      await vi.advanceTimersByTimeAsync(30_000);
      FakeWS.last.close(1006);
    }
    await vi.advanceTimersByTimeAsync(30_000);
    FakeWS.last.close(4401);
    await vi.advanceTimersByTimeAsync(500);
    expect(asked.at(-1)).toBe(true);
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
    expect(client.status()).toEqual({ state: "reconnecting", pending: 1, unsaved: "briefly" });
  });

  /** A server from before version 2 that lets everybody in and fails to store what `fails` names. */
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

  it("stops after half an hour when an old server keeps failing to store an edit, and keeps that", async () => {
    const said: unknown[] = [];
    start({ onRefused: (...why) => said.push(why) });
    await admit();
    client.localEdit([type("x")]);
    const { tries, seconds } = await failing("submit");
    expect(tries).toBe(90);
    expect(seconds).toBeGreaterThan(25 * 60);
    expect(client.status()).toEqual({ state: "failed", pending: 1 });
    expect(said).toEqual([[500, "the server could not store your last change"]]);
    await vi.advanceTimersByTimeAsync(120_000);
    expect(FakeWS.all).toHaveLength(90);
  });

  it("hands back a comment that an old server keeps failing to store, and goes on", async () => {
    const said: unknown[] = [];
    start({ onRefused: (...why) => said.push(why) });
    await admit();
    const op: ReviewOp = { type: "removeThread", id: "t" };
    client.localReviewOp(op);
    expect((await failing("review")).tries).toBe(90);
    expect(client.status()).toEqual({ state: "online", pending: 0 });
    expect(said).toEqual([[500, "the server could not store it", op]]);
    // Once something is stored, a lost connection is an ordinary one again.
    FakeWS.last.close(1006);
    await vi.advanceTimersByTimeAsync(1_000);
    expect(FakeWS.all).toHaveLength(91);
  });
});

describe("an edit that is too large for a socket", () => {
  const large = "x".repeat(3_000);
  /** Limits are small here. `answer` says what becomes of what is posted. */
  const editing = async (answer: (change: Change) => Promise<Change>, more: Partial<SyncClientOptions> = {}, before: Document = doc()) => {
    let shown = before;
    const posted: string[] = [];
    const said: unknown[] = [];
    const { statuses } = start(
      { post: async (what) => {
          posted.push("change" in what ? what.change.id : what.review.id!);
          return "change" in what ? answer(structuredClone(what.change)) : undefined;
        }, onRefused: (...why) => said.push(why), ...more },
      { getDocument: () => shown, applyRemote: (next) => (shown = next) },
    );
    const edit = (...ops: Op[]): void => {
      shown = applyOps(shown, ops);
      client.localEdit(ops);
    };
    const lines = (): string[] => shown.blocks.map((b) => (b as Paragraph).runs.map((r) => r.text).join(""));
    return { posted, said, statuses, edit, lines, ws: await admit({ head: 0, protocol: 2, maxMessage: 2_000 }) };
  };
  const refuse = (status: number) => async (): Promise<Change> => { throw Object.assign(new Error("no"), { status }); };

  it("is posted once, whatever becomes of the connection, and what comes after it is sent then", async () => {
    let stored!: () => void;
    const { posted, edit, ws, statuses } = await editing((change) => new Promise((resolve) => (stored = () => resolve({ ...change, seq: 0 }))));
    edit(type(large));
    edit(type("y"));
    await tick();
    expect(client.status()).toEqual({ state: "online", pending: 2 });
    await vi.advanceTimersByTimeAsync(60_000); // a slow line isn't a dead one
    ws.close(1006);
    await vi.advanceTimersByTimeAsync(1_000);
    const next = await admit({ head: 0, protocol: 2, maxMessage: 2_000 });
    expect(posted).toHaveLength(1);
    stored();
    await tick();
    expect(FakeWS.all.flatMap((s) => s.of("submit"))).toHaveLength(1);
    next.deliver({ type: "change", change: { ...(next.of("submit")[0]!.change as Change), seq: 1 } });
    expect(client.status()).toEqual({ state: "online", pending: 0 });
    expect(statuses.some((s) => s.unsaved)).toBe(false);
  });

  it("is tried again, waiting longer each time, while the server can't take it", async () => {
    let up = false;
    const { posted, edit, said } = await editing((change) => (up ? Promise.resolve({ ...change, seq: 0 }) : refuse(503)()));
    edit(type(large));
    for (let i = 0; i < 300; i++) {
      await vi.advanceTimersByTimeAsync(1_000);
      if (FakeWS.last.readyState === 0) await admit({ head: 0, protocol: 2, maxMessage: 2_000 });
    }
    expect(posted.length).toBeGreaterThan(8);
    expect(posted.length).toBeLessThan(30);
    expect(new Set(posted).size).toBe(1);
    expect(client.status()).toMatchObject({ pending: 1, unsaved: "long" });
    up = true;
    for (let i = 0; i < 35; i++) {
      await vi.advanceTimersByTimeAsync(1_000);
      if (FakeWS.last.readyState === 0) await admit({ head: 0, protocol: 2, maxMessage: 2_000 });
    }
    expect(client.status()).toEqual({ state: "online", pending: 0 });
    expect(said).toEqual([]);
  });

  it("is not sent again when that is refused, and the rest is saved without it", async () => {
    const { posted, said, edit, lines } = await editing(refuse(413));
    const added = { ...(doc().blocks[0] as Paragraph), id: "q", runs: [{ text: large, style: {} }] } as Paragraph;
    edit({ type: "insertBlock", index: 0, block: added });
    edit({ type: "insertText", at: { blockId: "p", offset: 5 }, text: " there" });
    client.localReviewOp({ type: "removeThread", id: "t" });
    await vi.advanceTimersByTimeAsync(600_000);
    expect(posted).toHaveLength(1);
    expect(said).toEqual([[413, "it is too large"]]);
    expect(client.status()).toEqual({ state: "failed", pending: 3 });
    expect(lines()).toEqual([large, "hello there"]);
    client.leaveOutRefused();
    expect(lines()).toEqual(["hello there"]);
    const ws = await admit({ head: 0, protocol: 2, maxMessage: 2_000 });
    const change = ws.of("submit")[0]!.change as Change;
    expect(change.ops).toMatchObject([{ type: "insertText", text: " there" }]);
    ws.deliver({ type: "change", change: { ...change, seq: 0 } });
    ws.deliver({ type: "reviewAck", reviewId: (ws.of("review")[0]!.review as { id: string }).id });
    expect(client.status()).toEqual({ state: "online", pending: 0 });
    expect(posted).toHaveLength(1);
  });

  it("takes none of what was sent along with it", async () => {
    const { posted, said, edit, lines, ws } = await editing(refuse(413));
    ws.close(1006);
    const added = { ...(doc().blocks[0] as Paragraph), id: "q", runs: [{ text: large, style: {} }] } as Paragraph;
    const at = (blockId: string, start: number, end: number) => ({ start: { blockId, offset: start }, end: { blockId, offset: end } });
    const note = (id: string, anchor: object) => client.localReviewOp({ type: "addThread", t: { id, anchor, comments: [], resolved: false } } as unknown as ReviewOp);
    const suggestion = (id: string, anchor: object) => client.localReviewOp({ type: "addSuggestion", s: { id, kind: "insert", anchor, author: { id: "me" }, createdAt: 0 } } as unknown as ReviewOp);
    edit({ type: "insertText", at: { blockId: "p", offset: 5 }, text: " an hour" });
    suggestion("ours", at("p", 5, 13));
    edit({ type: "insertText", at: { blockId: "p", offset: 0 }, text: "Well, " });
    edit({ type: "insertBlock", index: 0, block: added });
    suggestion("refused", at("q", 0, 3_000));
    edit({ type: "insertText", at: { blockId: "p", offset: 0 }, text: "Oh, " });
    note("later", at("p", 0, 3));

    // The server takes whatever comes, one after the other.
    const stored: Op[] = [];
    const reviews = new Map<string, ReviewOp>(); // each id once, as the server does
    const seen = new Set<unknown>();
    let versions = 0;
    const serve = async (): Promise<void> => {
      for (let i = 0; i < 60; i++) {
        await vi.advanceTimersByTimeAsync(500);
        const socket = FakeWS.last;
        if (socket.readyState === 0) await admit({ head: versions, protocol: 2, maxMessage: 2_000 });
        for (const m of [...FakeWS.last.sent].filter((x) => !seen.has(x))) {
          seen.add(m);
          if (m.type === "submit") {
            const change = m["change"] as Change;
            stored.push(...change.ops);
            FakeWS.last.deliver({ type: "change", change: { ...change, seq: versions++ } });
          } else if (m.type === "review") {
            const { id, op } = m["review"] as { id: string; op: ReviewOp };
            if (!reviews.has(id)) reviews.set(id, op);
            FakeWS.last.deliver({ type: "reviewAck", reviewId: id });
          }
        }
      }
    };
    await serve();
    expect(said).toEqual([[413, "it is too large"]]);
    expect(stored.map((op) => (op as { text: string }).text)).toEqual([" an hour", "Well, "]);
    expect([...reviews.values()]).toMatchObject([{ s: { id: "ours", anchor: at("p", 11, 19) } }]);
    expect(new Set(posted).size).toBe(posted.length); // each part under an id of its own
    expect(posted.length).toBeLessThan(5);

    client.leaveOutRefused();
    expect(lines()).toEqual(["Oh, Well, hello an hour"]);
    await vi.advanceTimersByTimeAsync(0);
    await admit({ head: versions, protocol: 2, maxMessage: 2_000 });
    await serve();
    expect(client.status()).toEqual({ state: "online", pending: 0 });
    expect(stored.map((op) => (op as { text: string }).text)).toEqual([" an hour", "Well, ", "Oh, "]);
    expect([...reviews.values()].slice(1)).toMatchObject([{ t: { id: "later", anchor: at("p", 0, 3) } }]);
  });

  it("can be a comment", async () => {
    const { posted } = await editing(refuse(500));
    client.localReviewOp({ type: "addComment", threadId: "t", c: { id: "c", author: { id: "me", name: "Me" }, createdAt: 0, body: [{ text: large, style: {} as never }] } } as unknown as ReviewOp);
    await tick();
    expect(posted).toHaveLength(1);
    expect(client.status()).toEqual({ state: "online", pending: 0 });
  });

  it("is found to be so by something on the way that closes the connection", async () => {
    const { posted, edit, ws } = await editing(async (change) => ({ ...change, seq: 0 }));
    edit(type("x".repeat(1_000)));
    expect(ws.of("submit")).toHaveLength(1);
    ws.close(1009);
    await vi.advanceTimersByTimeAsync(1_000);
    const next = await admit({ head: 0, protocol: 2 });
    expect(next.of("submit")).toEqual([]);
    expect(posted).toHaveLength(1);
    expect(client.status()).toEqual({ state: "online", pending: 0 });
  });

  it("or by a picture that the server doesn't take", async () => {
    const upload = vi.fn(refuse(413) as () => Promise<never>);
    const { said, edit } = await editing(refuse(500), { media: { upload, download: () => undefined, toWire: (ops) => ops, fromWire: () => undefined } });
    edit(type("x"));
    await vi.advanceTimersByTimeAsync(120_000);
    expect(upload).toHaveBeenCalledTimes(1);
    expect(said).toEqual([[413, "it is too large"]]);
    expect(client.refusedEdit).toBe(true);
  });
});

it("nothing is left to save when somebody else has undone the same, and a comment after it is sent", async () => {
  const cell = (id: string) => ({ id, blocks: [{ kind: "paragraph", id: `${id}p`, revision: 0, runs: [{ text: id, style: {} }], style: {} }] });
  const back = { type: "insertTableColumn", tableId: "t", colIndex: 1, cells: [cell("c1")] } as unknown as Op;
  let shown = { ...doc(), blocks: [...doc().blocks, { kind: "table", id: "t", revision: 0, colFractions: [1], rows: [{ cells: [cell("c0")] }] }] } as unknown as Document;
  start({ fetchChanges: async () => [{ ...remote(0), ops: [back] }] }, { getDocument: () => shown, applyRemote: (next) => (shown = next) });
  const ws = await admit();
  ws.close(1006);
  shown = applyOps(shown, [back]);
  client.localEdit([back]);
  client.localReviewOp({ type: "removeThread", id: "t" });
  await vi.advanceTimersByTimeAsync(3_000);
  const next = await admit({ head: 1, protocol: 2 });
  await tick();
  next.deliver({ type: "reviewAck", reviewId: (next.of("review")[0]!.review as { id: string }).id });
  expect(client.status()).toEqual({ state: "online", pending: 0 });
});

describe("a database that can be read but not written", () => {
  /** A room whose server can't store anything while `down`. */
  const room = () => {
    const log: Change[] = [];
    const reviews: string[] = [];
    const sockets = new Set<Socket>();
    const it = { log, reviews, down: true, closed: false, refuse: false, tries: [] as number[] };
    const all = (m: object): void => sockets.forEach((s) => s.say(m));
    class Socket {
      static OPEN = 1;
      readyState = 1;
      onopen?: () => void;
      onmessage?: (ev: { data: string }) => void;
      onclose?: (ev: { code: number; reason: string }) => void;
      constructor() {
        setTimeout(() => this.onopen?.(), 5);
      }
      say(m: object): void {
        setTimeout(() => this.readyState === 1 && this.onmessage?.({ data: JSON.stringify(m) }), 5);
      }
      send(data: string): void {
        const m = JSON.parse(data) as { type: string; change: Change; review: { id: string } };
        if (m.type === "hello" && it.closed) return this.close();
        if (m.type === "hello") {
          sockets.add(this);
          this.say({ type: "ready", protocol: 2, role: "write", head: log.length });
        }
        if (m.type !== "submit" && m.type !== "review") return;
        it.tries.push(Date.now());
        const about = m.type === "submit" ? { changeId: m.change.id } : { reviewId: m.review.id };
        if (it.refuse) return this.say({ type: "error", code: 400, message: "it can't be stored", ...about });
        if (it.down) return this.say({ type: "error", code: 500, message: "internal error", ...about });
        if (m.type === "review") {
          reviews.push(m.review.id);
          return this.say({ type: "reviewAck", reviewId: m.review.id });
        }
        const ops = transformOps(m.change.ops, log.slice(m.change.baseVersion).flatMap((c) => c.ops), "right");
        log.push({ ...m.change, ops, seq: log.length });
        all({ type: "change", change: log.at(-1) });
      }
      close(): void {
        if (this.readyState === 3) return;
        this.readyState = 3;
        sockets.delete(this);
        setTimeout(() => this.onclose?.({ code: 1005, reason: "" }), 1);
      }
    }
    vi.stubGlobal("WebSocket", Socket);
    return it;
  };
  const person = (server: ReturnType<typeof room>) => {
    let shown = doc();
    const said: ConnectionStatus[] = [];
    const refused: unknown[] = [];
    start(
      { fetchChanges: async (since) => structuredClone(server.log.slice(since)), onStatus: (s) => said.push(s), onRefused: (...why) => refused.push(why) },
      { getDocument: () => shown, applyRemote: (next) => (shown = next) },
    );
    const sync = client;
    const write = (text: string): void => {
      shown = applyOps(shown, [type(text)]);
      sync.localEdit([type(text)]);
    };
    return { sync, said, refused, write, text: () => (shown.blocks[0] as Paragraph).runs.map((r) => r.text).join("") };
  };

  it("for ten minutes: two people go on typing, are told, and everything is saved by itself", async () => {
    const server = room();
    const [ann, ben] = [person(server), person(server)];
    await vi.advanceTimersByTimeAsync(100);
    ben.sync.localReviewOp({ type: "removeThread", id: "t" });
    for (let i = 0; i < 60; i++) {
      ann.write("a");
      ben.write("b");
      await vi.advanceTimersByTimeAsync(10_000);
      for (const { sync } of [ann, ben]) expect(sync.status()).toMatchObject({ unsaved: i < 6 ? "briefly" : i > 30 ? "long" : expect.any(String) });
    }
    const last = server.tries.at(-1)!;
    expect(server.tries.length).toBeLessThan(120); // both, and the comment: no more often than every 15 s
    server.down = false;
    await vi.advanceTimersByTimeAsync(31_000);
    expect(Date.now() - last).toBeLessThan(62_000);
    for (const { sync, said, refused, text } of [ann, ben]) {
      expect(sync.status()).toEqual({ state: "online", pending: 0 });
      expect(refused).toEqual([]);
      expect(said.some((s) => s.state === "failed")).toBe(false);
      expect([...text()].filter((c) => c === "a" || c === "b")).toHaveLength(120);
      expect(text()).toBe(ann.text());
    }
    expect(server.reviews).toHaveLength(1);
    ann.sync.destroy();
  });

  it("then not even that: after minutes it is long, though the edit was sent once", async () => {
    const server = room();
    const ann = person(server);
    await vi.advanceTimersByTimeAsync(100);
    ann.write("a");
    await vi.advanceTimersByTimeAsync(100);
    server.closed = true;
    await vi.advanceTimersByTimeAsync(60_000);
    expect(ann.sync.status()).toMatchObject({ pending: 1, unsaved: "briefly" });
    await vi.advanceTimersByTimeAsync(5 * 60_000);
    expect(server.tries).toHaveLength(1);
    expect(ann.sync.status()).toEqual({ state: "offline", pending: 1, unsaved: "long" });
    server.closed = false; // let in again, and refused again: it isn't unsaved only briefly now
    const from = ann.said.length;
    await vi.advanceTimersByTimeAsync(31_000);
    expect(server.tries.length).toBeGreaterThan(1);
    expect(ann.said.slice(from).map((s) => s.unsaved)).not.toContain("briefly");
    server.down = false;
    await vi.advanceTimersByTimeAsync(31_000);
    expect(ann.sync.status()).toEqual({ state: "online", pending: 0 });
    expect(ann.said.at(-1)).toEqual({ state: "online", pending: 0 }); // which takes the message away
  });

  it("gives up on what is itself refused, also after many tries", async () => {
    const server = room();
    const ann = person(server);
    await vi.advanceTimersByTimeAsync(100);
    const op: ReviewOp = { type: "removeThread", id: "t" };
    ann.sync.localReviewOp(op);
    await vi.advanceTimersByTimeAsync(60 * 60_000);
    expect(ann.refused).toEqual([]);
    server.refuse = true;
    await vi.advanceTimersByTimeAsync(31_000);
    expect(ann.refused).toEqual([[400, "it can't be stored", op]]);
    expect(ann.sync.status()).toEqual({ state: "online", pending: 0 });
    ann.write("a");
    await vi.advanceTimersByTimeAsync(100);
    expect(ann.sync.status()).toEqual({ state: "failed", pending: 1 });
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
    expect(client.status()).toEqual({ state: "reconnecting", pending: 1, unsaved: "briefly" });
    await vi.advanceTimersByTimeAsync(1_000);
    const again = await admit();
    expect(sentId(again)).toBe(id);
    again.deliver({ type: "reviewAck", reviewId: id });
    expect(client.status()).toEqual({ state: "online", pending: 0 });
  });

  it("have their replies in the server's order, and are open again after one that came last", async () => {
    const reply = (id: string): ReviewOp => ({ type: "addComment", threadId: "t", c: { id, author: { id, firstName: id, lastName: "" }, createdAt: 0, body: [] } });
    const at = { blockId: "p", offset: 0 };
    const question: ReviewOp = { type: "addThread", t: { id: "t", status: "open", anchor: { start: at, end: at }, comments: [] } };
    let layer = applyReviewOp(emptyReview("d"), question).layer;
    const apply = (op: ReviewOp): void => void (layer = applyReviewOp(layer, op).layer);
    start({}, { applyRemoteReviewOp: apply });
    const ws = await admit();
    const say = (id: string): void => (apply(reply(id)), client.localReviewOp(reply(id)));
    const hear = (id: string, op: ReviewOp): void => ws.deliver({ type: "review", review: { id, dependsOnSeq: 0, op } });
    const shown = () => [layer.threads[0]!.status, ...layer.threads[0]!.comments.map((c) => c.id)];
    say("ours");
    say("ours too");
    hear("1", { type: "setThreadStatus", threadId: "t", status: "resolved" }); // stored before ours
    hear("2", reply("theirs"));
    expect(shown()).toEqual(["open", "theirs", "ours", "ours too"]);
    for (const { review } of ws.of("review")) ws.deliver({ type: "reviewAck", reviewId: (review as { id: string }).id });
    hear("3", reply("later"));
    hear("4", { type: "setThreadStatus", threadId: "t", status: "resolved" });
    expect(shown()).toEqual(["resolved", "theirs", "ours", "ours too", "later"]);
  });

  it("are open or resolved as on the server when a reply is there twice", async () => {
    const at = { blockId: "p", offset: 0 };
    const reply = (id: string): ReviewOp => ({ type: "addComment", threadId: "t", c: { id, author: { id, firstName: id, lastName: "" }, createdAt: 0, body: [] } });
    const status = (of: "open" | "resolved"): ReviewOp => ({ type: "setThreadStatus", threadId: "t", status: of });
    const question: ReviewOp = { type: "addThread", t: { id: "t", status: "open", anchor: { start: at, end: at }, comments: [] } };
    const after = (...ops: ReviewOp[]): ReviewLayer => [question, ...ops].reduce((l, op) => applyReviewOp(l, op).layer, emptyReview("d"));
    let layer = emptyReview("d");
    let answer: (r: { layer: ReviewLayer; version: number }) => void = () => {};
    start({ fetchReview: () => new Promise((r) => (answer = r)) }, { seedReview: (l) => (layer = l), applyRemoteReviewOp: (op) => (layer = applyReviewOp(layer, op).layer) });
    const shown = () => [layer.threads[0]!.status, ...layer.threads[0]!.comments.map((c) => c.id)];

    const first = await admit();
    answer({ layer: after(), version: 0 });
    await tick();
    client.localReviewOp(reply("ours"));
    first.close(1006); // it was stored, but we aren't told, and somebody resolves the thread
    await vi.advanceTimersByTimeAsync(1_000);
    const ws = await admit();
    answer({ layer: after(reply("ours"), status("resolved")), version: 0 });
    await tick();
    expect(shown()).toEqual(["resolved", "ours"]);
    ws.deliver({ type: "reviewAck", reviewId: sentId(ws) });

    ws.close(1006);
    await vi.advanceTimersByTimeAsync(1_000);
    const next = await admit();
    // Both come live as well while the overlay that has them is on its way.
    next.deliver({ type: "review", review: { id: "1", dependsOnSeq: 0, op: status("resolved") } });
    next.deliver({ type: "review", review: { id: "2", dependsOnSeq: 0, op: reply("theirs") } });
    answer({ layer: after(reply("ours"), status("resolved"), reply("theirs")), version: 0 });
    await tick();
    expect(shown()).toEqual(["open", "ours", "theirs"]);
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

  describe("resolving a comment, also by undoing a reply,", () => {
    const by = (id: string) => ({ id, author: { id }, createdAt: 0, body: [] }) as unknown as CommentThread["comments"][number];
    const thread = (...ids: string[]): ReviewLayer => ({ ...emptyReview("d"), threads: [{ id: "t", status: "open", anchor: { start: { blockId: "p", offset: 0 }, end: { blockId: "p", offset: 1 } }, comments: ids.map(by) }] as unknown as CommentThread[] });
    const undo: ReviewOp[] = [{ type: "removeComment", threadId: "t", commentId: "mine" }, { type: "setThreadStatus", threadId: "t", status: "resolved" }];
    let layer: ReviewLayer;
    let stored: ReviewLayer;
    const begin = async (seen = false): Promise<FakeWS> => {
      stored = layer = thread("first", "mine");
      start({ fetchReview: async () => ({ layer: stored, version: 0 }) }, { getReview: () => layer, seedReview: (l) => (layer = l), applyRemoteReviewOp: (op) => (layer = applyReviewOp(layer, op).layer) });
      const ws = await admit({ head: 0, seen });
      await vi.advanceTimersByTimeAsync(0);
      return ws;
    };
    const local = (ops: ReviewOp[]): void => ops.forEach((op) => {
      layer = applyReviewOp(layer, op).layer;
      client.localReviewOp(op);
    });
    const ops = (ws: FakeWS): ReviewOp[] => ws.of("review").map((m) => (m.review as { op: ReviewOp }).op);
    const ack = (ws: FakeWS, i: number): void => ws.deliver({ type: "reviewAck", reviewId: (ws.of("review")[i]!.review as { id: string }).id });
    const reply = (id: string): object => ({ type: "review", review: { op: { type: "addComment", threadId: "t", c: by(id) }, dependsOnSeq: 0 } });
    const open: ReviewOp = { type: "setThreadStatus", threadId: "t", status: "open" };
    const now = (): unknown => [layer.threads[0]!.status, layer.threads[0]!.comments.map((c) => c.id)];

    it("leaves it open for a reply that the server had before", async () => {
      for (const known of [0, 1]) { // of the two, when the reply comes
        const ws = await begin();
        local(undo);
        for (let i = 0; i < known; i++) ack(ws, i);
        ws.deliver(reply("theirs"));
        ws.deliver(reply("more"));
        expect(ops(ws)).toEqual([...undo, open]);
        expect(now()).toEqual(["open", ["first", "theirs", "more"]]);
        client.destroy();
      }
    });

    it("also for one that came while the connection was down", async () => {
      const before = await begin();
      before.close(1006);
      local(undo);
      stored = thread("first", "mine", "theirs");
      await vi.advanceTimersByTimeAsync(2000);
      const ws = await admit();
      ack(ws, 0);
      ack(ws, 1); // while the comments are being loaded
      await vi.advanceTimersByTimeAsync(0);
      expect(ops(ws)).toEqual([...undo, open]);
      expect(now()).toEqual(["open", ["first", "theirs"]]);
    });

    it("resolves it where nobody else replied", async () => {
      const before = await begin();
      before.close(1006);
      local(undo);
      await vi.advanceTimersByTimeAsync(2000);
      const ws = await admit();
      await vi.advanceTimersByTimeAsync(0);
      expect(ops(ws)).toEqual(undo);
      expect(now()).toEqual(["resolved", ["first"]]);
    });

    it("opens again when somebody replies at the moment it is resolved, and is told what was seen", async () => {
      const ws = await begin();
      const resolve = undo[1]!;
      local([resolve]);
      expect(ws.of("review")[0]!.review).toMatchObject({ seen: ["first", "mine"] });
      ws.deliver(reply("mine")); // again
      expect(ops(ws)).toEqual([resolve]);
      ws.deliver(reply("theirs"));
      expect(ops(ws)).toEqual([resolve, open]);
      expect(now()).toEqual(["open", ["first", "mine", "theirs"]]);
    });

    it("goes by what the others do with a reply that we hadn't seen, as a server does that knows of it", async () => {
      const resolve = undo[1]!;
      const theirs = (status: "open" | "resolved", ...seen: string[]): object => ({ type: "review", review: { op: { ...resolve, status }, dependsOnSeq: 0, seen } });
      for (const known of [0, 1]) { // whether ours is stored when the reply comes
        const ws = await begin(true);
        local([resolve]);
        if (known) ack(ws, 0);
        ws.deliver(reply("theirs"));
        expect(now()).toEqual(["open", ["first", "mine", "theirs"]]);
        ws.deliver(theirs("resolved", "first", "mine", "theirs"));
        expect(now()).toEqual(["resolved", ["first", "mine", "theirs"]]);
        ws.deliver(theirs("open"));
        expect(now()).toEqual(["open", ["first", "mine", "theirs"]]);
        expect(ops(ws)).toEqual([resolve]);
        client.destroy();
      }
    });

    it.each([["resolved", "before", true], ["resolved", "after", true], ["open", "before", true], ["open", "before", false]] as const)(
      "stays %s if the others left it so while we were away, and ours is stored %s the comments are loaded", async (status, when, seen) => {
        (await begin(seen)).close(1006);
        local([undo[1]!]);
        const answered = thread("first", "mine", "theirs");
        stored = { ...answered, threads: answered.threads.map((t) => ({ ...t, status })) };
        await vi.advanceTimersByTimeAsync(2000);
        const ws = await admit({ head: 0, seen });
        if (when === "before") ack(ws, 0);
        await vi.advanceTimersByTimeAsync(0);
        if (when === "after") ack(ws, 0);
        expect(now()).toEqual([status, ["first", "mine", "theirs"]]);
        expect(ops(ws)).toEqual(seen ? [undo[1]] : [undo[1], open]);
      });

    it("stays open when the word that it was resolved comes after a later reply", async () => {
      const ws = await begin();
      const resolved = (seen?: string[]): object => ({ type: "review", review: { op: undo[1], dependsOnSeq: 0, ...(seen ? { seen } : {}) } });
      ws.deliver(reply("theirs"));
      ws.deliver(resolved(["first", "mine"])); // by way of another server
      expect(now()).toEqual(["open", ["first", "mine", "theirs"]]);
      ws.deliver(resolved(["first", "mine", "theirs"]));
      expect(now()).toEqual(["resolved", ["first", "mine", "theirs"]]);
      ws.deliver(reply("more"));
      ws.deliver(resolved()); // an older editor doesn't say
      expect(now()).toEqual(["resolved", ["first", "mine", "theirs", "more"]]);
    });
  });

  it("can be waited for, until they are here or won't come", async () => {
    let answer: (r: { layer: ReviewLayer; version: number }) => void = () => {};
    const begin = async (): Promise<string[]> => {
      const over: string[] = [];
      start({ fetchReview: () => new Promise((r) => (answer = r)) });
      void client.reviewSettled(60_000).then(() => over.push("over"));
      await vi.advanceTimersByTimeAsync(0);
      return over;
    };
    let over = await begin();
    await admit();
    expect(over).toEqual([]);
    answer({ layer: emptyReview("d"), version: 0 });
    await vi.advanceTimersByTimeAsync(0);
    expect(over).toEqual(["over"]);
    await client.reviewSettled(60_000); // at once from now on

    over = await begin();
    client.destroy();
    await vi.advanceTimersByTimeAsync(0);
    expect(over).toEqual(["over"]);

    over = await begin();
    FakeWS.last.close(WS_CLOSE.Forbidden);
    await vi.advanceTimersByTimeAsync(0);
    expect([client.status().state, over]).toEqual(["failed", ["over"]]);

    over = await begin();
    await vi.advanceTimersByTimeAsync(59_000);
    expect(over).toEqual([]);
    await vi.advanceTimersByTimeAsync(1000);
    expect(over).toEqual(["over"]);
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
    for (const state of ["online", "reconnecting", "offline"] as const) {
      expect(onlineBadge({ state, pending: 1, unsaved: "briefly" })).toMatchObject({ text: "Not saved. Trying again…", tip: expect.not.stringContaining("copy") });
      expect(onlineBadge({ state, pending: 1, unsaved: "long" }).tip).toContain("download a copy");
    }
  });
});

describe("text that others take away before it is saved", () => {
  const says = (texts: Record<string, string>): Document => ({ ...doc(), blocks: Object.entries(texts).map(([id, text]) => ({ ...doc().blocks[0]!, id, runs: [{ text, style: {} }] })) }) as unknown as Document;
  const typed = (blockId: string, offset: number, text: string): Op => ({ type: "insertText", at: { blockId, offset }, text });
  const restored = (texts: Record<string, string>): Op => ({ type: "setDocument", doc: says(texts), replaced: Object.keys(texts) });
  const split: Op = { type: "splitParagraph", at: { blockId: "q", offset: 3 }, newBlockId: "n" };
  const gone: Op = { type: "removeBlock", blockId: "q" };
  const join: Op = { type: "mergeParagraphs", firstBlockId: "p", second: { blockId: "q", offset: 3, length: 7, style: {} as never } };

  /** What we are told is lost of `ours`, typed in "one" and "new one", when `theirs` arrives. */
  const lost = async (ours: Op[], ...theirs: Op[][]) => {
    let shown = says({ p: "one", q: "new one" });
    const told: unknown[] = [];
    start({ startDocument: shown, onLost: (text, change, by) => told.push([text, change.id, by?.firstName]) }, { getDocument: () => shown, applyRemote: (next) => (shown = next) });
    const ws = await admit();
    ws.deliver({ type: "presence", siteId: "x", user: { id: "ann", firstName: "Ann", lastName: "" } });
    for (const op of ours) {
      shown = applyEdit(shown, op).doc;
      client.localEdit([op]);
    }
    for (const [seq, ops] of theirs.entries()) ws.deliver({ type: "change", change: { ...remote(seq), siteId: "server", userId: "ann", ops } });
    await tick();
    return told;
  };

  it("is told with who did it, whether it was sent or not", async () => {
    expect(await lost([typed("q", 3, " mine"), typed("q", 8, ", too")], [restored({ p: "one" })])).toEqual([["mine, too", "r0", "Ann"]]);
    expect(await lost([typed("q", 0, "This "), typed("q", 12, ".")], [gone])).toEqual([["This \u2026 .", "r0", "Ann"]]);
    expect(await lost([split, typed("n", 0, "Mine")], [restored({ p: "one" })])).toEqual([["Mine", "r0", "Ann"]]);
  });

  it("is told also where others had divided the paragraph before we heard of it, and of several at once", async () => {
    const ours = [typed("q", 7, " mine"), typed("p", 3, "!")];
    expect(await lost(ours, [split], [restored({ p: "one", q: "new" })])).toEqual([["mine", "r1", "Ann"]]);
    expect(await lost(ours, [restored({ z: "other" })])).toEqual([["!\nmine", "r0", "Ann"]]);
  });

  it("is nothing where only text of others goes, or ours is still there", async () => {
    expect(await lost([typed("p", 3, " mine")], [restored({ p: "1" })])).toEqual([]);
    expect(await lost([typed("p", 3, " mine")], [gone])).toEqual([]);
    expect(await lost([split], [gone])).toEqual([]);
    expect(await lost([typed("q", 3, "xyz"), { type: "deleteRange", blockId: "q", start: 3, end: 6 }], [gone])).toEqual([]);
    expect(await lost([typed("q", 3, " mine")], [join, { type: "removeBlock", blockId: "z" }])).toEqual([]);
    expect(await lost([], [restored({ p: "one" })])).toEqual([]);
  });

  it("is told where the same change puts the paragraph back as it was", async () => {
    const back: Op = { type: "insertBlock", index: 1, block: says({ q: "new one" }).blocks[0]! };
    expect(await lost([typed("q", 3, " mine")], [gone, back])).toEqual([["mine", "r0", "Ann"]]);
    expect(await lost([typed("p", 3, " mine")], [gone, back])).toEqual([]);
    expect(await lost([typed("q", 3, " mine")], [{ ...gone, moved: true } as Op, { ...back, moved: true } as Op])).toEqual([]);
  });

  it("is nothing where it went into the paragraph that is there again", async () => {
    expect(await lost([join, typed("p", 6, " mine")], [restored({ q: "new one" })])).toEqual([]);
    expect(await lost([typed("p", 3, " mine")], [restored({ q: "new one" })])).toEqual([["mine", "r0", "Ann"]]);
  });

  it("is told where it was in a paragraph that we had joined to one that is still there", async () => {
    const joined: Op = { type: "mergeParagraphs", firstBlockId: "p", second: { blockId: "q", offset: 3, length: 12, style: {} as never } };
    expect(await lost([typed("q", 7, " mine"), joined], [restored({ p: "one" })])).toEqual([["mine", "r0", "Ann"]]);
    expect(await lost([typed("q", 7, " mine"), joined], [gone])).toEqual([["mine", "r0", "Ann"]]);
    expect(await lost([join, typed("p", 10, " mine")], [restored({ p: "one" })])).toEqual([["mine", "r0", "Ann"]]);
  });

  it("is nothing where it is in another place now", async () => {
    const without: Op = { type: "setDocument", doc: says({ p: "one" }), replaced: [] };
    expect(await lost([join, typed("p", 10, " mine")], [without])).toEqual([]);
    expect(await lost([join, typed("p", 7, " mine")], [without])).toEqual([]);
    expect(await lost([typed("p", 3, " mine"), split, { type: "deleteRange", blockId: "n", start: 0, end: 2 }, typed("n", 2, "!")], [restored({ p: "1", q: "new" })])).toEqual([]);
  });

  it("is looked for only in what goes: somebody may come back after typing for hours", async () => {
    /** At both ends in turn, so that no two are beside each other. */
    const all = (blockId: string, length: number, count: number): Op[] => Array.from({ length: count }, (_, i) => typed(blockId, i % 2 ? length + i : 0, i % 2 ? "b " : "a "));
    const ours = [...all("p", 3, 200), ...all("q", 7, 20)];
    looked = 0;
    expect(await lost(ours, [{ type: "removeBlock", blockId: "z" }])).toEqual([]);
    expect(looked).toBe(0);
    expect(await lost(ours, [gone])).toEqual([[`${"a ".repeat(10).trim()} \u2026 ${"b ".repeat(10).trim()}`, "r0", "Ann"]]);
    expect(looked).toBeLessThan(2000);
  });

  it("is told of paragraphs that were pasted, and only of what is left of it", async () => {
    const block = { ...says({ n: "Pasted" }).blocks[0]! };
    expect(await lost([{ type: "insertBlock", index: 2, block }], [restored({ p: "one" })])).toEqual([]);
    expect(await lost([typed("q", 0, "abc"), { type: "deleteRange", blockId: "q", start: 1, end: 5 }], [gone])).toEqual([["a", "r0", "Ann"]]);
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

  it("says where the word ends that we are typing, wherever it is now", async () => {
    let shown = says("abc def");
    let end: unknown;
    start({ startVersion: 1, startDocument: shown }, {
      getDocument: () => shown,
      applyRemote: (next, _via, _ownEnd, _by, typedNow) => ((shown = next), (end = typedNow)),
    });
    const ws = await admit({ head: 1 });
    for (const op of [inserted(4, "f"), inserted(5, "o")]) {
      shown = applyEdit(shown, op).doc;
      client.localEdit([op]);
    }
    ws.deliver({ type: "change", change: { ...remote(1), siteId: "server", ops: [{ type: "setDocument", doc: says("LONG WORDS abc def"), replaced: ["p"] }] } });
    await tick();
    const text = textOfRuns((shown.blocks[0] as Paragraph).runs);
    expect(text.replace("fo", "")).toBe("LONG WORDS abc def");
    expect(end).toEqual({ blockId: "p", offset: text.indexOf("fo") + 2 });
  });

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

  it("lets us take back what we typed in an edit before, also if none was sent", async () => {
    const { text } = await away([inserted(0, "Mine "), inserted(5, "too "), { type: "deleteRange", blockId: "p", start: 6, end: 12 }, inserted(6, "!")], []);
    expect(text()).toBe("Mine t!The NEW end");
  });
});
