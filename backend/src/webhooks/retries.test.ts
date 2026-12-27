// Webhook deliveries that fail: when they are tried again, by whom, and when not any more.
// With fake time and an endpoint that isn't there.
import { WEBHOOK_EVENT, type ReviewOpEnvelope } from "@cw/shared";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { ExportLinks } from "../auth/exportLink";
import { MemoryChangeStore } from "../store/memoryStore";
import { WebhookDispatcher, type MayDeliver } from "./dispatcher";

const START = new Date("2026-03-02T10:00:00Z").getTime();
const S = 1000;
const MIN = 60 * S;
beforeEach(() => void vi.useFakeTimers({ now: START }));
afterEach(async () => {
  for (const d of dispatchers.splice(0)) await d.close();
  vi.useRealTimers();
});

const dispatchers: WebhookDispatcher[] = [];
type Answer = number | Error | Response | Promise<Response>;
interface Call { at: number; host: string; id: string; signature: string }

const setup = async (answer: (call: Call, nth: number) => Answer = () => 200) => {
  const store = new MemoryChangeStore();
  const { docId } = await store.createDocument({ version: 1, doc: { section: {}, blocks: [] } } as never);
  const calls: Call[] = [];
  const errors: unknown[] = [];
  const send = (async (url: string, init: RequestInit) => {
    const call = { at: Date.now() - START, host: new URL(url).hostname, id: (JSON.parse(init.body as string) as { id: string }).id, signature: (init.headers as Record<string, string>)["x-cw-signature"]! };
    calls.push(call);
    const a = answer(call, calls.length);
    if (a instanceof Error) throw a;
    if (typeof a === "number") return new Response(null, { status: a });
    return a instanceof Response ? a : new Promise<Response>((resolve, reject) => {
      init.signal!.addEventListener("abort", () => reject(new Error("aborted")));
      void a.then(resolve);
    });
  }) as typeof fetch;
  const serve = (mayDeliver?: MayDeliver): WebhookDispatcher => {
    const d = new WebhookDispatcher(store, new ExportLinks("l".repeat(32), "http://cw.example"), send, { report: (_, e) => void errors.push(e), ...(mayDeliver ? { mayDeliver } : {}) });
    dispatchers.push(d);
    return d;
  };
  const hook = (host = "a.example", namespace = "default") => store.scoped(namespace).createWebhook({ url: `https://${host}/`, secret: "s", events: [WEBHOOK_EVENT.CommentCreated] });
  /** Somebody comments; resolves once the first try is over. */
  const comment = async (d: WebhookDispatcher, n = 1, id = docId, namespace = "default"): Promise<void> => {
    const at = { blockId: "p", offset: 0 };
    const author = { id: "bea", firstName: "Bea", lastName: "" };
    const env: ReviewOpEnvelope = { id: `r${n}`, author, dependsOnSeq: 0, op: { type: "addThread", t: { id: `t${n}`, status: "open", anchor: { start: at, end: at }, comments: [{ id: `c${n}`, author, body: [], createdAt: 1 }] } } };
    await store.scoped(namespace).appendReviewOp(id, env);
    await d.onReviewOp(id, namespace, env);
  };
  return { store, docId, calls, errors, serve, hook, comment, log: () => store.listDeliveries() };
};
/** Within the moment that a try may come after it was due. */
const about = (seconds: number[]) => seconds.map((s) => expect.closeTo(s, 0));
const times = (calls: Call[]): number[] => calls.map((c) => c.at / S);

describe("a delivery that fails", () => {
  it("is tried again with growing pauses, always as the same one, and then given up", async () => {
    const { calls, serve, hook, comment, log, errors } = await setup((_, n) => [new Error("connect ECONNREFUSED"), 500, 503, 408, 429, 502][n - 1]!);
    await hook();
    await comment(serve());
    expect(await log()).toMatchObject([{ status: "failed", attempts: 1, responseCode: null, lastError: "connect ECONNREFUSED", createdAt: START, retryAt: START + S }]);
    await vi.advanceTimersByTimeAsync(7 * S);
    expect(await log()).toMatchObject([{ status: "failed", attempts: 3, responseCode: 503, lastError: "HTTP 503" }]);
    await vi.advanceTimersByTimeAsync(60 * MIN);
    expect(times(calls)).toEqual(about([0, 1, 6, 31, 156, 756]));
    expect(new Set(calls.map((c) => c.id)).size).toBe(1);
    expect(new Set(calls.map((c) => c.signature)).size).toBe(1);
    expect(await log()).toMatchObject([{ status: "failed", attempts: 6, responseCode: 502, createdAt: START, retryAt: null }]);
    expect(errors).toEqual([]);
  });

  it("arrives once the endpoint is back", async () => {
    const { calls, serve, hook, comment, log } = await setup(({ at }) => (at < 40 * S ? new Error("away") : 204));
    await hook();
    await comment(serve());
    await vi.advanceTimersByTimeAsync(60 * MIN);
    expect(calls).toHaveLength(5);
    expect(await log()).toMatchObject([{ status: "success", attempts: 5, responseCode: 204, lastError: null, retryAt: null }]);
  });

  it.each([400, 401, 404, 410, 422, 304])("isn't tried again after %i", async (status) => {
    const { calls, serve, hook, comment, log } = await setup(() => status);
    await hook();
    await comment(serve());
    await vi.advanceTimersByTimeAsync(60 * MIN);
    expect(calls).toHaveLength(1);
    expect(await log()).toMatchObject([{ status: "failed", attempts: 1, retryAt: null }]);
  });

  it.each([
    ["seconds", "20", 20],
    ["a date", new Date(START + 90 * S).toUTCString(), 90],
    ["less than the pause", "0", 1],
    ["too long", "86400", 600],
    ["nonsense", "soon", 1],
  ])("waits as long as Retry-After asks, within reason: %s", async (_name, value, seconds) => {
    const { calls, serve, hook, comment } = await setup((_, n) => (n === 1 ? new Response(null, { status: 503, headers: { "retry-after": value } }) : 200));
    await hook();
    await comment(serve());
    await vi.advanceTimersByTimeAsync(60 * MIN);
    expect(times(calls)).toEqual(about([0, seconds]));
  });

  it("isn't tried again when the webhook was deleted, switched off, or doesn't want the event any more", async () => {
    const { store, calls, serve, hook, comment, log, errors } = await setup(() => 500);
    const [gone, off, other] = [await hook("gone.example"), await hook("off.example"), await hook("other.example")];
    await comment(serve());
    await store.deleteWebhook(gone.id);
    await store.setWebhookActive(off.id, false);
    await store.setWebhookEvents(other.id, [WEBHOOK_EVENT.SessionEnded]);
    await vi.advanceTimersByTimeAsync(2 * S);
    await store.setWebhookActive(off.id, true);
    await vi.advanceTimersByTimeAsync(60 * MIN);
    expect(calls).toHaveLength(3);
    expect((await log()).map((d) => [d.attempts, d.retryAt])).toEqual([[1, null], [1, null]]);
    expect(errors).toEqual([]);
  });

  it.each(["in the trash", "deleted for good"])("isn't tried again when the document is %s", async (where) => {
    const { store, docId, calls, serve, hook, comment, log, errors } = await setup(() => 500);
    await hook();
    await comment(serve());
    await (where === "in the trash" ? store.setTrashed(docId, true) : store.deleteDocument(docId));
    await vi.advanceTimersByTimeAsync(60 * MIN);
    expect(calls).toHaveLength(1);
    expect(await log()).toMatchObject([{ status: "failed", attempts: 1, retryAt: null }]);
    expect(errors).toEqual([]);
  });

  it("isn't tried again by itself after somebody sent it again by hand", async () => {
    const { calls, serve, hook, comment, log } = await setup((_, n) => (n === 1 ? 500 : 200));
    await hook();
    const d = serve();
    await comment(d);
    expect(await d.resend("default", (await log())[0]!.id)).toMatchObject({ status: "success", attempts: 1 });
    await vi.advanceTimersByTimeAsync(60 * MIN);
    expect(calls).toHaveLength(2);
  });
});

describe("a host that has a say", () => {
  const heldBack = { status: "failed", responseCode: null, retryAt: null, lastError: "not sent: webhooks are held back here" };

  it("is asked before every call, and what it says no to isn't sent later", async () => {
    const asked: string[] = [];
    let may = true;
    const { calls, serve, hook, comment, log, errors } = await setup((_, n) => (n === 1 ? 503 : 200));
    await hook();
    const d = serve(async (namespace) => (asked.push(namespace), may));
    await comment(d, 1);
    may = false;
    await vi.advanceTimersByTimeAsync(2 * S);
    await comment(d, 2);
    expect(calls).toHaveLength(1);
    expect((await log()).sort((a, b) => b.attempts - a.attempts)).toMatchObject([{ ...heldBack, attempts: 1 }, { ...heldBack, attempts: 0 }]);
    expect(await d.sendTest("default", (await log())[0]!.webhookId)).toMatchObject(heldBack);
    may = true;
    await vi.advanceTimersByTimeAsync(60 * MIN);
    expect(calls).toHaveLength(1);
    // By hand it can still be sent.
    const second = (await log()).find((x) => x.attempts === 0 && x.event !== "webhook.test" && x.docId !== null)!;
    expect(await d.resend("default", second.id)).toMatchObject({ status: "success" });
    expect(new Set(asked)).toEqual(new Set(["default"]));
    expect(asked).toHaveLength(5);
    expect(errors).toEqual([]);
  });

  it.each<[string, () => Promise<boolean>]>([
    ["fails", () => Promise.reject(new Error("the directory is away"))],
    ["doesn't answer", () => new Promise(() => {})],
    ["knows nothing of the customer", async () => null as unknown as boolean],
    ["answers with a number", async () => 1 as unknown as boolean],
  ])("and %s for a while makes it wait, without counting that as a try", async (_what, ask) => {
    let away = true;
    const { calls, serve, hook, comment, log, errors } = await setup();
    await hook();
    const said = comment(serve(() => (away ? ask() : true)));
    await vi.advanceTimersByTimeAsync(10 * MIN);
    await said;
    expect(calls).toHaveLength(0);
    expect(await log()).toMatchObject([{ status: "failed", attempts: 0, retryAt: expect.any(Number) as number }]);
    expect(errors.length).toBeGreaterThan(5);
    away = false;
    await vi.advanceTimersByTimeAsync(2 * MIN);
    expect(calls).toHaveLength(1);
    expect(await log()).toMatchObject([{ status: "success", attempts: 1 }]);
  });
});

describe("deliveries that wait", () => {
  it.each([20, 40])("don't hold up another customer, though %i webhooks of one never answer", { timeout: 60_000 }, async (count) => {
    const theirs: number[] = [];
    let [open, most] = [0, 0];
    const { store, serve, hook, comment } = await setup(({ host, at }) => {
      if (host === "other.example") return theirs.push(at) === 1 ? 503 : 200;
      most = Math.max(most, ++open);
      return new Promise((r) => setTimeout(() => (open--, r(new Response(null, { status: 504 }))), 14 * S));
    });
    const { docId } = await store.scoped("other").createDocument({ version: 1, doc: { section: {}, blocks: [] } } as never);
    for (let i = 0; i < count; i++) await hook(`slow${i}.example`);
    await hook("other.example", "other");
    const d = serve();
    for (let n = 0; n < 144; n++) {
      void comment(d, n);
      if (n === 120) void comment(d, 0, docId, "other");
      await vi.advanceTimersByTimeAsync(5 * S);
    }
    await Promise.all([d.close(), vi.advanceTimersByTimeAsync(20 * S)]);
    expect(theirs).toHaveLength(2);
    expect(theirs[1]! - theirs[0]!).toBeLessThan(2 * S);
    expect(most).toBeLessThanOrEqual(3 * count + 20); // the first tries of three comments, and what one customer may have again
  });

  it("don't hold up others, and go out a few at a time for each webhook", async () => {
    let open = 0;
    let most = 0;
    const { calls, serve, hook, comment, log } = await setup(({ host, at }) => {
      if (host === "fast.example") return 200;
      if (at < 500) return new Error("away");
      most = Math.max(most, ++open);
      return new Promise((r) => setTimeout(() => (open--, r(new Response(null, { status: 200 }))), 10 * S));
    });
    await hook("slow.example");
    const d = serve();
    for (let n = 1; n <= 12; n++) await comment(d, n);
    await vi.advanceTimersByTimeAsync(5 * S);
    expect(open).toBe(5);
    await hook("fast.example");
    await Promise.race([comment(d, 13), vi.advanceTimersByTimeAsync(S)]);
    expect(calls.filter((c) => c.host === "fast.example")).toMatchObject([{ at: expect.closeTo(5 * S, -3) as number }]);
    await vi.advanceTimersByTimeAsync(MIN);
    expect(most).toBe(6); // five again, and the first try of the last comment
    expect((await log()).every((x) => x.status === "success")).toBe(true);
    expect(new Set(calls.map((c) => c.id)).size).toBe(13);
  });

  it("are taken over by the next server", async () => {
    const { calls, serve, hook, comment, log } = await setup(({ at }) => (at < 2 * MIN ? 500 : 200));
    await hook();
    const first = serve();
    await comment(first);
    await vi.advanceTimersByTimeAsync(7 * S);
    await first.close();
    await vi.advanceTimersByTimeAsync(10 * MIN);
    expect(calls).toHaveLength(3);
    serve();
    await vi.advanceTimersByTimeAsync(2 * S);
    expect(calls).toHaveLength(4);
    expect(await log()).toMatchObject([{ status: "success", attempts: 4 }]);
  });

  it("are dropped when no server was there for a day", async () => {
    const { calls, serve, hook, comment, log } = await setup(() => 500);
    await hook();
    const first = serve();
    await comment(first);
    await first.close();
    await vi.advanceTimersByTimeAsync(25 * 60 * MIN);
    serve();
    await vi.advanceTimersByTimeAsync(60 * MIN);
    expect(calls).toHaveLength(1);
    expect(await log()).toMatchObject([{ status: "failed", retryAt: null }]);
  });

  it("are tried by one of several servers", async () => {
    const { calls, serve, hook, comment } = await setup(({ at }) => (at < 20 * S ? 500 : 200));
    await hook();
    const [a] = [serve(), serve(), serve()];
    for (let n = 1; n <= 7; n++) await comment(a!, n);
    await vi.advanceTimersByTimeAsync(60 * MIN);
    expect(calls).toHaveLength(7 * 4);
  });
});

describe("stopping", () => {
  it("doesn't wait for an endpoint that doesn't answer, and leaves its delivery to the next server", async () => {
    const { calls, serve, hook, comment, log } = await setup((_, n) => (n === 1 ? new Promise<Response>(() => {}) : 200));
    await hook();
    const first = serve();
    void comment(first);
    await vi.advanceTimersByTimeAsync(100);
    const closed = first.close();
    await vi.advanceTimersByTimeAsync(3 * S);
    await closed;
    expect(await log()).toMatchObject([{ status: "failed", attempts: 1, lastError: "the server was stopped", retryAt: expect.any(Number) as number }]);
    expect(vi.getTimerCount()).toBe(0);
    serve();
    await vi.advanceTimersByTimeAsync(2 * S);
    expect(calls).toHaveLength(2);
    expect(calls[1]!.id).toBe(calls[0]!.id);
  });
});
