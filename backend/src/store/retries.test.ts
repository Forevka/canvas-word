// The part of the delivery log that says what to try again, with both stores. Claiming
// goes across namespaces, so with Postgres this gets a database of its own.
import { randomUUID } from "node:crypto";
import { Pool } from "pg";
import { afterAll, describe, expect, it } from "vitest";
import { createPool, DATABASE_URL } from "../db";
import { PgChangeStore, type ChangeStore, type NewDelivery } from "./ChangeStore";
import { MemoryChangeStore } from "./memoryStore";
import { migrate } from "./migrate";

const root = createPool();
const dbUp = !process.env.SKIP_DB_TESTS && (await root.query("SELECT 1").then(() => true, () => false));
const name = `cw_${randomUUID().replaceAll("-", "")}`;
const url = new URL(DATABASE_URL);
url.pathname = `/${name}`;
const own = new Pool({ connectionString: url.href });
if (dbUp) {
  await root.query(`CREATE DATABASE ${name}`);
  await migrate(own);
}
afterAll(async () => {
  await own.end();
  if (dbUp) await root.query(`DROP DATABASE ${name}`);
  await root.end();
});

const kinds: Array<[string, boolean, () => ChangeStore]> = [
  ["MemoryChangeStore", true, () => new MemoryChangeStore()],
  ["PgChangeStore", dbUp, () => new PgChangeStore(own)],
];
describe.each(kinds)("deliveries to try again with %s", (_name, enabled, make) => {
  it.runIf(enabled)("are given to one caller at a time, a few of each webhook", async () => {
    const store = make();
    const [a, b] = [store.scoped(`a-${randomUUID()}`), store.scoped(`b-${randomUUID()}`)];
    const hookA = await a.createWebhook({ url: "https://a.example", secret: "sa", events: ["x"] });
    const hookB = await b.createWebhook({ url: "https://b.example", secret: "sb", events: ["x"] });
    const failed = (webhookId: string, retryInMs: number | null): NewDelivery => ({ webhookId, docId: null, event: "x", status: "failed", responseCode: 500, attempts: 1, lastError: "HTTP 500", body: "{}", retryInMs });
    const waiting = [];
    for (let i = 0; i < 4; i++) waiting.push(await a.recordDelivery(failed(hookA.id, 0)));
    waiting.push(await b.recordDelivery(failed(hookB.id, 0)));
    expect((await a.recordDelivery(failed(hookA.id, null))).retryAt).toBeNull();
    const later = await b.recordDelivery(failed(hookB.id, 60_000));
    expect(later.retryAt! - later.createdAt).toBeCloseTo(60_000, -2);

    const claim = { limit: 10, running: [], perWebhook: 3, perNamespace: 10, leaseMs: 60_000 };
    const at = (...hooks: { id: string }[]) => hooks.map((w) => ({ webhookId: w.id, namespace: "elsewhere", count: 1 }));
    const rounds = await Promise.all([store.claimRetries(claim), store.claimRetries(claim)]);
    rounds.push(await store.claimRetries(claim));
    const got = rounds.flatMap((r) => r.due);
    expect(got.map((d) => d.id).sort()).toEqual(waiting.map((d) => d.id).sort());
    for (const { due } of rounds) expect(due.filter((d) => d.webhookId === hookA.id).length).toBeLessThanOrEqual(3);
    expect(got.find((d) => d.webhookId === hookB.id)).toMatchObject({ body: "{}", attempts: 1, namespace: expect.stringMatching(/^b-/) as string, webhook: hookB });

    // Everything is taken: what is next is the end of a lease, or the one that waits a minute.
    const none = await store.claimRetries({ ...claim, running: at(hookA) });
    expect(none.due).toEqual([]);
    expect(none.nextInMs! / 1000).toBeCloseTo(60, -1);
    expect(await store.claimRetries({ ...claim, running: at(hookA, hookB) })).toEqual({ due: [], nextInMs: null });

    const { id } = waiting[0]!;
    await b.updateDelivery(id, { status: "success", responseCode: 200, attempts: 2, lastError: null }); // not theirs
    expect(await a.getDelivery(id)).toMatchObject({ status: "failed", attempts: 1 });
    await a.updateDelivery(id, { status: "failed", responseCode: 503, attempts: 2, lastError: "HTTP 503", retryInMs: 0 });
    expect((await store.claimRetries({ ...claim, limit: 1 })).due).toMatchObject([{ id, attempts: 2, responseCode: 503 }]);
    await a.updateDelivery(id, { status: "success", responseCode: 200, attempts: 3, lastError: null });
    expect(await a.getDelivery(id)).toMatchObject({ status: "success", attempts: 3, retryAt: null, createdAt: waiting[0]!.createdAt });

    await a.recordDelivery(failed(hookA.id, 0));
    await a.deleteWebhook(hookA.id);
    expect((await store.claimRetries(claim)).due).toEqual([]);
  });

  it.runIf(enabled)("are given to namespaces in turn, and to no more than a few of each", async () => {
    const store = make();
    const failed = (webhookId: string, retryInMs: number): NewDelivery => ({ webhookId, docId: null, event: "x", status: "failed", responseCode: 500, attempts: 1, lastError: "HTTP 500", body: "{}", retryInMs });
    const [many, few] = [`many-${randomUUID()}`, `few-${randomUUID()}`];
    const hooks: { id: string }[] = [];
    for (let i = 0; i < 4; i++) hooks.push(await store.scoped(many).createWebhook({ url: "https://m.example", secret: "s", events: ["x"] }));
    // Theirs are due for longer, and those of the first webhook for the longest.
    for (const [i, w] of hooks.entries()) for (let n = 0; n < 3; n++) await store.scoped(many).recordDelivery(failed(w.id, -100_000 + i * 1000 + n));
    const hook = await store.scoped(few).createWebhook({ url: "https://f.example", secret: "s", events: ["x"] });
    for (let n = 0; n < 2; n++) await store.scoped(few).recordDelivery(failed(hook.id, -1000 + n));

    const claim = { limit: 3, running: [], perWebhook: 3, perNamespace: 6, leaseMs: 60_000 };
    const who = (r: { due: { namespace: string; webhookId: string }[] }) => r.due.map((d) => (d.namespace === few ? "few" : `many ${hooks.findIndex((w) => w.id === d.webhookId)}`)).sort();
    expect(who(await store.claimRetries(claim))).toEqual(["few", "many 0", "many 1"]);
    // Four of the many are running already, so there is room for two, and the few come first.
    const running = [{ webhookId: hooks[0]!.id, namespace: many, count: 1 }, { webhookId: hooks[1]!.id, namespace: many, count: 3 }];
    expect(who(await store.claimRetries({ ...claim, running, limit: 1 }))).toEqual(["few"]);
    const rest = await store.claimRetries({ ...claim, running, limit: 10 });
    expect(who(rest)).toEqual(["many 2", "many 3"]);
    // More of theirs is due, but there is no use in asking before something is done.
    expect(rest.nextInMs! / 1000).toBeCloseTo(60, -1);
  });

  it.runIf(enabled)("keep the result of whoever had them last", async () => {
    const store = make().scoped(`late-${randomUUID()}`);
    const { id: webhookId } = await store.createWebhook({ url: "https://l.example", secret: "s", events: ["x"] });
    const { id } = await store.recordDelivery({ webhookId, docId: null, event: "x", status: "failed", responseCode: 500, attempts: 1, lastError: "HTTP 500", body: "{}", retryInMs: 0 });
    const claim = { limit: 100, running: [], perWebhook: 5, perNamespace: 5, leaseMs: 30 };
    const mine = async (leaseMs: number) => (await store.claimRetries({ ...claim, leaseMs })).due.find((d) => d.id === id)!;
    const stalled = await mine(30);
    await new Promise((r) => setTimeout(r, 60));
    const other = await mine(60_000);
    const late = { status: "failed" as const, responseCode: null, attempts: 2, lastError: "timeout", retryInMs: 0 };
    await store.updateDelivery(id, late, stalled.retryAt);
    expect(await store.getDelivery(id)).toMatchObject({ attempts: 1, retryAt: other.retryAt });
    await store.updateDelivery(id, { status: "success", responseCode: 200, attempts: 2, lastError: null }, other.retryAt);
    await store.updateDelivery(id, late, stalled.retryAt);
    expect(await store.getDelivery(id)).toMatchObject({ status: "success", lastError: null, retryAt: null });
  });
});
