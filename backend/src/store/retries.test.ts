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

    const claim = { limit: 10, perWebhook: 3, except: [], leaseMs: 60_000 };
    const rounds = await Promise.all([store.claimRetries(claim), store.claimRetries(claim)]);
    rounds.push(await store.claimRetries(claim));
    const got = rounds.flatMap((r) => r.due);
    expect(got.map((d) => d.id).sort()).toEqual(waiting.map((d) => d.id).sort());
    for (const { due } of rounds) expect(due.filter((d) => d.webhookId === hookA.id).length).toBeLessThanOrEqual(3);
    expect(got.find((d) => d.webhookId === hookB.id)).toMatchObject({ body: "{}", attempts: 1, namespace: expect.stringMatching(/^b-/) as string, webhook: hookB });

    // Everything is taken: what is next is the end of a lease, or the one that waits a minute.
    const none = await store.claimRetries({ ...claim, except: [hookA.id] });
    expect(none.due).toEqual([]);
    expect(none.nextInMs! / 1000).toBeCloseTo(60, -1);
    expect(await store.claimRetries({ ...claim, except: [hookA.id, hookB.id] })).toEqual({ due: [], nextInMs: null });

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
});
