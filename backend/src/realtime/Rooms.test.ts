// The same expectations of both kinds of rooms. The Redis ones need REDIS_URL, and run
// as two "processes" sharing it.
import { randomUUID } from "node:crypto";
import { afterEach, describe, expect, it } from "vitest";
import { MemoryRooms, type Member, type Rooms } from "./Rooms";
import { RedisRooms } from "./RedisRooms";

const url = process.env.REDIS_URL;
const open: Rooms[] = [];
afterEach(() => Promise.all(open.splice(0).map((r) => r.close())));

/** Two views of the same rooms: for memory, the one process there can be. */
const kinds: Array<[string, boolean, () => [Rooms, Rooms]]> = [
  ["MemoryRooms", true, () => { const r = new MemoryRooms(); return [r, r]; }],
  ["RedisRooms", !!url, () => { const prefix = `t-${randomUUID()}:`; return [redis(prefix), redis(prefix)]; }],
];
const redis = (prefix: string, ttlMs = 30_000): RedisRooms => {
  const r = new RedisRooms(url!, { prefix, ttlMs });
  open.push(r);
  return r;
};
const member = (siteId: string): Member => ({ siteId, user: { id: siteId, firstName: "A", lastName: "" }, selection: null });
const until = async (check: () => boolean): Promise<void> => {
  for (let i = 0; i < 200 && !check(); i++) await new Promise((r) => setTimeout(r, 10));
  expect(check()).toBe(true);
};

describe.each(kinds)("%s", (_name, enabled, make) => {
  it.runIf(enabled)("knows who is present, wherever they are connected", async () => {
    const [a, b] = make();
    await a.enter("room", "1");
    await b.enter("room", "2");
    await a.describe("room", "1", member("ada"));
    expect([...(await b.members("room"))]).toEqual([["1", member("ada")]]); // 2 has not said who it is
    await b.describe("room", "2", member("bea"));
    await a.leave("room", "1");
    expect([...(await a.members("room")).keys()]).toEqual(["2"]);
    // An update still under way when its connection left must not bring it back.
    await a.describe("room", "1", member("ada"));
    expect([...(await a.members("room")).keys()]).toEqual(["2"]);
  });

  it.runIf(enabled)("ends a session once, when the last one left", async () => {
    const [a, b] = make();
    await a.enter("room", "1");
    await b.enter("room", "2");
    await a.leave("room", "1");
    expect(await a.claimEnd("room", 0)).toBe(false);
    await b.leave("room", "2");
    expect((await Promise.all([a.claimEnd("room", 0), b.claimEnd("room", 0), a.claimEnd("room", 0)])).filter(Boolean)).toHaveLength(1);
    await a.enter("room", "3");
    await a.leave("room", "3");
    expect(await b.claimEnd("room", 0)).toBe(true);
  });
});

describe.runIf(url)("RedisRooms between processes", () => {
  it("delivers each message once, everywhere it is wanted", async () => {
    const prefix = `t-${randomUUID()}:`;
    const [a, b] = [redis(prefix), redis(prefix)];
    const [gotA, gotB]: [string[], string[]] = [[], []];
    await a.subscribe("room", (m) => gotA.push(m));
    await b.subscribe("room", (m) => gotB.push(m));
    await b.subscribe("other", (m) => gotB.push(m));
    a.send("room", "one\nwith a second line");
    b.send("room", "two");
    await until(() => gotA.length === 2 && gotB.length === 2);
    expect(gotA.sort()).toEqual(["one\nwith a second line", "two"]);
    b.unsubscribe("room");
    a.send("room", "three");
    b.send("other", "four");
    await until(() => gotA.length === 3);
    expect(gotB).not.toContain("three");
  });

  it("does not end a session too early, nor lose one whose process died", async () => {
    const prefix = `t-${randomUUID()}:`;
    const [dying, other] = [redis(prefix, 300), redis(prefix)];
    await dying.enter("room", "1");
    await dying.describe("room", "1", member("ada"));
    await new Promise((r) => setTimeout(r, 500));
    expect((await other.members("room")).size).toBe(1); // kept alive past its first ttl
    await dying.close();
    expect(await other.sweep(0)).toEqual([]);
    await new Promise((r) => setTimeout(r, 400));
    expect((await other.members("room")).size).toBe(0);
    expect(await other.sweep(60_000)).toEqual([]); // empty, but not for long enough
    expect(await other.sweep(500)).toEqual(["room"]);
    expect(await other.sweep(500)).toEqual([]);
  });

  it("says so when messages may have been missed", async () => {
    const rooms = redis(`t-${randomUUID()}:`);
    let interrupted = 0;
    rooms.onInterrupted = () => interrupted++;
    await rooms.subscribe("room", () => {});
    (rooms as unknown as { sub: { disconnect(reconnect: boolean): void } }).sub.disconnect(true);
    await until(() => interrupted === 1);
    const got: string[] = [];
    await rooms.subscribe("room", (m) => got.push(m));
    rooms.send("room", "still here");
    expect(got).toEqual(["still here"]);
  });

  it("tells the others when a message could not be sent to them", async () => {
    const prefix = `t-${randomUUID()}:`;
    const [a, b] = [redis(prefix, 300), redis(prefix)];
    const missed: unknown[] = [];
    b.onInterrupted = (room) => missed.push(room);
    a.onInterrupted = () => missed.push("a itself");
    await b.subscribe("room", () => {});
    const client = (a as unknown as { redis: { publish: (...x: unknown[]) => Promise<unknown> } }).redis;
    const publish = client.publish;
    client.publish = () => Promise.reject(new Error("no connection"));
    a.send("room", "lost");
    await new Promise((r) => setTimeout(r, 150));
    client.publish = publish;
    await until(() => missed.length > 0);
    await new Promise((r) => setTimeout(r, 250));
    expect(missed).toEqual(["room"]); // once
  });
});
