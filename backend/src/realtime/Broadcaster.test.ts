import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { WS_MSG, type UserInfo } from "@cw/shared";
import { Broadcaster } from "./Broadcaster";
import { MemoryRooms, type Rooms } from "./Rooms";
import { RedisRooms } from "./RedisRooms";

// Minimal fake `ws` socket: just enough surface for Broadcaster (readyState/OPEN,
// a send spy, and a close handler we can fire manually). Cast to the ws type the
// Broadcaster expects — it only ever touches these members.
interface FakeWs {
  readyState: number;
  OPEN: number;
  send: ReturnType<typeof vi.fn>;
  on: (ev: string, cb: () => void) => void;
  close: () => void;
}

function makeWs(): FakeWs {
  let closeHandler: (() => void) | undefined;
  const ws: FakeWs = {
    OPEN: 1,
    readyState: 1,
    send: vi.fn(),
    on: (ev, cb) => {
      if (ev === "close") closeHandler = cb;
    },
    close: () => closeHandler?.(),
  };
  return ws;
}

// Decode the JSON payloads a socket received, newest-last.
const sent = (ws: FakeWs): unknown[] => ws.send.mock.calls.map((c) => JSON.parse(c[0] as string));
const sentOfType = (ws: FakeWs, type: string): Record<string, unknown>[] =>
  sent(ws).filter((m): m is Record<string, unknown> => (m as { type?: string }).type === type);

// Broadcaster is typed against ws.WebSocket; our fake is structurally compatible
// for the members it uses, so this cast is the test seam.
// eslint-disable-next-line @typescript-eslint/no-explicit-any
const asWs = (w: FakeWs): any => w;

const alice: UserInfo = { id: "u1", firstName: "Al", lastName: "Ice" };
const bob: UserInfo = { id: "u2", firstName: "Bo", lastName: "B" };

describe("Broadcaster", () => {
  beforeEach(() => {
    vi.useFakeTimers();
  });
  afterEach(() => {
    vi.useRealTimers();
  });

  describe("hello", () => {
    it("sends the joining client a roster of the existing members", async () => {
      const b = new Broadcaster();
      const a = makeWs();
      const c = makeWs();
      await b.join("ns", "doc", asWs(a));
      await b.join("ns", "doc", asWs(c));
      // a identifies first so it appears in c's roster.
      await b.hello(asWs(a), "siteA", alice);
      await b.hello(asWs(c), "siteC", bob);

      const roster = sentOfType(c, WS_MSG.Roster);
      expect(roster).toHaveLength(1);
      expect(roster[0]!.entries).toEqual([{ siteId: "siteA", user: alice, selection: null }]);
    });

    it("announces the new client's presence to the rest of the room but not itself", async () => {
      const b = new Broadcaster();
      const a = makeWs();
      const c = makeWs();
      await b.join("ns", "doc", asWs(a));
      await b.join("ns", "doc", asWs(c));
      await b.hello(asWs(a), "siteA", alice);
      a.send.mockClear();
      c.send.mockClear();

      await b.hello(asWs(c), "siteC", bob);

      // a receives c's presence; c does not receive its own.
      const presenceToA = sentOfType(a, WS_MSG.Presence);
      expect(presenceToA).toHaveLength(1);
      expect(presenceToA[0]).toMatchObject({ siteId: "siteC", user: bob, selection: null });
      expect(sentOfType(c, WS_MSG.Presence)).toHaveLength(0);
    });

    it("does not bring back somebody who left while the roster was on its way", async () => {
      const rooms = new MemoryRooms();
      const b = new Broadcaster({ rooms });
      const [a, c] = [makeWs(), makeWs()];
      await b.join("ns", "doc", asWs(a));
      await b.join("ns", "doc", asWs(c));
      await b.hello(asWs(a), "siteA", alice);
      const members = rooms.members.bind(rooms);
      vi.spyOn(rooms, "members").mockImplementationOnce(async (room) => {
        const found = await members(room);
        a.close();
        return found;
      });
      await b.hello(asWs(c), "siteC", bob);
      expect(sent(c).map((m) => (m as { type: string }).type).filter((t) => t !== WS_MSG.Presence)).toEqual([WS_MSG.Roster, WS_MSG.Leave]);
    });

    it("does not announce somebody who has left meanwhile, and survives rooms that fail", async () => {
      vi.spyOn(console, "error").mockImplementation(() => undefined);
      const rooms = new MemoryRooms();
      const b = new Broadcaster({ rooms });
      const [a, c] = [makeWs(), makeWs()];
      await b.join("ns", "doc", asWs(a));
      await b.join("ns", "doc", asWs(c));
      vi.spyOn(rooms, "describe").mockImplementationOnce(async () => c.close());
      await b.hello(asWs(c), "siteC", bob);
      expect(sentOfType(a, WS_MSG.Presence)).toEqual([]);

      const d = makeWs();
      await b.join("ns", "doc", asWs(d));
      vi.spyOn(rooms, "members").mockRejectedValueOnce(new Error("down"));
      vi.spyOn(rooms, "describe").mockRejectedValueOnce(new Error("down"));
      await b.hello(asWs(d), "siteD", bob);
      expect(sentOfType(d, WS_MSG.Roster)).toHaveLength(1);
      expect(sentOfType(a, WS_MSG.Presence)).toHaveLength(1);
      vi.restoreAllMocks();
    });

    it("gives up its place when joining failed halfway", async () => {
      const rooms = new MemoryRooms();
      const b = new Broadcaster({ rooms });
      vi.spyOn(rooms, "subscribe").mockRejectedValueOnce(new Error("down"));
      const leave = vi.spyOn(rooms, "leave");
      const a = makeWs();
      await expect(b.join("ns", "doc", asWs(a))).rejects.toThrow("down");
      a.close();
      await vi.waitFor(() => expect(leave).toHaveBeenCalledTimes(1));
    });

    it("does nothing if the socket never joined", async () => {
      const b = new Broadcaster();
      const a = makeWs();
      await b.hello(asWs(a), "siteA", alice);
      expect(a.send).not.toHaveBeenCalled();
    });
  });

  describe("presence", () => {
    it("relays a caret move to the rest of the room, excluding the sender", async () => {
      const b = new Broadcaster();
      const a = makeWs();
      const c = makeWs();
      await b.join("ns", "doc", asWs(a));
      await b.join("ns", "doc", asWs(c));
      await b.hello(asWs(a), "siteA", alice);
      await b.hello(asWs(c), "siteC", bob);
      a.send.mockClear();
      c.send.mockClear();

      const selection = { anchor: 3, focus: 5 };
      await b.presence(asWs(a), selection);

      const toC = sentOfType(c, WS_MSG.Presence);
      expect(toC).toHaveLength(1);
      expect(toC[0]).toMatchObject({ siteId: "siteA", user: alice, selection });
      expect(sentOfType(a, WS_MSG.Presence)).toHaveLength(0);
    });

    it("ignores presence from a socket that never sent hello (no siteId)", async () => {
      const b = new Broadcaster();
      const a = makeWs();
      const c = makeWs();
      await b.join("ns", "doc", asWs(a));
      await b.join("ns", "doc", asWs(c));
      c.send.mockClear();
      await b.presence(asWs(a), { anchor: 1 });
      expect(c.send).not.toHaveBeenCalled();
    });
  });

  describe("publish", () => {
    it("sends an accepted change to the whole room including the sender", async () => {
      const b = new Broadcaster();
      const a = makeWs();
      const c = makeWs();
      await b.join("ns", "doc", asWs(a));
      await b.join("ns", "doc", asWs(c));
      // eslint-disable-next-line @typescript-eslint/no-explicit-any
      const change = { id: "ch1", ops: [] } as any;

      b.publish("ns", "doc", change);

      expect(sentOfType(a, WS_MSG.Change)).toEqual([{ type: WS_MSG.Change, change }]);
      expect(sentOfType(c, WS_MSG.Change)).toEqual([{ type: WS_MSG.Change, change }]);
    });

    it("delivers nothing for an unknown room", async () => {
      const b = new Broadcaster();
      const a = makeWs();
      await b.join("ns", "doc", asWs(a));
      // eslint-disable-next-line @typescript-eslint/no-explicit-any
      b.publish("ns", "other-doc", { id: "x", ops: [] } as any);
      expect(a.send).not.toHaveBeenCalled();
    });
  });

  describe("rooms", () => {
    it("are separate for the same id in another namespace", async () => {
      const b = new Broadcaster();
      const [a, c] = [makeWs(), makeWs()];
      await b.join("one", "doc", asWs(a));
      await b.join("two", "doc", asWs(c));
      // eslint-disable-next-line @typescript-eslint/no-explicit-any
      b.publish("one", "doc", { id: "x", ops: [] } as any);
      expect(a.send).toHaveBeenCalledTimes(1);
      expect(c.send).not.toHaveBeenCalled();
    });

    it("lose everyone when the document is deleted, before the id can be used again", async () => {
      const b = new Broadcaster();
      const [old, fresh] = [makeWs(), makeWs()];
      const close = vi.spyOn(old, "close");
      await b.join("ns", "doc", asWs(old));
      b.evict("ns", "doc", 4404);
      expect(close).toHaveBeenCalledWith(4404, "document deleted");
      await b.join("ns", "doc", asWs(fresh));
      // eslint-disable-next-line @typescript-eslint/no-explicit-any
      b.publish("ns", "doc", { id: "x", ops: [] } as any);
      expect(old.send).not.toHaveBeenCalled();
      expect(fresh.send).toHaveBeenCalledTimes(1);
    });
  });

  describe("publishReview", () => {
    it("sends a review op to the room but excludes the sender", async () => {
      const b = new Broadcaster();
      const a = makeWs();
      const c = makeWs();
      await b.join("ns", "doc", asWs(a));
      await b.join("ns", "doc", asWs(c));
      // eslint-disable-next-line @typescript-eslint/no-explicit-any
      const env = { op: { type: "addThread" }, dependsOnSeq: 0 } as any;

      b.publishReview("ns", "doc", env, asWs(a));

      expect(sentOfType(a, WS_MSG.Review)).toHaveLength(0);
      expect(sentOfType(c, WS_MSG.Review)).toEqual([{ type: WS_MSG.Review, review: env }]);
    });
  });

  describe("close / leave", () => {
    it("broadcasts a Leave with the closer's siteId to the remaining room", async () => {
      const b = new Broadcaster();
      const a = makeWs();
      const c = makeWs();
      await b.join("ns", "doc", asWs(a));
      await b.join("ns", "doc", asWs(c));
      await b.hello(asWs(a), "siteA", alice);
      await b.hello(asWs(c), "siteC", bob);
      a.send.mockClear();
      c.send.mockClear();

      a.close();

      const leave = sentOfType(c, WS_MSG.Leave);
      expect(leave).toEqual([{ type: WS_MSG.Leave, siteId: "siteA" }]);
    });

    it("does not send a Leave when the closing client never identified (no siteId)", async () => {
      const b = new Broadcaster();
      const a = makeWs();
      const c = makeWs();
      await b.join("ns", "doc", asWs(a));
      await b.join("ns", "doc", asWs(c));
      c.send.mockClear();

      a.close();

      expect(sentOfType(c, WS_MSG.Leave)).toHaveLength(0);
    });
  });

  describe("debounced session end", () => {
    it("fires onSessionEnd after debounceMs once the room empties", async () => {
      const onEnd = vi.fn();
      const b = new Broadcaster({ onSessionEnd: onEnd, sessionEndMs: 100 });
      const a = makeWs();
      await b.join("ns", "doc", asWs(a));
      await b.hello(asWs(a), "siteA", alice);

      a.close();
      expect(onEnd).not.toHaveBeenCalled();

      await vi.advanceTimersByTimeAsync(99);
      expect(onEnd).not.toHaveBeenCalled();

      await vi.advanceTimersByTimeAsync(1);
      expect(onEnd).toHaveBeenCalledTimes(1);
      expect(onEnd).toHaveBeenCalledWith("doc", { namespace: "ns", lastEditor: alice });
    });

    it("passes an empty ctx when the last connection had no identified user", async () => {
      const onEnd = vi.fn();
      const b = new Broadcaster({ onSessionEnd: onEnd, sessionEndMs: 50 });
      const a = makeWs();
      await b.join("ns", "doc", asWs(a));

      a.close();
      await vi.advanceTimersByTimeAsync(50);

      expect(onEnd).toHaveBeenCalledWith("doc", { namespace: "ns" });
    });

    it("cancels the pending session end if someone rejoins before it elapses", async () => {
      const onEnd = vi.fn();
      const b = new Broadcaster({ onSessionEnd: onEnd, sessionEndMs: 100 });
      const a = makeWs();
      await b.join("ns", "doc", asWs(a));
      await b.hello(asWs(a), "siteA", alice);

      a.close();
      await vi.advanceTimersByTimeAsync(50);

      // Someone rejoins → the pending timer must be cleared.
      const c = makeWs();
      await b.join("ns", "doc", asWs(c));

      await vi.advanceTimersByTimeAsync(100);
      expect(onEnd).not.toHaveBeenCalled();
    });

    it("does not schedule anything when no onSessionEnd callback was provided", async () => {
      const b = new Broadcaster({ sessionEndMs: 10 });
      const a = makeWs();
      await b.join("ns", "doc", asWs(a));
      a.close();
      // Nothing to assert beyond "no throw"; advancing timers must be a no-op.
      await vi.advanceTimersByTimeAsync(50);
    });
  });
});

describe("a socket that may not have comments", () => {
  const url = process.env.REDIS_URL;
  /** Two processes that hear each other, through Redis if there is one. */
  const pairs: Array<[string, boolean, () => [Rooms, Rooms]]> = [
    ["memory", true, () => {
      const both: MemoryRooms[] = [new MemoryRooms(), new MemoryRooms()];
      for (const r of both) r.send = (room, message) => both.forEach((x) => MemoryRooms.prototype.send.call(x, room, message));
      return [both[0]!, both[1]!];
    }],
    ["Redis", !!url, () => {
      const prefix = `t-${crypto.randomUUID()}:`;
      return [new RedisRooms(url!, { prefix }), new RedisRooms(url!, { prefix })];
    }],
  ];
  for (const [name, enabled, make] of pairs) it.runIf(enabled)(`gets everything else, whichever process it comes from (${name})`, async () => {
    const rooms = make();
    const [here, there] = rooms.map((r) => new Broadcaster({ rooms: r })) as [Broadcaster, Broadcaster];
    const [reader, other, sender] = [makeWs(), makeWs(), makeWs()];
    await here.join("ns", "doc", asWs(reader), false);
    await here.join("ns", "doc", asWs(other));
    await there.join("ns", "doc", asWs(sender));
    const types = (ws: FakeWs): string[] => sentOfType(ws, WS_MSG.Review).map((m) => (m.review as { op: { type: string } }).op.type);
    for (const b of [here, there]) {
      for (const type of ["addThread", "addSuggestion", "removeComment", "fromTheFuture", "removeSuggestion"]) {
        b.publishReview("ns", "doc", { author: bob, dependsOnSeq: 0, op: { type } } as never, asWs(sender));
      }
    }
    await vi.waitFor(() => expect(types(other)).toHaveLength(10));
    expect(types(reader).sort()).toEqual(["addSuggestion", "addSuggestion", "removeSuggestion", "removeSuggestion"]);
    here.setComments(asWs(reader), true);
    there.publishReview("ns", "doc", { author: bob, dependsOnSeq: 0, op: { type: "addThread" } } as never, asWs(sender));
    await vi.waitFor(() => expect(types(reader)).toContain("addThread"));
    await Promise.all(rooms.map((r) => r.close()));
  });
});
