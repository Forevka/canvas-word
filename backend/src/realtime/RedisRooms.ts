// Rooms shared between server processes through Redis. Postgres stays the only record
// of documents: lose Redis and people stop seeing each other live, but whoever is connected
// goes on editing and no edit is lost. New connections wait until it is back.
//
// Presence is a sorted set per room, connection → the time (Redis's clock) it is known
// to be there until. Processes keep pushing that forward for their own connections, so
// those of a crashed process run out by themselves. Entries stay for a while after
// their time: the latest one tells how long the room has been empty.
import { randomUUID } from "node:crypto";
import { Redis, type RedisOptions } from "ioredis";
import type { Member, Rooms } from "./Rooms";

export interface RedisRoomsOptions {
  /** Prepended to every key and channel, to share a Redis with something else. */
  prefix?: string;
  /** How long after a process dies its connections still count. */
  ttlMs?: number;
  /** More options for ioredis, e.g. `{ tls: {} }`. */
  redis?: Partial<RedisOptions>;
}

const NOW = "local t = redis.call('TIME'); local now = t[1] * 1000 + math.floor(t[2] / 1000);";
const SCRIPTS = {
  // KEYS: until, open · ARGV: ttl, room, connection…
  cwKeep: {
    numberOfKeys: 2,
    lua: `${NOW}
      redis.call('ZREMRANGEBYSCORE', KEYS[1], '-inf', now - 3600000)
      for i = 3, #ARGV do redis.call('ZADD', KEYS[1], now + ARGV[1], ARGV[i]) end
      redis.call('SADD', KEYS[2], ARGV[2])`,
  },
  // KEYS: until, members · ARGV: connection
  cwLeave: {
    numberOfKeys: 2,
    lua: `${NOW}
      redis.call('ZADD', KEYS[1], 'XX', now, ARGV[1])
      redis.call('HDEL', KEYS[2], ARGV[1])`,
  },
  // KEYS: until, members · returns [connection, json, …]
  cwMembers: {
    numberOfKeys: 2,
    lua: `${NOW}
      local out = {}
      for _, id in ipairs(redis.call('ZRANGEBYSCORE', KEYS[1], '(' .. now, '+inf')) do
        local m = redis.call('HGET', KEYS[2], id)
        if m then out[#out + 1] = id; out[#out + 1] = m end
      end
      return out`,
  },
  // KEYS: until, members, open · ARGV: room, idle · returns 1 if the caller got it
  cwEnd: {
    numberOfKeys: 3,
    lua: `${NOW}
      local last = redis.call('ZREVRANGE', KEYS[1], 0, 0, 'WITHSCORES')
      if last[2] and tonumber(last[2]) > now - ARGV[2] then return 0 end
      redis.call('DEL', KEYS[1], KEYS[2])
      return redis.call('SREM', KEYS[3], ARGV[1])`,
  },
};

/** A connection can be open and yet dead. Nobody should wait for that. */
const COMMAND_TIMEOUT_MS = 5_000;
/** Says that messages for a room were lost. */
const MISSED = "!missed";

interface Commands {
  cwKeep(until: string, open: string, ttl: number, room: string, ...connections: string[]): Promise<unknown>;
  cwLeave(until: string, members: string, connection: string): Promise<unknown>;
  cwMembers(until: string, members: string): Promise<string[]>;
  cwEnd(until: string, members: string, open: string, room: string, idleMs: number): Promise<number>;
}

export class RedisRooms implements Rooms {
  onInterrupted?: (room?: string) => void;
  private readonly me = randomUUID();
  private readonly redis: Redis & Commands;
  private readonly sub: Redis;
  private readonly listeners = new Map<string, (message: string) => void>();
  private readonly mine = new Map<string, Set<string>>();
  private readonly prefix: string;
  private readonly ttlMs: number;
  /** Rooms where the other processes may have missed something. */
  private readonly missed = new Set<string>();
  private readonly beat: ReturnType<typeof setInterval>;

  constructor(url: string, opts: RedisRoomsOptions = {}) {
    this.prefix = opts.prefix ?? "cw:";
    this.ttlMs = opts.ttlMs ?? 30_000;
    // ioredis's own types don't allow for exactOptionalPropertyTypes, hence the cast.
    const connect = (extra: object): Redis => new Redis(url, { commandTimeout: COMMAND_TIMEOUT_MS, ...opts.redis, ...extra } as never);
    this.redis = connect({ scripts: SCRIPTS }) as Redis & Commands;
    this.sub = connect({});
    for (const r of [this.redis, this.sub]) r.on("error", (e: Error) => console.error("[cw-server] redis:", e.message));

    this.sub.on("message", (channel: string, data: string) => {
      const cut = data.indexOf("\n");
      if (data.slice(0, cut) === this.me) return; // delivered when it was sent
      const [room, message] = [channel.slice(this.prefix.length + 2), data.slice(cut + 1)];
      if (message === MISSED) this.onInterrupted?.(room);
      else this.listeners.get(room)?.(message);
    });
    let lost = false;
    this.sub.on("close", () => (lost = true));
    // ioredis has subscribed to everything again by the time this fires.
    this.sub.on("ready", () => {
      if (lost && this.listeners.size > 0) this.onInterrupted?.();
      lost = false;
    });

    this.beat = setInterval(() => {
      for (const [room, ids] of this.mine) void this.keep(room, [...ids]).catch(() => undefined);
      for (const room of this.missed) this.publish(room, MISSED);
    }, this.ttlMs / 3);
    this.beat.unref();
  }

  private key(kind: "until" | "members", room: string): string {
    return `${this.prefix}${kind}:${room}`;
  }
  private get open(): string {
    return `${this.prefix}open`;
  }
  private channel(room: string): string {
    return `${this.prefix}m:${room}`;
  }
  private keep(room: string, connections: string[]): Promise<unknown> {
    return this.redis.cwKeep(this.key("until", room), this.open, this.ttlMs, room, ...connections);
  }

  async subscribe(room: string, deliver: (message: string) => void): Promise<void> {
    this.listeners.set(room, deliver);
    await this.sub.subscribe(this.channel(room));
  }
  unsubscribe(room: string): void {
    this.listeners.delete(room);
    void this.sub.unsubscribe(this.channel(room)).catch(() => undefined);
  }
  send(room: string, message: string): void {
    // Straight to the sockets here, so that this process does not depend on Redis.
    this.listeners.get(room)?.(message);
    this.publish(room, message);
  }
  /** To the other processes. If it can't be sent, they are told to catch up as soon as that
   *  can be: they have no other way to notice. */
  private publish(room: string, message: string): void {
    this.redis.publish(this.channel(room), `${this.me}\n${message}`).then(
      () => message === MISSED && this.missed.delete(room),
      () => this.missed.add(room),
    );
  }

  async enter(room: string, connection: string): Promise<void> {
    this.mine.set(room, (this.mine.get(room) ?? new Set()).add(connection));
    await this.keep(room, [connection]);
  }
  async leave(room: string, connection: string): Promise<void> {
    const ids = this.mine.get(room);
    ids?.delete(connection);
    if (ids?.size === 0) this.mine.delete(room);
    await this.redis.cwLeave(this.key("until", room), this.key("members", room), connection);
  }
  async describe(room: string, connection: string, member: Member): Promise<void> {
    if (this.mine.get(room)?.has(connection)) await this.redis.hset(this.key("members", room), connection, JSON.stringify(member));
  }
  async members(room: string): Promise<Map<string, Member>> {
    const flat = await this.redis.cwMembers(this.key("until", room), this.key("members", room));
    const out = new Map<string, Member>();
    for (let i = 0; i < flat.length; i += 2) out.set(flat[i]!, JSON.parse(flat[i + 1]!) as Member);
    return out;
  }

  async claimEnd(room: string, idleMs: number): Promise<boolean> {
    // Timers and Redis's clock differ by a little; early by half a second is fine.
    const idle = Math.max(0, idleMs - 500);
    return (await this.redis.cwEnd(this.key("until", room), this.key("members", room), this.open, room, idle)) === 1;
  }
  async sweep(idleMs: number): Promise<string[]> {
    const ended: string[] = [];
    for (const room of await this.redis.smembers(this.open)) if (await this.claimEnd(room, idleMs)) ended.push(room);
    return ended;
  }

  async close(): Promise<void> {
    clearInterval(this.beat);
    await this.redis.ping().catch(() => undefined); // answered after everything sent before it
    this.redis.disconnect();
    this.sub.disconnect();
  }
}
