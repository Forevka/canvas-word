// Live change broadcast + presence for the sockets of this process, and the debounced
// "session ended" signal. How messages and presence reach other processes is up to
// `Rooms`; transport-agnostic (works with any ws socket).
import { randomUUID } from "node:crypto";
import type { WebSocket } from "ws";
import { isKnownTo, PROTOCOL_VERSION, WS_MSG, type Change, type ReviewOpEnvelope, type UserInfo } from "@cw/shared";
import { logged, type Report } from "../report";
import { MemoryRooms, type Member, type Rooms } from "./Rooms";

interface Conn {
  id: string;
  room: string;
  siteId?: string;
  user?: UserInfo | undefined;
  selection?: unknown;
  /** False: comments are not for them. */
  comments: boolean;
  /** The version of the protocol that it speaks, once it has said so. */
  protocol?: number;
  /** It was sent something before, which an older editor doesn't know. */
  misses?: boolean;
  /** Settles when it has entered the room, or failed to. */
  joined: Promise<void>;
  /** What arrived since the roster was asked for. It comes after the roster: an older one
   *  would bring back somebody who has just left. */
  held?: string[] | undefined;
}

export interface SessionEnd {
  namespace: string;
  /** Best effort: whoever's connection closed last. */
  lastEditor?: UserInfo;
}

export interface BroadcasterOptions {
  rooms?: Rooms;
  onSessionEnd?: (docId: string, ctx: SessionEnd) => void;
  report?: Report;
  /** How long a room has to stay empty before its session counts as over. */
  sessionEndMs?: number;
  /** How often to look for sessions whose process died. */
  sweepMs?: number;
}

/** A room belongs to a document in its namespace, as storage sees it. */
const roomKey = (namespace: string, docId: string): string => JSON.stringify([namespace, docId]);
const parseKey = (key: string): [namespace: string, docId: string] => JSON.parse(key) as [string, string];

/** Room messages are "<what>\n<payload>": a connection id the payload is not for (or
 *  nothing), or EVICT with a close code. */
const EVICT = "!evict";

/** Every review op that isn't clearly about a suggestion. */
const isAboutComments = (payload: string): boolean => {
  const msg = JSON.parse(payload) as { type: string; review?: ReviewOpEnvelope };
  return msg.type === WS_MSG.Review && !/Suggestion$/.test(msg.review?.op.type ?? "");
};

const isKnownToAll = (payload: string): boolean => {
  const msg = JSON.parse(payload) as { type: string; change?: Change };
  return msg.type !== WS_MSG.Change || !msg.change || isKnownTo(1, msg.change);
};

export class Broadcaster {
  /** This process's sockets by room. */
  private readonly local = new Map<string, Set<WebSocket>>();
  private readonly conns = new Map<WebSocket, Conn>();
  private readonly subscribed = new Map<string, Promise<void>>();
  // Pending session-end timers — set when a room empties, cleared if someone (re)joins.
  private readonly pendingEnd = new Map<string, ReturnType<typeof setTimeout>>();
  private readonly rooms: Rooms;
  private readonly onSessionEnd: BroadcasterOptions["onSessionEnd"];
  private readonly sessionEndMs: number;
  private readonly sweeper: ReturnType<typeof setInterval>;
  private closing = false;
  private readonly tell: Report;

  constructor(opts: BroadcasterOptions = {}) {
    this.rooms = opts.rooms ?? new MemoryRooms();
    this.onSessionEnd = opts.onSessionEnd;
    this.tell = opts.report ?? logged;
    this.sessionEndMs = opts.sessionEndMs ?? 8000;
    // Reconnecting makes every client fetch what it missed.
    this.rooms.onInterrupted = (room) => this.disconnect(room === undefined ? this.conns.keys() : (this.local.get(room) ?? []), "resynchronising");
    this.sweeper = setInterval(() => void this.sweep(), opts.sweepMs ?? 30_000);
    this.sweeper.unref();
  }

  /** Once this resolves the socket receives everything sent to the room, or everything but
   *  comments. */
  async join(namespace: string, docId: string, ws: WebSocket, comments = true): Promise<void> {
    const key = roomKey(namespace, docId);
    // The editing session is still alive.
    clearTimeout(this.pendingEnd.get(key));
    this.pendingEnd.delete(key);

    const conn: Conn = { id: randomUUID(), room: key, comments, joined: Promise.resolve() };
    this.conns.set(ws, conn);
    this.local.set(key, (this.local.get(key) ?? new Set()).add(ws));
    ws.on("close", () => void this.left(ws, conn));
    let ready = this.subscribed.get(key);
    if (!ready) this.subscribed.set(key, (ready = this.rooms.subscribe(key, (m) => this.deliver(key, m))));
    conn.joined = Promise.all([ready, this.rooms.enter(key, conn.id)]).then(() => undefined);
    await conn.joined;
  }

  /** Whether comments are for this socket has changed. */
  setComments(ws: WebSocket, comments: boolean): void {
    const c = this.conns.get(ws);
    if (c) c.comments = comments;
  }

  private async left(ws: WebSocket, conn: Conn): Promise<void> {
    const key = conn.room;
    this.conns.delete(ws);
    const here = this.local.get(key);
    here?.delete(ws);
    const last = here?.size === 0;
    if (last) {
      this.local.delete(key);
      this.subscribed.delete(key);
    }
    // Tell the room this collaborator left so their caret disappears.
    if (conn.siteId) this.toRoom(key, { type: WS_MSG.Leave, siteId: conn.siteId }, conn.id);
    if (last) this.rooms.unsubscribe(key);
    if (this.closing) return; // close() took care of the rest
    // Also if joining failed: it may have failed halfway.
    const gone = conn.joined.catch(() => undefined).then(() => this.rooms.leave(key, conn.id)).catch(this.report);
    // The last editor here just left → the session may be over.
    if (last) this.scheduleSessionEnd(key, gone, conn.user);
    await gone;
  }

  /** The last connection's user is the best-effort "last editor"; the dispatcher falls
   *  back to the most recent author if it's absent. */
  private scheduleSessionEnd(key: string, gone: Promise<void>, lastEditor: UserInfo | undefined): void {
    clearTimeout(this.pendingEnd.get(key));
    this.pendingEnd.set(
      key,
      setTimeout(() => {
        this.pendingEnd.delete(key);
        void gone
          .then(() => this.rooms.claimEnd(key, this.sessionEndMs))
          .then((ended) => ended && this.ended(key, lastEditor))
          .catch(this.report);
      }, this.sessionEndMs),
    );
  }

  private ended(key: string, lastEditor?: UserInfo): void {
    const [namespace, docId] = parseKey(key);
    this.onSessionEnd?.(docId, { namespace, ...(lastEditor ? { lastEditor } : {}) });
  }

  private async sweep(): Promise<void> {
    try {
      for (const key of await this.rooms.sweep(this.sessionEndMs)) this.ended(key);
    } catch (e) {
      this.report(e);
    }
  }

  /** A client identified itself: send it the current roster, announce it. */
  async hello(ws: WebSocket, siteId: string, user?: UserInfo, protocol: number = PROTOCOL_VERSION): Promise<void> {
    const c = this.conns.get(ws);
    if (!c) return;
    c.protocol = protocol;
    if (c.misses && protocol === 1) return this.disconnect([ws], "resynchronising");
    c.siteId = siteId;
    c.user = user;
    c.held = [];
    // Without a roster one sees the others as they move.
    const others = await this.rooms.members(c.room).catch((e: unknown) => (this.report(e), new Map<string, Member>()));
    others.delete(c.id);
    const held = c.held;
    c.held = undefined;
    for (const m of [JSON.stringify({ type: WS_MSG.Roster, entries: [...others.values()] }), ...held]) if (ws.readyState === ws.OPEN) ws.send(m);
    await this.announce(ws, c);
  }

  /** A client's caret moved: relay to the rest of the room. */
  async presence(ws: WebSocket, selection: unknown): Promise<void> {
    const c = this.conns.get(ws);
    if (!c?.siteId) return;
    c.selection = selection;
    await this.announce(ws, c);
  }

  private async announce(ws: WebSocket, c: Conn): Promise<void> {
    const member = { siteId: c.siteId!, user: c.user, selection: c.selection ?? null };
    // Recorded first, so that whoever joins in between finds it in the roster.
    await this.rooms.describe(c.room, c.id, member).catch(this.report);
    if (!this.conns.has(ws)) return; // left meanwhile, and the room knows
    this.toRoom(c.room, { type: WS_MSG.Presence, ...member }, c.id);
  }

  /** How many people, or tabs, have the document open, on any process. */
  async connections(namespace: string, docId: string): Promise<number> {
    return (await this.rooms.members(roomKey(namespace, docId))).size;
  }

  /** Accepted change → everyone in the room (incl. sender, who treats it as ack). */
  publish(namespace: string, docId: string, change: Change): void {
    this.toRoom(roomKey(namespace, docId), { type: WS_MSG.Change, change });
  }

  /** A review op (suggestion/comment) → the rest of the room. Excludes the
   *  sender, who already applied it locally (apply is idempotent regardless). */
  publishReview(namespace: string, docId: string, env: ReviewOpEnvelope, sender?: WebSocket): void {
    this.toRoom(roomKey(namespace, docId), { type: WS_MSG.Review, review: env }, sender && this.conns.get(sender)?.id);
  }

  /** The document is gone: whoever still has it open, on any process, must not stay in
   *  a room that a new document with the same id would share. */
  evict(namespace: string, docId: string, code: number): void {
    this.rooms.send(roomKey(namespace, docId), `${EVICT}\n${code}`);
  }

  /** Disconnect everyone because this process is going away. Sessions that end by it are
   *  left to the other processes, if there are any. `drained` resolves when there is
   *  nothing left to tell those. */
  async close(drained: () => Promise<void> = async () => undefined): Promise<void> {
    this.closing = true;
    clearInterval(this.sweeper);
    for (const timer of this.pendingEnd.values()) clearTimeout(timer);
    this.pendingEnd.clear();
    const leaving = [...this.conns.values()].map((c) => c.joined.catch(() => undefined).then(() => this.rooms.leave(c.room, c.id)).catch(this.report));
    this.disconnect(this.conns.keys(), "server restarting");
    await Promise.all([...leaving, drained()]);
    await this.rooms.close();
  }

  /** 1012: service restart. */
  private disconnect(sockets: Iterable<WebSocket>, reason: string): void {
    for (const ws of sockets) ws.close(1012, reason);
  }

  /** Work that was still under way when the server closed is expected to fail. */
  private readonly report = (e: unknown): void => {
    if (!this.closing) this.tell("rooms", e);
  };

  private toRoom(key: string, msg: unknown, except = ""): void {
    this.rooms.send(key, `${except}\n${JSON.stringify(msg)}`);
  }

  private deliver(key: string, message: string): void {
    const cut = message.indexOf("\n");
    const [what, payload] = [message.slice(0, cut), message.slice(cut + 1)];
    // Decided here rather than by the sender, which can be a server of an earlier version.
    let aboutComments: boolean | undefined;
    let known: boolean | undefined;
    for (const ws of this.local.get(key) ?? []) {
      if (what === EVICT) ws.close(Number(payload), "document deleted");
      else {
        const c = this.conns.get(ws);
        if (c?.id === what || ws.readyState !== ws.OPEN) continue;
        if (c?.comments === false && (aboutComments ??= isAboutComments(payload))) continue;
        // An older editor that couldn't carry it out fetches a version of it that it can.
        if (c && (c.protocol ?? 1) === 1 && !(known ??= isKnownToAll(payload))) {
          if (c.protocol === 1) {
            this.disconnect([ws], "resynchronising");
            continue;
          }
          c.misses = true;
        }
        if (c?.held) c.held.push(payload);
        else ws.send(payload);
      }
    }
  }
}
