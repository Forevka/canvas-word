// Live change broadcast + presence. Holds the in-memory room state and the
// debounced "session ended" signal; transport-agnostic (works with any ws socket).
import type { WebSocket } from "ws";
import { WS_MSG, type Change, type ReviewOpEnvelope, type UserInfo } from "@cw/shared";

interface Conn {
  room: string;
  siteId?: string;
  user?: UserInfo | undefined;
  selection?: unknown;
}

export interface SessionEnd {
  namespace: string;
  /** Best effort: whoever's connection closed last. */
  lastEditor?: UserInfo;
}

/** A room belongs to a document in its namespace, as storage sees it. */
const roomKey = (namespace: string, docId: string): string => JSON.stringify([namespace, docId]);

export class Broadcaster {
  // Keyed by roomKey, like pendingEnd.
  private readonly rooms = new Map<string, Set<WebSocket>>();
  private readonly meta = new Map<WebSocket, Conn>();
  // Pending session-end timers, keyed by doc — set when a room empties, cleared
  // if someone (re)joins before the debounce elapses.
  private readonly pendingEnd = new Map<string, ReturnType<typeof setTimeout>>();

  constructor(
    private readonly onSessionEnd?: (docId: string, ctx: SessionEnd) => void,
    private readonly debounceMs: number = Number(process.env.SESSION_END_DEBOUNCE_MS ?? 8000),
  ) {}

  join(namespace: string, docId: string, ws: WebSocket): void {
    const key = roomKey(namespace, docId);
    // A (re)join means the editing session is still alive — cancel any pending
    // session-end webhook for this document.
    const pending = this.pendingEnd.get(key);
    if (pending) {
      clearTimeout(pending);
      this.pendingEnd.delete(key);
    }
    let room = this.rooms.get(key);
    if (!room) this.rooms.set(key, (room = new Set()));
    room.add(ws);
    this.meta.set(ws, { room: key });
    ws.on("close", () => {
      room!.delete(ws);
      const m = this.meta.get(ws);
      this.meta.delete(ws);
      // Tell the room this collaborator left so their caret disappears.
      if (m?.siteId) this.toRoom(key, { type: WS_MSG.Leave, siteId: m.siteId }, ws);
      // The last editor just left → arm the debounced session-end signal.
      if (room!.size === 0) this.scheduleSessionEnd(key, docId, { namespace, ...(m?.user ? { lastEditor: m.user } : {}) });
    });
  }

  /** Arm (or re-arm) the debounced session-end for a now-empty room. The last
   *  connection's user is the best-effort "last editor"; the dispatcher falls
   *  back to the most recent author if it's absent. */
  private scheduleSessionEnd(key: string, docId: string, end: SessionEnd): void {
    if (!this.onSessionEnd) return;
    const existing = this.pendingEnd.get(key);
    if (existing) clearTimeout(existing);
    const timer = setTimeout(() => {
      this.pendingEnd.delete(key);
      this.onSessionEnd!(docId, end);
    }, this.debounceMs);
    this.pendingEnd.set(key, timer);
  }

  /** A client identified itself: send it the current roster, announce it. */
  hello(ws: WebSocket, siteId: string, user?: UserInfo): void {
    const m = this.meta.get(ws);
    if (!m) return;
    m.siteId = siteId;
    m.user = user;
    const entries = this.roster(m.room, ws);
    if (ws.readyState === ws.OPEN) ws.send(JSON.stringify({ type: WS_MSG.Roster, entries }));
    this.toRoom(m.room, { type: WS_MSG.Presence, siteId, user, selection: m.selection ?? null }, ws);
  }

  /** A client's caret moved: relay to the rest of the room. */
  presence(ws: WebSocket, selection: unknown): void {
    const m = this.meta.get(ws);
    if (!m?.siteId) return;
    m.selection = selection;
    this.toRoom(m.room, { type: WS_MSG.Presence, siteId: m.siteId, user: m.user, selection }, ws);
  }

  /** Accepted change → everyone in the room (incl. sender, who treats it as ack). */
  publish(namespace: string, docId: string, change: Change): void {
    this.toRoom(roomKey(namespace, docId), { type: WS_MSG.Change, change });
  }

  /** A review op (suggestion/comment) → the rest of the room. Excludes the
   *  sender, who already applied it locally (apply is idempotent regardless). */
  publishReview(namespace: string, docId: string, env: ReviewOpEnvelope, sender: WebSocket): void {
    this.toRoom(roomKey(namespace, docId), { type: WS_MSG.Review, review: env }, sender);
  }

  /** The document was deleted: whoever still has it open must not stay in a room that
   *  a new document with the same id would share. */
  evict(docId: string, code: number): void {
    for (const [key, room] of this.rooms) {
      if ((JSON.parse(key) as [string, string])[1] !== docId) continue;
      for (const ws of room) ws.close(code, "document deleted");
      this.rooms.delete(key);
    }
  }

  /** Disconnect everyone because the server is going away (1012: service restart). */
  closeAll(): void {
    for (const timer of this.pendingEnd.values()) clearTimeout(timer);
    for (const ws of this.meta.keys()) ws.close(1012, "server restarting");
  }

  private roster(
    key: string,
    exclude: WebSocket,
  ): Array<{ siteId: string; user?: UserInfo | undefined; selection: unknown }> {
    const room = this.rooms.get(key);
    const out: Array<{ siteId: string; user?: UserInfo | undefined; selection: unknown }> = [];
    if (!room) return out;
    for (const ws of room) {
      if (ws === exclude) continue;
      const m = this.meta.get(ws);
      if (m?.siteId) out.push({ siteId: m.siteId, user: m.user, selection: m.selection ?? null });
    }
    return out;
  }

  private toRoom(key: string, msg: unknown, exclude?: WebSocket): void {
    const room = this.rooms.get(key);
    if (!room) return;
    const s = JSON.stringify(msg);
    for (const ws of room) {
      if (ws === exclude) continue;
      if (ws.readyState === ws.OPEN) ws.send(s);
    }
  }
}
