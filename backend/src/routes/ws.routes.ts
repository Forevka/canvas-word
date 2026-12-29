// WebSocket /ws?doc=<id> — live change broadcast + presence. The socket-level
// fan-out lives in the Broadcaster; this authenticates the connection, decodes
// inbound messages and dispatches them to the store / broadcaster / webhooks.
//
// The credential travels in the first `hello` message, never in the URL (URLs end
// up in logs). Until it is accepted the socket is outside the room and receives
// nothing. An open server admits the socket as soon as it connects.
import { randomUUID } from "node:crypto";
import type { FastifyInstance, FastifyRequest } from "fastify";
import type { WebSocket } from "ws";
import { PROTOCOL_VERSION, WS_CLOSE, WS_MSG, type Change, type ReviewOpEnvelope, type UserInfo } from "@cw/shared";
import { allows, lacks, type Credential, type Principal, type Role } from "../auth/access";
import { WS_HEARTBEAT_MS, WS_MAX_PAYLOAD } from "../config";
import type { AppContext } from "../context";
import { RefusedError } from "../store/refused";

interface Inbound {
  type?: string;
  protocol?: number;
  token?: string;
  change?: Change;
  review?: ReviewOpEnvelope;
  siteId?: string;
  user?: UserInfo;
  selection?: unknown;
}

const UUID = /^[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i;
/** How long a connection may stay unauthenticated. */
const HELLO_TIMEOUT_MS = 10_000;
/** How many tabs are remembered that sent more than a message may have. */
const REMEMBERED = 1_000;

export function registerWsRoutes(app: FastifyInstance, { store: rootStore, access, bcast, documents, emit, report, recheckMs, minProtocol }: AppContext): void {
  /** Tabs with an editor from before 0.14 that would send the same again for ever. */
  const tooLarge = new Set<string>();
  app.get("/ws", { websocket: true, schema: { hide: true } }, (socket: WebSocket, req: FastifyRequest) => {
    const docId = (req.query as { doc?: string }).doc;
    if (!docId) return socket.close(1008, "missing ?doc");
    if (!UUID.test(docId)) return socket.close(WS_CLOSE.NotFound, "document not found");

    let me: Principal | null = null;
    /** What it was let in with. */
    let held: string | null = null;
    const sessionId = randomUUID();
    let changes = 0;
    let olderSite: string | undefined;
    let tellRole: (role: Role) => void = () => undefined;
    let timer: ReturnType<typeof setTimeout> | undefined;
    const reply = (msg: object): void => {
      if (socket.readyState === socket.OPEN) socket.send(JSON.stringify(msg));
    };
    const closeIn = (ms: number, reason: string): void => {
      clearTimeout(timer);
      timer = setTimeout(() => socket.close(WS_CLOSE.Unauthorized, reason), Math.min(ms, 2 ** 31 - 1)); // setTimeout's ceiling
    };

    /** Take on `p`'s rights: enter the room, or refresh them once inside. */
    const admit = async (p: Principal | null): Promise<void> => {
      if (!p) return socket.close(WS_CLOSE.Unauthorized, "missing or invalid token");
      const covers = p.docId === "*" || p.docId === docId;
      const sameCaller = !me || (me.user?.id === p.user?.id && me.namespace === p.namespace);
      if (!covers || !sameCaller) return socket.close(WS_CLOSE.Forbidden, "not allowed");
      if (!me) {
        if (!(await rootStore.scoped(p.namespace).hasDocument(docId))) {
          return socket.close(WS_CLOSE.NotFound, "document not found");
        }
        if (socket.readyState !== socket.OPEN) return;
        await bcast.join(p.namespace, docId, socket, p.comments);
        // Deleted while we were joining: too late to be told by the room.
        if (!(await rootStore.scoped(p.namespace).hasDocument(docId))) return socket.close(WS_CLOSE.NotFound, "document not found");
        if (socket.readyState !== socket.OPEN) return;
        const openedAt = Date.now();
        const about = { namespace: p.namespace, docId, sessionId, ...(p.user ? { userId: p.user.id } : {}) };
        emit({ type: "session.opened", ...about, role: p.role });
        tellRole = (role) => emit({ type: "session.role", ...about, role });
        socket.on("close", () => {
          const durationMs = Date.now() - openedAt;
          // An edit that is still being stored counts too.
          void queue.then(() => emit({ type: "session.closed", ...about, durationMs, changes }));
        });
      }
      const was = (me as Principal | null)?.role;
      me = p;
      bcast.setComments(socket, p.comments !== false); // before they are told
      if (was !== undefined && was !== p.role) {
        tellRole(p.role);
        await remember(p, p.user);
      }
      clearTimeout(timer);
      if (p.expiresAt !== undefined) closeIn(p.expiresAt - Date.now(), "token expired");
      const head = await rootStore.scoped(p.namespace).getHead(docId);
      reply({ type: WS_MSG.Ready, protocol: PROTOCOL_VERSION, role: p.role, head, maxMessage: WS_MAX_PAYLOAD, seen: true, ...lacks(p), ...(p.expiresAt !== undefined ? { expiresAt: p.expiresAt, expiresIn: Math.max(0, p.expiresAt - Date.now()) } : {}) });
    };
    /** The names behind the ids in the history. Whoever can only read or comment doesn't get
     *  into it, and with public links there can be any number of them. */
    const remember = async (p: Principal, user: UserInfo | undefined): Promise<void> => {
      if (user && allows(p, "write")) await rootStore.scoped(p.namespace).upsertUser(user);
    };
    const credential = (token: string | null): Credential => ({ token, docId, headers: req.headers, method: req.method, url: req.url, route: "/ws" });
    /** Whether what let it in still does. A revoked key would otherwise keep working for as
     *  long as somebody stays connected. */
    const recheck = async (): Promise<void> => {
      if (!me || socket.readyState !== socket.OPEN) return;
      const token = held;
      let p: Principal | null;
      try {
        p = await access.resolve({ ...credential(token), recheck: true });
      } catch (e) {
        // Not a verdict: they stay until there is one.
        if (((e as { statusCode?: number }).statusCode ?? 500) >= 500) report("authorize failed", e);
        return;
      }
      const now = me as Principal | null;
      if (token !== held || !now) return; // renewed meanwhile
      if (!p) return socket.close(WS_CLOSE.Unauthorized, "no longer valid");
      if (p.role !== now.role || p.history !== now.history || p.comments !== now.comments || p.docId !== now.docId || p.namespace !== now.namespace) await admit(p);
    };
    const authenticate = async (token: string | undefined): Promise<void> => {
      let p: Principal | null;
      try {
        p = await access.resolve(credential(token ?? null));
      } catch (e) {
        // Not a verdict on the token: a limit was reached, or the check itself failed.
        if (((e as { statusCode?: number }).statusCode ?? 500) >= 500) report("authorize failed", e);
        return socket.close(1013, "try again later");
      }
      try {
        await admit(p);
        held = token ?? null;
      } catch (e) {
        // Without an answer the client would wait forever; closed, it tries again.
        report("could not let a client in", e);
        socket.close(1013, "try again later");
      }
    };

    const handle = async (msg: Inbound): Promise<void> => {
      // Editors from before there was a version say nothing, and are version 1.
      if (msg.type === WS_MSG.Hello && (msg.protocol ?? 1) < minProtocol) {
        // Shown to the user, in the middle of a sentence.
        return socket.close(WS_CLOSE.UpgradeRequired, "this tab has an old version of the editor, and reloading the page gets the new one");
      }
      if (msg.type === WS_MSG.Hello && msg.siteId && !me) await authenticate(msg.token);
      else if (msg.type === WS_MSG.Auth) return authenticate(msg.token);
      const p = me as Principal | null; // assigned inside admit(), which TS can't see
      if (!p) return socket.close(WS_CLOSE.Unauthorized, "say hello first");

      if (msg.type === WS_MSG.Submit && msg.change) {
        // Everyone in the room gets the stored change, the sender as its confirmation.
        const { change, repeated } = await documents.submit(docId, p, msg.change);
        if (repeated) reply({ type: WS_MSG.Change, change });
        else changes++;
      } else if (msg.type === WS_MSG.Review && msg.review) {
        await documents.review(docId, p, msg.review, socket);
        if (msg.review.id) reply({ type: WS_MSG.ReviewAck, reviewId: msg.review.id });
      } else if (msg.type === WS_MSG.Hello && msg.siteId) {
        const user = p.open ? msg.user : p.user;
        await remember(p, user);
        // Not awaited: seeing each other must never hold up storing edits.
        void bcast.hello(socket, msg.siteId, user, msg.protocol ?? 1);
      } else if (msg.type === WS_MSG.Presence) {
        void bcast.presence(socket, msg.selection ?? null);
      }
    };

    // One message at a time, in arrival order: an edit sent right behind the hello
    // waits for the token check, and edits reach the store in the order sent.
    let queue: Promise<void> = access.isOpen ? authenticate(undefined) : Promise.resolve();
    if (!access.isOpen) closeIn(HELLO_TIMEOUT_MS, "no hello");
    const enqueue = (work: () => Promise<void>, about: { changeId?: string; reviewId?: string } = {}): void => {
      queue = queue.then(work).catch((e: unknown) => {
        const code = (e as { statusCode?: number }).statusCode ?? 500;
        if (code >= 500 || (e instanceof RefusedError && e.cause)) report(about.changeId ? "could not store an edit" : about.reviewId ? "could not store a comment" : "could not handle a message", e);
        // The cause of an internal failure is ours to know, not the client's.
        const message = code < 500 && e instanceof Error ? e.message : "internal error";
        reply({ type: WS_MSG.Error, code, message, ...about });
      });
    };
    enqueue(() => Promise.resolve());

    socket.on("message", (data) => {
      let msg: Inbound;
      try {
        msg = JSON.parse(String(data)) as Inbound;
      } catch {
        return;
      }
      if (!msg || typeof msg !== "object") return;
      // At once: what is too large comes right behind it, and ends the connection.
      if (msg.type === WS_MSG.Hello && (msg.protocol ?? 1) === 1 && typeof msg.siteId === "string") {
        if (tooLarge.delete(msg.siteId)) {
          return socket.close(WS_CLOSE.UpgradeRequired, "your last change is too large to be saved, and this tab has an old version of the editor");
        }
        olderSite = msg.siteId;
      }
      enqueue(async () => {
        if (socket.readyState === socket.OPEN) await handle(msg);
      }, {
        ...(msg.type === WS_MSG.Submit && msg.change?.id ? { changeId: msg.change.id } : {}),
        ...(msg.type === WS_MSG.Review && msg.review?.id ? { reviewId: msg.review.id } : {}),
      });
    });

    // Newer editors know the limit from `ready`, and send what is larger another way.
    socket.on("error", (e: Error & { code?: string }) => {
      if (e.code !== "WS_ERR_UNSUPPORTED_MESSAGE_LENGTH" || !olderSite) return;
      tooLarge.add(olderSite);
      if (tooLarge.size > REMEMBERED) tooLarge.delete(tooLarge.values().next().value!);
    });

    // A connection can die without a word (a laptop lid, a dropped NAT entry). Its
    // caret would linger and its room would never count as empty.
    let alive = true;
    socket.on("pong", () => (alive = true));
    const heartbeat = setInterval(() => {
      if (!alive) return socket.terminate();
      alive = false;
      socket.ping();
    }, WS_HEARTBEAT_MS);
    const rechecks = recheckMs > 0 && !access.isOpen ? setInterval(() => enqueue(recheck), recheckMs) : undefined;
    socket.on("close", () => {
      clearTimeout(timer);
      clearInterval(heartbeat);
      clearInterval(rechecks);
    });
  });
}
