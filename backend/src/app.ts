// Composition root: assemble the Fastify app from plugins + route modules and wire
// the runtime dependencies (store, rooms, webhooks) that the route layer consumes
// through AppContext. Everything a host may want to replace is an option here.
//
// The store assigns each change its canonical seq; that is the single source of order.
// Reconstructing a version is base snapshot + replay (shared).
import type { Server } from "node:http";
import type { Socket } from "node:net";
import { MIN_PROTOCOL_VERSION, PROTOCOL_VERSION } from "@cw/shared";
import cors, { type FastifyCorsOptions } from "@fastify/cors";
import websocket from "@fastify/websocket";
import Fastify, { type FastifyInstance } from "fastify";
import { AdminAuth, adminFromEnv, type AdminCredentials } from "./admin/auth";
import { Access, type Authorize, type Restrict } from "./auth/access";
import { authorizerFromEnv } from "./auth/docToken";
import { Cursors } from "./auth/cursor";
import { ExportLinks } from "./auth/exportLink";
import { BODY_LIMIT, CLOSE_GRACE_MS, CLOSE_LIMIT_MS, WS_MAX_PAYLOAD } from "./config";
import type { AppContext } from "./context";
import { emitter, type ServerEventListener } from "./events";
import { corsOptions } from "./plugins/cors";
import { registerErrorHandlers } from "./plugins/errorHandler";
import { reporter } from "./report";
import { registerOpenapi } from "./plugins/openapi";
import { registerRawBody } from "./plugins/rawBody";
import { Broadcaster } from "./realtime/Broadcaster";
import { Documents } from "./realtime/documents";
import type { Rooms } from "./realtime/Rooms";
import { registerAdminRoutes } from "./routes/admin.routes";
import { registerDocsRoutes } from "./routes/docs.routes";
import { registerMediaRoutes } from "./routes/media.routes";
import { registerMetaRoutes } from "./routes/meta.routes";
import { registerRenderRoutes } from "./routes/render.routes";
import { registerUploadRoutes } from "./routes/upload.routes";
import { registerWsRoutes } from "./routes/ws.routes";
import type { ChangeStore } from "./store/ChangeStore";
import { WebhookDispatcher, type MayDeliver } from "./webhooks/dispatcher";

export interface AppOptions {
  /** Decides who may open which document. Defaults to what AUTH_MODE says; null
   *  makes an open server. */
  authorize?: Authorize | null;
  /** Limits what valid credentials may do, API keys included: suspended customers, rate
   *  limits, read-only periods. */
  restrict?: Restrict;
  /** Asked before every call of a webhook, first tries and later ones: whether this namespace
   *  may have it. `restrict` only sees requests. What it says no to is not sent later. */
  mayDeliver?: MayDeliver;
  /** Credentials of the admin panel. Defaults to ADMIN_USERNAME and so on; false turns
   *  the admin routes off. */
  admin?: AdminCredentials | false;
  /** Signs the download links in webhooks, and what lets somebody without the right to the
   *  history catch up. The same on every instance. Defaults to EXPORT_LINK_SECRET, else a key
   *  derived from the admin token secret. Give every instance the same one. */
  linkSecret?: string;
  /** Where clients and webhook receivers reach this server. Default PUBLIC_BASE_URL. */
  publicUrl?: string;
  /** How instances find each other. Default: this is the only one. Closed with the app. */
  rooms?: Rooms;
  /** How long after the last person left a session counts as over. */
  sessionEndMs?: number;
  /** How long somebody has to leave suggestions alone before webhooks are told of theirs, if
   *  the session doesn't end first. Default two minutes, or SUGGESTION_QUIET_MS. */
  suggestionQuietMs?: number;
  /** How often the credential of an open socket is checked again, by `authorize` and
   *  `restrict`, so that revoking it reaches whoever is connected. Default a minute, or
   *  AUTH_RECHECK_MS; 0 for never, if your tokens work only once. */
  recheckMs?: number;
  /** The oldest version of the protocol an editor may speak (docs/PROTOCOL.md). Tabs with an
   *  older one are told to reload. Default 1, or MIN_PROTOCOL: all of them. */
  minProtocol?: number;
  /** Told what happens: metering, audit, analytics. */
  onEvent?: ServerEventListener;
  /** Told what went wrong on the server's side, for error tracking. It is logged as well.
   *  `where` is one of a few constant phrases, such as "could not store an edit". */
  onError?: (error: unknown, where: string) => void;
  /** Reaches webhooks and font files. `publicFetch` refuses private addresses, for a
   *  server on which strangers choose those URLs. */
  fetch?: typeof fetch;
  /** Allowed origins. Defaults to CORS_ORIGIN. */
  cors?: FastifyCorsOptions["origin"];
  /** Whether to serve /swagger. Default true. */
  docs?: boolean;
  /** Fastify's `trustProxy`: which proxies may say where a request came from. */
  trustProxy?: boolean | string | number;
  /** Add hooks, plugins and routes of your own. Runs before this server's routes are
   *  registered, so hooks added here apply to them too. */
  configure?: (app: FastifyInstance, ctx: AppContext) => void | Promise<void>;
}

export interface CreatedApp extends AppContext {
  app: FastifyInstance;
  server: Server;
}

export async function createApp(store: ChangeStore, opts: AppOptions = {}): Promise<CreatedApp> {
  const { env } = process;
  const creds = opts.admin ?? adminFromEnv(env);
  const linkSecret = opts.linkSecret ?? (env.EXPORT_LINK_SECRET || undefined) ?? (creds ? creds.tokenSecret : undefined);
  if (!linkSecret) throw new Error("without an admin, linkSecret (or EXPORT_LINK_SECRET) must be given");
  const publicUrl = (opts.publicUrl ?? env.PUBLIC_BASE_URL ?? `http://localhost:${env.BACKEND_PORT ?? 8787}`).replace(/\/+$/, "");
  const links = new ExportLinks(linkSecret, publicUrl, env.EXPORT_LINK_TTL_MS ? Number(env.EXPORT_LINK_TTL_MS) : undefined);
  const admin = creds ? new AdminAuth(creds) : null;
  const access = new Access(store, opts.authorize !== undefined ? opts.authorize : authorizerFromEnv(env), admin, links, opts.restrict);

  const minProtocol = opts.minProtocol ?? Number(env.MIN_PROTOCOL || MIN_PROTOCOL_VERSION);
  if (!Number.isInteger(minProtocol) || minProtocol < MIN_PROTOCOL_VERSION || minProtocol > PROTOCOL_VERSION) {
    throw new Error(`minProtocol (or MIN_PROTOCOL) must be a whole number from ${MIN_PROTOCOL_VERSION} to ${PROTOCOL_VERSION}`);
  }

  const report = reporter(opts.onError);
  const fetcher = opts.fetch ?? fetch;
  const dispatcher = new WebhookDispatcher(store, links, fetcher, {
    report,
    ...(opts.mayDeliver ? { mayDeliver: opts.mayDeliver } : {}),
    suggestionQuietMs: opts.suggestionQuietMs ?? Number(env.SUGGESTION_QUIET_MS ?? 120_000),
  });
  const bcast = new Broadcaster({
    report,
    ...(opts.rooms ? { rooms: opts.rooms } : {}),
    sessionEndMs: opts.sessionEndMs ?? Number(env.SESSION_END_DEBOUNCE_MS ?? 8000),
    onSessionEnd: (docId, end) => void dispatcher.onSessionEnded(docId, end),
  });
  const documents = new Documents(store, bcast, dispatcher, report);
  const ctx: AppContext = { store, access, cursors: new Cursors(linkSecret), bcast, documents, dispatcher, emit: emitter(opts.onEvent, report), report, fetch: fetcher, recheckMs: opts.recheckMs ?? Number(env.AUTH_RECHECK_MS ?? 60_000), minProtocol };

  const app = Fastify({
    bodyLimit: BODY_LIMIT,
    routerOptions: { ignoreTrailingSlash: true },
    ...(opts.trustProxy !== undefined ? { trustProxy: opts.trustProxy } : {}),
  });

  // Infrastructure: CORS + WebSocket support, body handling, error envelopes.
  await app.register(cors, { ...corsOptions, ...(opts.cors !== undefined ? { origin: opts.cors } : {}) });
  await app.register(websocket, { options: { maxPayload: WS_MAX_PAYLOAD } });
  registerRawBody(app);
  registerErrorHandlers(app, report);

  // OpenAPI generation + Swagger UI — must precede the routes so their schemas
  // are captured into the spec.
  await registerOpenapi(app, { serverUrl: publicUrl, ui: opts.docs ?? true });
  await opts.configure?.(app, ctx);

  // Presentation: one module per endpoint group.
  registerMetaRoutes(app);
  if (admin) registerAdminRoutes(app, admin, ctx);
  registerUploadRoutes(app, ctx);
  registerRenderRoutes(app, ctx);
  registerDocsRoutes(app, ctx);
  registerMediaRoutes(app, ctx);
  registerWsRoutes(app, ctx);

  // Finish what was accepted before the process goes away. Clients reconnect, and
  // resend whatever was not confirmed.
  app.addHook("preClose", async () => {
    // What is still being stored has to reach the other processes too.
    await bcast.close(() => documents.idle());
    await dispatcher.close();
    // Browsers open connections ahead and may never use them, which Node doesn't count as idle,
    // and a sleeping tab doesn't answer. Closing would wait for both.
    setTimeout(() => {
      closing = true;
      for (const c of connections) if (!busy.has(c)) c.destroy();
    }, CLOSE_GRACE_MS).unref();
    setTimeout(() => connections.forEach((c) => c.destroy()), CLOSE_LIMIT_MS).unref();
  });
  const connections = new Set<Socket>();
  /** Those with a request that is being answered. WebSockets don't count. */
  const busy = new Set<Socket>();
  let closing = false;
  app.server.on("connection", (c) => {
    connections.add(c);
    c.once("close", () => connections.delete(c));
  });
  app.server.on("request", ({ socket: c }, res) => {
    busy.add(c);
    res.once("close", () => {
      busy.delete(c);
      if (closing) c.destroySoon();
    });
  });

  await app.ready();
  return { ...ctx, app, server: app.server };
}
