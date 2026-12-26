// Admin API (dashboard) — token-guarded except the login route.
import { randomBytes } from "node:crypto";
import { ALL_WEBHOOK_EVENTS, WEBHOOK_EVENT } from "@cw/shared";
import type { FastifyInstance, FastifyReply, FastifyRequest, FastifySchema } from "fastify";
import type { AdminAuth } from "../admin/auth";
import { allows } from "../auth/access";
import { newApiToken } from "../auth/apiToken";
import type { AppContext } from "../context";
import type { ChangeStore } from "../store/ChangeStore";
import { SESSION_ENDED_EVENT } from "../webhooks/dispatcher";

const randomSecret = (): string => randomBytes(24).toString("hex");

const idParam = { type: "object", properties: { id: { type: "string" } }, required: ["id"] } as const;
const okId = { type: "object", properties: { id: { type: "string" } }, additionalProperties: true } as const;
const eventNames = {
  type: "array",
  items: { type: "string", enum: [...Object.values(WEBHOOK_EVENT), ALL_WEBHOOK_EVENTS] },
  description: `"${ALL_WEBHOOK_EVENTS}" is every event, those of later versions included`,
} as const;
const listOf = (key: string) =>
  ({ type: "object", properties: { [key]: { type: "array", items: { type: "object", additionalProperties: true } } }, additionalProperties: true }) as const;

export function registerAdminRoutes(app: FastifyInstance, admin: AdminAuth, { store: rootStore, access, dispatcher }: AppContext): void {
  const requireAdmin = async (req: FastifyRequest, reply: FastifyReply): Promise<void> => {
    // An API key opens documents, but not the dashboard. The host's restriction counts here too.
    const p = access.isAdmin(req) ? await access.resolveBackend(req) : null;
    if (!p) return void (await reply.code(401).send({ error: "unauthorized" }));
    if (p.docId !== "*" || !allows(p, req.method === "GET" ? "read" : "write")) return void (await reply.code(403).send({ error: "not allowed" }));
    req.principal = p;
  };
  /** Shared bits for every guarded route: the tag, BearerAuth, and a 401 merged into
   *  whatever response codes the route declares. */
  const guarded = (extra: FastifySchema): { preHandler: typeof requireAdmin; schema: FastifySchema } => {
    const { response, ...rest } = extra;
    return {
      preHandler: requireAdmin,
      schema: {
        tags: ["admin"],
        security: [{ BearerAuth: [] }],
        ...rest,
        response: { 401: { $ref: "Error#" }, ...(response as Record<string, unknown>) },
      },
    };
  };

  // The dashboard works on one namespace at a time (X-CW-Namespace, else default).
  const scope = (req: FastifyRequest): ChangeStore => rootStore.scoped(req.principal.namespace);

  app.post(
    "/admin/login",
    {
      schema: {
        tags: ["admin"],
        summary: "Exchange username + password for a bearer token",
        body: { type: "object", properties: { username: { type: "string" }, password: { type: "string" } } },
        response: {
          200: { type: "object", properties: { token: { type: "string" }, expiresAt: { type: "integer" } }, additionalProperties: true },
          401: { $ref: "Error#" },
        },
      },
    },
    async (req, reply) => {
      const { username, password } = (req.body ?? {}) as { username?: string; password?: string };
      if (!username || !password || !admin.checkCredentials(username, password)) {
        return reply.code(401).send({ error: "invalid credentials" });
      }
      return admin.issueToken(username);
    },
  );

  app.get("/admin/config", guarded({ summary: "How this server is set up", response: { 200: { type: "object", additionalProperties: true } } }), async () => ({
    authMode: access.isOpen ? "open" : "token",
  }));

  app.get("/admin/docs", guarded({ summary: "List all documents", response: { 200: listOf("documents") } }), async (req) => ({
    documents: await scope(req).listDocuments(),
  }));

  // GET /admin/docs/:id/activity — per-document edit history with author names.
  app.get(
    "/admin/docs/:id/activity",
    guarded({ summary: "Per-document edit history", params: idParam, response: { 200: { type: "object", additionalProperties: true }, 404: { $ref: "Error#" } } }),
    async (req, reply) => {
      const { id } = req.params as { id: string };
      const activity = await scope(req).getActivity(id);
      if (!activity) return reply.code(404).send({ error: "document not found" });
      return activity;
    },
  );

  app.get("/admin/users", guarded({ summary: "List known users", response: { 200: listOf("users") } }), async (req) => ({
    users: await scope(req).listUsers(),
  }));

  app.get("/admin/webhooks", guarded({ summary: "List webhooks", response: { 200: listOf("webhooks") } }), async (req) => ({
    webhooks: await scope(req).listWebhooks(),
  }));
  app.post(
    "/admin/webhooks",
    guarded({
      summary: "Register a webhook",
      body: {
        type: "object",
        properties: { url: { type: "string" }, secret: { type: "string" }, events: { ...eventNames, description: `default: ${SESSION_ENDED_EVENT}. ${eventNames.description}` } },
      },
      response: { 201: { type: "object", additionalProperties: true }, 400: { $ref: "Error#" } },
    }),
    async (req, reply) => {
      const b = (req.body ?? {}) as { url?: string; secret?: string; events?: string[] };
      if (!b.url) return reply.code(400).send({ error: "url required" });
      const secret = b.secret && b.secret.length > 0 ? b.secret : randomSecret();
      const events = b.events && b.events.length > 0 ? b.events : [SESSION_ENDED_EVENT];
      return reply.code(201).send(await scope(req).createWebhook({ url: b.url, secret, events }));
    },
  );
  app.delete("/admin/webhooks/:id", guarded({ summary: "Delete a webhook", params: idParam, response: { 200: okId } }), async (req) => {
    const { id } = req.params as { id: string };
    await scope(req).deleteWebhook(id);
    return { id };
  });
  app.patch(
    "/admin/webhooks/:id",
    guarded({
      summary: "Enable/disable a webhook, or choose its events",
      params: idParam,
      body: { type: "object", properties: { active: { type: "boolean" }, events: { ...eventNames, minItems: 1 } } },
      response: { 200: okId, 400: { $ref: "Error#" } },
    }),
    async (req) => {
      const { id } = req.params as { id: string };
      const b = (req.body ?? {}) as { active?: boolean; events?: string[] };
      if (typeof b.active === "boolean") await scope(req).setWebhookActive(id, b.active);
      if (b.events) await scope(req).setWebhookEvents(id, b.events);
      return { id };
    },
  );
  app.get(
    "/admin/webhooks/:id/deliveries",
    guarded({ summary: "Recent delivery attempts for a webhook", params: idParam, response: { 200: listOf("deliveries") } }),
    async (req) => {
      const { id } = req.params as { id: string };
      return { deliveries: await scope(req).listDeliveries(id) };
    },
  );
  app.post(
    "/admin/webhooks/:id/test",
    guarded({ summary: "Send a test event", params: idParam, response: { 200: { type: "object", additionalProperties: true }, 404: { $ref: "Error#" } } }),
    async (req, reply) =>
      (await dispatcher.sendTest(req.principal.namespace, (req.params as { id: string }).id)) ?? reply.code(404).send({ error: "webhook not found" }),
  );
  app.post(
    "/admin/deliveries/:id/resend",
    guarded({ summary: "Send a delivery again", params: idParam, response: { 200: { type: "object", additionalProperties: true }, 404: { $ref: "Error#" } } }),
    async (req, reply) =>
      (await dispatcher.resend(req.principal.namespace, (req.params as { id: string }).id)) ??
      reply.code(404).send({ error: "no such delivery, or what it sent is no longer kept" }),
  );

  // Integration tokens (API keys) for 3rd-party /upload.
  app.get("/admin/tokens", guarded({ summary: "List integration API tokens", response: { 200: listOf("tokens") } }), async (req) => ({
    tokens: await scope(req).listApiTokens(),
  }));
  app.post(
    "/admin/tokens",
    guarded({
      summary: "Mint an integration API token (plaintext returned once)",
      body: { type: "object", properties: { name: { type: "string" } } },
      response: { 201: { type: "object", additionalProperties: true } },
    }),
    async (req, reply) => {
      const b = (req.body ?? {}) as { name?: string };
      const name = b.name?.trim() || "integration";
      const { token, tokenHash, prefix } = newApiToken();
      const rec = await scope(req).createApiToken({ name, tokenHash, prefix });
      // The plaintext token is returned ONCE here and never stored.
      return reply.code(201).send({ ...rec, token });
    },
  );
  app.delete("/admin/tokens/:id", guarded({ summary: "Revoke an integration API token", params: idParam, response: { 200: okId } }), async (req) => {
    const { id } = req.params as { id: string };
    await scope(req).revokeApiToken(id);
    return { id };
  });
}
