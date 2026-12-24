// Document CRUD + change log + review overlay + server-side export.
import { randomUUID } from "node:crypto";
import type { FastifyInstance, FastifyReply, FastifyRequest } from "fastify";
import {
  DOCX_MIME,
  PDF_MIME,
  serializeDocument,
  type Change,
  type ReviewOpEnvelope,
  type SerializedDocument,
  type UserInfo,
} from "@cw/shared";
import type { ResolvedFontsConfig } from "@forevka/wordcanvas/export";
import type { AppContext } from "../context";
import { loadDocument, loadWithReview } from "../store/history";
import { exportDoc } from "../export/serverExport";
import { normalizeFontsConfig } from "../export/fontsConfig";
import { sanitizeFilename } from "../http/headers";
import { allows } from "../auth/access";
import { authoriseReviewOp, mediaIdsIn } from "../auth/authorship";

// Reusable schema fragments.
const docIdParam = { type: "object", properties: { id: { type: "string", format: "uuid" } }, required: ["id"] } as const;
const UUID = /^[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i;
const freeObject = { type: "object", additionalProperties: true } as const;

export function registerDocsRoutes(app: FastifyInstance, { store: rootStore, documents, access }: AppContext): void {
  // POST /docs — create a document from a base snapshot. Body is either a bare
  // SerializedDocument, or { snapshot, createdBy?, user? } for attribution.
  app.post(
    "/docs",
    {
      schema: {
        tags: ["docs"],
        summary: "Create a document from a base snapshot",
        description:
          "Mints a new document id (server-side UUID) and stores the snapshot as version 0. Body is " +
          "either a bare SerializedDocument, or { snapshot, docId?, createdBy?, user?, fontsConfig? }. docId " +
          "lets the caller choose the id (409 if taken); a document token must grant write on it. The " +
          "fontsConfig (custom families with face URLs + sizing) is saved so server-side export embeds them.",
        body: { type: "object", additionalProperties: true },
        response: {
          400: { $ref: "Error#" },
          401: { $ref: "Error#" },
          403: { $ref: "Error#" },
          409: { $ref: "Error#" },
          201: {
            type: "object",
            properties: { docId: { type: "string", format: "uuid" }, version: { type: "integer" } },
            additionalProperties: true,
          },
        },
      },
    },
    async (req, reply) => {
      const body = req.body as
        | SerializedDocument
        | { snapshot: SerializedDocument; docId?: string; createdBy?: string; user?: UserInfo; fontsConfig?: ResolvedFontsConfig };
      const wrapped = !!body && typeof body === "object" && "snapshot" in body;
      const snapshot = (wrapped ? body.snapshot : body) as SerializedDocument;
      const docId = wrapped ? body.docId : undefined;
      if (docId !== undefined && !UUID.test(docId)) return reply.code(400).send({ error: "docId must be a UUID" });
      const p = await access.resolveRequest(req, docId ?? null);
      if (!p) return reply.code(401).send({ error: "missing or invalid credentials" });
      if ((p.docId !== "*" && p.docId !== docId) || !allows(p, "write")) return reply.code(403).send({ error: "not allowed" });
      const store = rootStore.scoped(p.namespace);
      const user = p.user ?? (wrapped ? body.user : undefined);
      const createdBy = p.user?.id ?? (wrapped ? body.createdBy : undefined);
      const fontsConfig = normalizeFontsConfig(wrapped ? body.fontsConfig : undefined);
      if (user) await store.upsertUser(user);
      const created = await store.createDocument(snapshot, {
        ...(docId ? { docId } : {}),
        ...(createdBy ? { createdBy } : {}),
        ...(fontsConfig ? { fontsConfig } : {}),
      });
      if (p.open) await store.linkMedia(created.docId, mediaIdsIn(snapshot));
      return reply.code(201).send(created);
    },
  );

  // GET /docs/:id — newest snapshot + head version.
  app.get(
    "/docs/:id",
    {
      onRequest: access.guard("read"),
      schema: {
        tags: ["docs"],
        summary: "Newest snapshot + head version",
        params: docIdParam,
        response: {
          200: {
            type: "object",
            properties: {
              docId: { type: "string" },
              version: { type: "integer", description: "version the snapshot represents" },
              head: { type: "integer", description: "latest version (accepted change count)" },
              snapshot: { $ref: "SerializedDocument#" },
            },
            additionalProperties: true,
          },
          404: { $ref: "Error#" },
        },
      },
    },
    async (req, reply) => {
      const { id } = req.params as { id: string };
      const store = rootStore.scoped(req.principal.namespace);
      const snap = await store.getSnapshot(id);
      if (!snap) return reply.code(404).send({ error: "document not found" });
      const head = await store.getHead(id);
      return { docId: id, version: snap.version, head, snapshot: snap.snapshot };
    },
  );

  // GET /docs/:id/changes?since=N
  app.get(
    "/docs/:id/changes",
    {
      onRequest: access.guard("read"),
      schema: {
        tags: ["docs"],
        summary: "Changes since a sequence number (ordered)",
        params: docIdParam,
        querystring: {
          type: "object",
          properties: { since: { type: "integer", default: 0, description: "return changes with seq >= since" } },
        },
        response: {
          200: {
            type: "object",
            properties: {
              docId: { type: "string" },
              since: { type: "integer" },
              changes: { type: "array", items: { $ref: "Change#" } },
            },
            additionalProperties: true,
          },
        },
      },
    },
    async (req) => {
      const { id } = req.params as { id: string };
      const store = rootStore.scoped(req.principal.namespace);
      const since = Number((req.query as { since?: string }).since ?? 0);
      const changes = await store.getChanges(id, since);
      return { docId: id, since, changes };
    },
  );

  // POST /docs/:id/changes — append a change (OT-rebased onto head), broadcast it.
  app.post(
    "/docs/:id/changes",
    {
      onRequest: access.guard("write"),
      schema: {
        tags: ["docs"],
        summary: "Append a change (OT-rebased onto head), returns the accepted change",
        description:
          "If the change's baseVersion is behind head, the server transforms its ops against the changes " +
          "committed since, assigns the canonical seq, and persists + broadcasts it. Idempotent on change.id.",
        params: docIdParam,
        body: { $ref: "Change#" },
        response: { 200: { $ref: "Change#" } },
      },
    },
    async (req) => {
      const { id } = req.params as { id: string };
      return (await documents.submit(id, req.principal, req.body as Change)).change;
    },
  );

  // GET /docs/:id/document — reconstruct the latest version (convenience).
  app.get(
    "/docs/:id/document",
    {
      onRequest: access.guard("read"),
      schema: {
        tags: ["docs"],
        summary: "Reconstruct the latest document (snapshot + replayed log)",
        params: docIdParam,
        response: {
          200: {
            type: "object",
            properties: {
              docId: { type: "string" },
              version: { type: "integer" },
              doc: { $ref: "Document#" },
              role: { type: "string", enum: ["read", "comment", "write"], description: "what the caller may do" },
            },
            additionalProperties: true,
          },
          404: { $ref: "Error#" },
        },
      },
    },
    async (req, reply) => {
      const { id } = req.params as { id: string };
      const store = rootStore.scoped(req.principal.namespace);
      const now = await loadDocument(store, id);
      if (!now) return reply.code(404).send({ error: "document not found" });
      return { docId: id, version: now.version, doc: now.doc, role: req.principal.role };
    },
  );

  // GET /docs/:id/review — the review overlay (track changes + comments),
  // rehydrated to HEAD: the op log folded with anchors fast-forwarded through
  // the change log, so a joiner sees every suggestion/comment correctly placed.
  app.get(
    "/docs/:id/review",
    {
      onRequest: access.guard("read"),
      schema: {
        tags: ["docs"],
        summary: "Review overlay (track changes + comments) rehydrated to HEAD",
        params: docIdParam,
        response: {
          200: {
            type: "object",
            properties: { docId: { type: "string" }, version: { type: "integer" }, layer: freeObject },
            additionalProperties: true,
          },
          404: { $ref: "Error#" },
        },
      },
    },
    async (req, reply) => {
      const { id } = req.params as { id: string };
      const store = rootStore.scoped(req.principal.namespace);
      const now = await loadWithReview(store, id);
      if (!now) return reply.code(404).send({ error: "document not found" });
      return { docId: id, version: now.version, layer: now.review };
    },
  );

  // POST /docs/:id/review/ops — append a review op (REST fallback for offline
  // clients; the live path is the WebSocket "review" message).
  app.post(
    "/docs/:id/review/ops",
    {
      onRequest: access.guard("comment"),
      schema: {
        tags: ["docs"],
        summary: "Append a review op (suggestion/comment) — REST fallback",
        params: docIdParam,
        body: { type: "object", additionalProperties: true, description: "a ReviewOpEnvelope (see @cw/shared)" },
        response: { 200: { type: "object", properties: { ok: { type: "boolean" } }, additionalProperties: true } },
      },
    },
    async (req) => {
      const { id } = req.params as { id: string };
      const store = rootStore.scoped(req.principal.namespace);
      await store.appendReviewOp(id, await authoriseReviewOp(store, id, req.principal, req.body as ReviewOpEnvelope));
      return { ok: true };
    },
  );

  // GET /docs/:id/activity — edit history with author names (attribution).
  app.get(
    "/docs/:id/activity",
    {
      onRequest: access.guard("read"),
      schema: {
        tags: ["docs"],
        summary: "Edit history with author names (attribution)",
        params: docIdParam,
        response: {
          200: {
            type: "object",
            properties: {
              docId: { type: "string" },
              createdBy: { type: ["string", "null"] },
              creatorFirstName: { type: "string" },
              creatorLastName: { type: "string" },
              createdAt: { type: "integer" },
              entries: { type: "array", items: freeObject },
            },
            additionalProperties: true,
          },
          404: { $ref: "Error#" },
        },
      },
    },
    async (req, reply) => {
      const { id } = req.params as { id: string };
      const store = rootStore.scoped(req.principal.namespace);
      const activity = await store.getActivity(id);
      if (!activity) return reply.code(404).send({ error: "document not found" });
      return activity;
    },
  );

  // ---- versions ----------------------------------------------------------------
  // Any past version can be read or restored by number; naming one just makes it
  // easy to find.
  const versionList = { type: "array", items: freeObject } as const;
  app.get(
    "/docs/:id/versions",
    {
      onRequest: access.guard("read"),
      schema: {
        tags: ["docs"],
        summary: "Named versions, newest first",
        params: docIdParam,
        response: { 200: { type: "object", properties: { versions: versionList }, additionalProperties: true } },
      },
    },
    async (req) => {
      const { id } = req.params as { id: string };
      return { versions: await rootStore.scoped(req.principal.namespace).listVersions(id) };
    },
  );
  app.post(
    "/docs/:id/versions",
    {
      onRequest: access.guard("write"),
      schema: {
        tags: ["docs"],
        summary: "Name the document as it is now",
        params: docIdParam,
        body: { type: "object", properties: { name: { type: "string", minLength: 1, maxLength: 200 } }, required: ["name"] },
        response: { 201: freeObject },
      },
    },
    async (req, reply) => {
      const { id } = req.params as { id: string };
      const store = rootStore.scoped(req.principal.namespace);
      const user = req.principal.user;
      if (user) await store.upsertUser(user);
      return reply.code(201).send(
        await store.createVersion(id, {
          version: (await store.getHead(id))!,
          name: (req.body as { name: string }).name,
          ...(user ? { createdBy: user.id } : {}),
        }),
      );
    },
  );
  const versionParam = {
    type: "object",
    properties: { id: docIdParam.properties.id, version: { type: "integer", minimum: 0 } },
    required: ["id", "version"],
  } as const;
  app.get(
    "/docs/:id/versions/:version/document",
    {
      onRequest: access.guard("read"),
      schema: {
        tags: ["docs"],
        summary: "The document as it was at a version",
        params: versionParam,
        response: { 200: freeObject, 404: { $ref: "Error#" } },
      },
    },
    async (req, reply) => {
      const { id, version } = req.params as { id: string; version: number };
      const then = await loadDocument(rootStore.scoped(req.principal.namespace), id, version);
      if (!then) return reply.code(404).send({ error: "no such version" });
      return { docId: id, version, doc: then.doc };
    },
  );
  app.post(
    "/docs/:id/versions/:version/restore",
    {
      onRequest: access.guard("write"),
      schema: {
        tags: ["docs"],
        summary: "Make the document what it was at a version",
        description: "Adds a new change on top; nothing is removed from the history, so a restore can itself be undone.",
        params: versionParam,
        response: { 200: freeObject, 404: { $ref: "Error#" } },
      },
    },
    async (req, reply) => {
      const { id, version } = req.params as { id: string; version: number };
      const store = rootStore.scoped(req.principal.namespace);
      const then = await loadDocument(store, id, version);
      if (!then) return reply.code(404).send({ error: "no such version" });
      const { change } = await documents.submit(id, req.principal, {
        id: randomUUID(),
        docId: id,
        baseVersion: (await store.getHead(id))!,
        siteId: "server",
        origin: "command",
        ts: Date.now(),
        ops: [{ type: "setDocument", doc: serializeDocument(then.doc).doc }],
      });
      return { docId: id, restored: version, version: change.seq! + 1 };
    },
  );

  // GET /docs/:id/export.docx | /docs/:id/export.pdf — server-side download.
  // These are the URLs the session-ended webhook hands to integrations. The 200
  // is a binary stream (documented via `produces`), so no response schema is set
  // — that would make fast-json-stringify mangle the bytes.
  const exportSchema = (format: "docx" | "pdf") =>
    ({
      tags: ["docs"],
      summary: `Export the document as ${format.toUpperCase()}`,
      params: docIdParam,
      querystring: {
        type: "object",
        properties: { tracked: { type: "string", enum: ["accept", "reject"], description: "fold suggestions (default reject)" } },
      },
      produces: [format === "pdf" ? PDF_MIME : DOCX_MIME],
      response: { 200: { type: "string", format: "binary" }, 404: { $ref: "Error#" } },
    }) as const;
  const exportHandler = (format: "docx" | "pdf") => async (req: FastifyRequest, reply: FastifyReply) => {
    const { id } = req.params as { id: string };
    const store = rootStore.scoped(req.principal.namespace);
    // ?tracked=accept folds suggestions as accepted; default rejects (baseline).
    const bakeMode = (req.query as { tracked?: string }).tracked === "accept" ? "accept" : "reject";
    const exported = await exportDoc(id, format, store, bakeMode);
    if (!exported) return reply.code(404).send({ error: "document not found" });
    const filename = `${sanitizeFilename(exported.title ?? id)}.${format}`;
    const mime = format === "pdf" ? PDF_MIME : DOCX_MIME;
    return reply
      .code(200)
      .header("content-disposition", `attachment; filename="${filename}"`)
      .type(mime)
      .send(Buffer.from(exported.bytes));
  };
  app.get("/docs/:id/export.docx", { onRequest: access.guard("read", { signedLink: true }), schema: exportSchema("docx") }, exportHandler("docx"));
  app.get("/docs/:id/export.pdf", { onRequest: access.guard("read", { signedLink: true }), schema: exportSchema("pdf") }, exportHandler("pdf"));
}
