// Document CRUD + change log + review overlay + server-side export.
import { randomUUID } from "node:crypto";
import type { FastifyInstance, FastifyReply, FastifyRequest } from "fastify";
import {
  blankDocument,
  DOCX_MIME,
  forOlderEditors,
  isKnownTo,
  OCTET_STREAM_MIME,
  PDF_MIME,
  serializeDocument,
  soundDocument,
  withoutLeftovers,
  WS_CLOSE,
  type Change,
  type ReviewOpEnvelope,
  type SerializedDocument,
  type UserInfo,
} from "@cw/shared";
import type { ResolvedFontsConfig } from "@forevka/wordcanvas/export";
import type { AppContext } from "../context";
import { readSittings } from "../store/activity";
import { copyDocument, type CopyOptions } from "../store/copyDocument";
import { loadDocument, loadWithReview } from "../store/history";
import { cut, DocumentTexts } from "../export/plainText";
import { PagePictures, TryLater } from "../export/pagePictures";
import { exportDoc } from "../export/serverExport";
import { normalizeFontsConfig } from "../export/fontsConfig";
import { attachment, cleanTitle, fileIn, headerStr, safeParseUser, sanitizeFilename } from "../http/headers";
import { replaceWithDocx } from "../import/serverImport";
import { FileRefusedError } from "../isolate/pool";
import { VersionError } from "../store/refused";
import { allows, lacks, NO_HISTORY, type Principal } from "../auth/access";
import { mediaIdsIn } from "../auth/authorship";

// Reusable schema fragments.
const docIdParam = { type: "object", properties: { id: { type: "string", format: "uuid" } }, required: ["id"] } as const;
const UUID = /^[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i;
const freeObject = { type: "object", additionalProperties: true } as const;

export function registerDocsRoutes(app: FastifyInstance, { store: rootStore, documents, access, cursors, bcast, emit, report, fetch: fetcher }: AppContext): void {
  /** Whether they may create a document under this id, or under one of the server's choice. */
  const mayCreate = (p: Principal, docId: string | undefined): boolean => (p.docId === "*" || p.docId === docId) && allows(p, "write");

  // POST /docs — create a document from a base snapshot. Body is either a bare
  // SerializedDocument, or { snapshot, createdBy?, user? } for attribution.
  app.post(
    "/docs",
    {
      schema: {
        tags: ["docs"],
        summary: "Create a document, empty or from a snapshot",
        description:
          "Mints a new document id (server-side UUID) and stores the snapshot as version 0. Body is " +
          "either a bare SerializedDocument, or { snapshot?, page?, docId?, title?, createdBy?, user?, fontsConfig? }. docId " +
          "lets the caller choose the id (409 if taken); a document token must grant write on it. Without a snapshot the document is one empty " +
          "page, \"letter\" (default) or \"a4\". The " +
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
        | { snapshot?: SerializedDocument; page?: string; docId?: string; title?: string; createdBy?: string; user?: UserInfo; fontsConfig?: ResolvedFontsConfig };
      if (!body || typeof body !== "object") return reply.code(400).send({ error: "send a JSON object" });
      const wrapped = !("doc" in body);
      const snapshot = wrapped ? (body.snapshot ?? serializeDocument(blankDocument(body.page === "a4" ? "a4" : "letter"))) : body;
      const docId = wrapped ? body.docId : undefined;
      if (docId !== undefined && !UUID.test(docId)) return reply.code(400).send({ error: "docId must be a UUID" });
      const title = wrapped && typeof body.title === "string" ? cleanTitle(body.title) : "";
      const p = await access.resolveRequest(req, docId ?? null);
      if (!p) return reply.code(401).send({ error: "missing or invalid credentials" });
      if (!mayCreate(p, docId)) return reply.code(403).send({ error: "not allowed" });
      if (!Array.isArray(snapshot.doc?.blocks) || !snapshot.doc.section) return reply.code(400).send({ error: "the snapshot holds no document" });
      const store = rootStore.scoped(p.namespace);
      const user = p.user ?? (wrapped ? body.user : undefined);
      const createdBy = p.user?.id ?? (wrapped ? body.createdBy : undefined);
      const fontsConfig = normalizeFontsConfig(wrapped ? body.fontsConfig : undefined);
      if (user) await store.upsertUser(user);
      const created = await store.createDocument({ ...snapshot, doc: soundDocument(snapshot.doc) }, {
        ...(docId ? { docId } : {}),
        ...(title ? { title } : {}),
        ...(createdBy ? { createdBy } : {}),
        ...(p.open ? { media: mediaIdsIn(snapshot) } : {}),
        ...(fontsConfig ? { fontsConfig } : {}),
      });
      emit({ type: "document.created", namespace: p.namespace, docId: created.docId, ...(createdBy ? { userId: createdBy } : {}) });
      const about = await store.getBrief(created.docId);
      return reply.code(201).send({ ...created, ...(about ? { cursor: cursors.sign(p.namespace, created.docId, about.created, created.version) } : {}) });
    },
  );

  // DELETE /docs/:id and POST /docs/:id/restore — for the host's backend only: what a
  // user may do to the content says nothing about whether the document should exist.
  const changed = { type: "object", properties: { docId: { type: "string" } }, additionalProperties: true } as const;
  const backendSecurity = [{ ApiKeyAuth: [] }, { BearerAuth: [] }];
  app.delete(
    "/docs/:id",
    {
      onRequest: access.backendOnly,
      schema: {
        tags: ["docs"],
        summary: "Move a document to the trash, or delete it for good",
        description:
          "In the trash it can't be opened, and it is deleted for good after TRASH_RETENTION_DAYS. `permanent=true` " +
          "deletes it and its history at once. Whoever has it open is disconnected. Needs an API key or an admin token.",
        security: backendSecurity,
        params: docIdParam,
        querystring: { type: "object", properties: { permanent: { type: "boolean", default: false } } },
        response: { 200: changed, 401: { $ref: "Error#" }, 404: { $ref: "Error#" } },
      },
    },
    async (req, reply) => {
      const { id: docId } = req.params as { id: string };
      const { permanent } = req.query as { permanent: boolean };
      const { namespace } = req.principal;
      const store = rootStore.scoped(namespace);
      if (!(permanent ? await store.deleteDocument(docId) : await store.setTrashed(docId, true))) {
        return reply.code(404).send({ error: "document not found" });
      }
      bcast.evict(namespace, docId, WS_CLOSE.NotFound);
      emit({ type: permanent ? "document.deleted" : "document.trashed", namespace, docId });
      return { docId };
    },
  );
  app.post(
    "/docs/:id/restore",
    {
      onRequest: access.backendOnly,
      schema: {
        tags: ["docs"],
        summary: "Take a document out of the trash",
        security: backendSecurity,
        params: docIdParam,
        response: { 200: changed, 401: { $ref: "Error#" }, 404: { $ref: "Error#" } },
      },
    },
    async (req, reply) => {
      const { id: docId } = req.params as { id: string };
      const { namespace } = req.principal;
      if (!(await rootStore.scoped(namespace).setTrashed(docId, false))) return reply.code(404).send({ error: "not in the trash" });
      emit({ type: "document.restored", namespace, docId });
      return { docId };
    },
  );

  // GET /docs/:id/info and POST /docs/info — what the host's admin wants to see at a glance.
  const info = {
    type: "object",
    properties: {
      docId: { type: "string", format: "uuid" },
      title: { type: ["string", "null"] },
      createdBy: { type: ["string", "null"] },
      createdAt: { type: "integer", description: "epoch ms" },
      trashedAt: { type: ["integer", "null"], description: "when it was moved to the trash, if it is there" },
      version: { type: "integer", description: "the newest version: how many changes there have been" },
      namedVersions: { type: "integer" },
      bytes: {
        type: "object",
        description: "as stored; an image that several documents use counts for each of them",
        properties: { snapshots: { type: "integer" }, changes: { type: "integer" }, images: { type: "integer" } },
      },
      lastChange: {
        type: ["object", "null"],
        properties: {
          at: { type: "integer", description: "epoch ms, by the author's clock" },
          by: { type: ["object", "null"], properties: { id: { type: "string" }, firstName: { type: "string" }, lastName: { type: "string" } } },
        },
      },
      connections: { type: ["integer", "null"], description: "how many have it open, on all server instances; null if that can't be found out now" },
    },
  } as const;
  const infoOf = async ({ namespace, history }: Principal, ids: string[]) =>
    Promise.all(
      (await rootStore.scoped(namespace).getDocumentInfo(ids)).map(async ({ lastChange, namedVersions, ...d }) => ({
        ...d,
        ...(history === false ? {} : { lastChange, namedVersions }),
        connections: await bcast.connections(namespace, d.docId).catch((e: unknown) => (report("could not count connections", e), null)),
      })),
    );
  app.get(
    "/docs/:id/info",
    {
      onRequest: access.backendMay("read"),
      schema: {
        tags: ["docs"],
        summary: "Size, versions, last change and open connections",
        description: "Also for a document in the trash. Without `lastChange` and `namedVersions` for whom `restrict` gives `history: false`. Needs an API key or an admin token.",
        security: backendSecurity,
        params: docIdParam,
        response: { 200: info, 401: { $ref: "Error#" }, 404: { $ref: "Error#" } },
      },
    },
    async (req, reply) => {
      const [found] = await infoOf(req.principal, [(req.params as { id: string }).id]);
      return found ?? reply.code(404).send({ error: "document not found" });
    },
  );
  app.post(
    "/docs/info",
    {
      onRequest: access.backendMay("read"),
      schema: {
        tags: ["docs"],
        summary: "The same for up to 200 documents",
        description: "In the order asked for. Documents that don't exist are left out. Needs an API key or an admin token.",
        security: backendSecurity,
        body: {
          type: "object",
          properties: { ids: { type: "array", maxItems: 200, items: { type: "string", format: "uuid" } } },
          required: ["ids"],
        },
        response: {
          200: { type: "object", properties: { documents: { type: "array", items: info } } },
          400: { $ref: "Error#" },
          401: { $ref: "Error#" },
        },
      },
    },
    async (req) => {
      const ids = [...new Set((req.body as { ids: string[] }).ids.map((id) => id.toLowerCase()))];
      return { documents: await infoOf(req.principal, ids) };
    },
  );

  // POST /docs/:id/copy — a duplicate, or a document from a template.
  app.post(
    "/docs/:id/copy",
    {
      onRequest: access.guard("read"),
      schema: {
        tags: ["docs"],
        summary: "Make a new document from this one",
        description:
          "Text, styles, settings, headers, fonts and images; no history. The images stay when the original is deleted. " +
          "Needs an API key, or a token that may read this document and create the new one: a token for \"*\" with write.",
        params: docIdParam,
        body: {
          type: ["object", "null"],
          additionalProperties: false,
          properties: {
            docId: { type: "string", format: "uuid", description: "id of the new document; 409 if taken" },
            title: { type: "string", description: "default: the title of the original" },
            version: { type: "integer", minimum: 0, description: "copy it as it was at this version; default: as it is now" },
            tracked: { type: "string", enum: ["accept", "reject", "keep"], default: "keep", description: "what becomes of suggestions" },
            comments: { type: "boolean", default: false, description: "take the comments along" },
            createdBy: { type: "string", description: "with an API key: the user it is for" },
            user: {
              type: "object",
              additionalProperties: false,
              properties: { id: { type: "string" }, firstName: { type: "string" }, lastName: { type: "string" } },
              description: "with an API key, for names in the history",
            },
          },
        },
        response: {
          201: { type: "object", properties: { docId: { type: "string", format: "uuid" }, version: { type: "integer" } } },
          400: { $ref: "Error#" }, 401: { $ref: "Error#" }, 403: { $ref: "Error#" }, 404: { $ref: "Error#" }, 409: { $ref: "Error#" }, 422: { $ref: "Error#" }, 503: { $ref: "Error#" },
        },
      },
    },
    async (req, reply) => {
      const { id } = req.params as { id: string };
      const { docId, title, version, tracked, comments, createdBy, user } = (req.body ?? {}) as CopyOptions & { user?: UserInfo };
      const p = req.principal;
      if (version !== undefined && p.history === false) return reply.code(403).send({ error: NO_HISTORY });
      if (comments && p.comments === false) return reply.code(403).send({ error: "the comments on this document are not open to you" });
      if (!mayCreate(p, docId)) {
        // Your own `authorize` may answer differently for the new document.
        const q = docId ? await access.resolveRequest(req, docId) : null;
        if (!q || q.namespace !== p.namespace || !mayCreate(q, docId)) return reply.code(403).send({ error: "not allowed to create a document" });
      }
      const store = rootStore.scoped(p.namespace);
      const who = p.user ?? user;
      const creator = p.user?.id ?? createdBy ?? user?.id;
      if (who) await store.upsertUser(who);
      const name = cleanTitle(title ?? "");
      const copy = await copyDocument(store, id, {
        ...(docId !== undefined ? { docId } : {}),
        ...(version !== undefined ? { version } : {}),
        ...(tracked !== undefined ? { tracked } : {}),
        ...(comments !== undefined ? { comments } : {}),
        allSources: p.history !== false,
        ...(name ? { title: name } : {}),
        ...(creator ? { createdBy: creator } : {}),
      });
      if (!copy) return reply.code(404).send({ error: "no such version" });
      emit({ type: "document.created", namespace: p.namespace, docId: copy.docId, ...(creator ? { userId: creator } : {}) });
      return reply.code(201).send(copy);
    },
  );

  // GET /docs/:id — newest snapshot + head version. The snapshot can be older than head.
  app.get(
    "/docs/:id",
    {
      onRequest: access.guard("read", { past: true }),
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
          properties: {
            since: { type: "integer", default: 0, description: "return changes with seq >= since" },
            cursor: { type: "string", description: "from /document, for a token with `history: false`: only changes since that version are returned" },
            protocol: { type: "integer", default: 1, description: "the version of the protocol that the caller speaks. In 1, operations that came later are left out, and if there were any, the last change ends with the whole document" },
          },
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
          403: { $ref: "Error#" },
        },
      },
    },
    async (req, reply) => {
      const { id } = req.params as { id: string };
      const { namespace, history } = req.principal;
      const store = rootStore.scoped(namespace);
      const { since, cursor, protocol } = req.query as { since: number; cursor?: string; protocol: number };
      if (history === false) {
        const about = await store.getBrief(id);
        const from = about && cursors.verify(namespace, id, about.created, cursor);
        if (from === null || since < from) return reply.code(403).send({ error: NO_HISTORY });
      }
      const changes = await store.getChanges(id, since);
      if (changes.every((c) => isKnownTo(protocol, c))) return { docId: id, since, changes };
      const now = await loadWithReview(store, id, since + changes.length);
      if (!now) throw new Error("the changes are not those of the document");
      const doc = history === false ? withoutLeftovers(now.doc, now.review.suggestions) : now.doc;
      return { docId: id, since, changes: forOlderEditors(changes, serializeDocument(doc).doc) };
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
              history: { type: "boolean", description: "false if the caller may not see earlier versions; otherwise absent" },
              comments: { type: "boolean", description: "false if the caller may not see comments; otherwise absent" },
              cursor: { type: "string", description: "goes with /changes, to catch up from this version without a right to the history" },
            },
            additionalProperties: true,
          },
          404: { $ref: "Error#" },
        },
      },
    },
    async (req, reply) => {
      const { id } = req.params as { id: string };
      const p = req.principal;
      const store = rootStore.scoped(p.namespace);
      const about = await store.getBrief(id);
      let now;
      if (p.history === false) {
        const all = await loadWithReview(store, id);
        now = all && { version: all.version, doc: withoutLeftovers(all.doc, all.review.suggestions) };
      } else now = await loadDocument(store, id);
      if (!now || !about) return reply.code(404).send({ error: "document not found" });
      // For everybody: the right to the history can end while the document is open.
      return { docId: id, version: now.version, doc: now.doc, role: p.role, ...lacks(p), cursor: cursors.sign(p.namespace, id, about.created, now.version) };
    },
  );

  // GET /docs/:id/text — for the host's search index.
  const texts = new DocumentTexts(report);
  app.get(
    "/docs/:id/text",
    {
      onRequest: access.guard("read"),
      schema: {
        tags: ["docs"],
        summary: "The text of the latest version, without formatting",
        description:
          "A line for each paragraph and each row of a table, with tabs between cells; footnotes and endnotes at the end. " +
          "Without hidden text, headers and footers. 422 means that this version has none to give, such as one that takes " +
          "too long to work out: ask again when the document has changed. 503 means try again in a minute.",
        params: docIdParam,
        querystring: {
          type: "object",
          properties: {
            tracked: { type: "string", enum: ["accept", "reject"], default: "accept", description: "accept: with what suggestions insert and without what they delete. reject: the original" },
            max: { type: "integer", minimum: 0, description: "return at most so many characters; the words are counted all the same" },
          },
        },
        response: {
          200: {
            type: "object",
            properties: {
              docId: { type: "string" },
              version: { type: "integer" },
              text: { type: "string" },
              words: { type: "integer", description: "in the whole document" },
              truncated: { type: "boolean", description: "whether `max` cut something off" },
            },
          },
          401: { $ref: "Error#" }, 403: { $ref: "Error#" }, 404: { $ref: "Error#" }, 422: { $ref: "Error#" }, 503: { $ref: "Error#" },
        },
      },
    },
    async (req, reply) => {
      const { id } = req.params as { id: string };
      const { tracked, max = Infinity } = req.query as { tracked: "accept" | "reject"; max?: number };
      const { namespace } = req.principal;
      const now = await texts.get(rootStore.scoped(namespace), namespace, id, tracked);
      if (!now) return reply.code(404).send({ error: "document not found" });
      return { docId: id, version: now.version, text: cut(now.text, max), words: now.words, truncated: now.text.length > max };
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
        description: "Without comments for a token with `comments: false`.",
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
      return { docId: id, version: now.version, layer: req.principal.comments === false ? { ...now.review, threads: [] } : now.review };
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
      await documents.review(id, req.principal, req.body as ReviewOpEnvelope);
      return { ok: true };
    },
  );

  // GET /docs/:id/activity — edit history with author names (attribution).
  app.get(
    "/docs/:id/activity",
    {
      onRequest: access.guard("read", { past: true }),
      schema: {
        tags: ["docs"],
        summary: "Edit history with author names (attribution)",
        description:
          "Every edit, newest first. With `sittings`, what people did in one go instead: `sittings` in place of `entries`, each with the edits " +
          "it goes `from` and `to`, who, from when to when, and about how many characters were written and deleted. With `entries`, a page of the " +
          "single edits. `next` is the `before` of the page that follows, or null. Deletions that somebody only suggested change no text yet, and " +
          "are in none of these.",
        params: docIdParam,
        querystring: {
          type: "object",
          properties: {
            sittings: { type: "integer", minimum: 1, maximum: 100, description: "at most so many; fewer if they are very long" },
            entries: { type: "integer", minimum: 1, maximum: 1000, description: "at most so many edits" },
            before: { type: "integer", minimum: 0, description: "only what lies before this edit" },
            from: { type: "integer", minimum: 0, description: "with `entries`: only this edit and later ones" },
          },
        },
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
              sittings: { type: "array", items: freeObject },
              next: { type: ["integer", "null"] },
            },
            additionalProperties: true,
          },
          404: { $ref: "Error#" },
        },
      },
    },
    async (req, reply) => {
      const { id } = req.params as { id: string };
      const { sittings, entries, before, from } = req.query as { sittings?: number; entries?: number; before?: number; from?: number };
      const store = rootStore.scoped(req.principal.namespace);
      const activity = sittings !== undefined
        ? await readSittings(store, id, sittings, before)
        : await store.getActivity(id, entries === undefined ? undefined : { limit: entries, ...(before === undefined ? {} : { before }), ...(from === undefined ? {} : { from }) });
      if (!activity) return reply.code(404).send({ error: "document not found" });
      if (entries === undefined || !("entries" in activity)) return activity;
      const last = activity.entries.at(-1);
      return { ...activity, next: last && activity.entries.length === entries && last.seq > (from ?? 0) ? last.seq : null };
    },
  );

  // ---- versions ----------------------------------------------------------------
  // Any past version can be read or restored by number; naming one just makes it
  // easy to find.
  const versionList = { type: "array", items: freeObject } as const;
  app.get(
    "/docs/:id/versions",
    {
      onRequest: access.guard("read", { past: true }),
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
      onRequest: access.guard("write", { past: true }),
      schema: {
        tags: ["docs"],
        summary: "Name the document as it is now, or as it was at a version",
        params: docIdParam,
        body: {
          type: "object",
          properties: {
            name: { type: "string", minLength: 1, maxLength: 200 },
            version: { type: ["integer", "null"], minimum: 0, description: "the one that is meant (default, or null: the newest)" },
          },
          required: ["name"],
        },
        response: { 201: freeObject, 400: { $ref: "Error#" }, 404: { $ref: "Error#" } },
      },
    },
    async (req, reply) => {
      const { id } = req.params as { id: string };
      const name = cleanTitle((req.body as { name: string }).name);
      if (!name) return reply.code(400).send({ error: "name required" });
      const store = rootStore.scoped(req.principal.namespace);
      const head = (await store.getHead(id))!;
      const version = (req.body as { version?: number | null }).version ?? head;
      if (version > head) return reply.code(404).send({ error: "no such version" });
      const user = req.principal.user;
      if (user) await store.upsertUser(user);
      return reply.code(201).send(
        await store.createVersion(id, {
          version,
          name,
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
  const namedQuery = {
    type: "object",
    properties: { named: { type: "string", format: "uuid", description: "id of the named version that is meant: it tells what had been suggested when it was named" } },
  } as const;
  app.get(
    "/docs/:id/versions/:version/document",
    {
      onRequest: access.guard("read", { past: true }),
      schema: {
        tags: ["docs"],
        summary: "The document as it was at a version",
        description: "`suggestions` are the ones that were open then. Without them the text has both what they insert and what they delete.",
        params: versionParam,
        querystring: namedQuery,
        response: { 200: freeObject, 404: { $ref: "Error#" } },
      },
    },
    async (req, reply) => {
      const { id, version } = req.params as { id: string; version: number };
      const { named } = req.query as { named?: string };
      const store = rootStore.scoped(req.principal.namespace);
      const meant = named === undefined ? undefined : await store.getNamedVersion(id, named, version);
      const then = meant === null ? null : await loadWithReview(store, id, version, meant?.lastOp);
      if (!then) return reply.code(404).send({ error: "no such version" });
      return { docId: id, version, doc: then.doc, suggestions: then.review.suggestions };
    },
  );
  app.post(
    "/docs/:id/versions/:version/restore",
    {
      onRequest: access.guard("write", { past: true }),
      schema: {
        tags: ["docs"],
        summary: "Make the document what it was at a version",
        description:
          "Its suggestions are open again, and later ones go; comments stay. Adds a new change on top; nothing is removed from " +
          "the history, so a restore can itself be undone: `before` is the id of a named version of what there was.",
        params: versionParam,
        querystring: namedQuery,
        response: { 200: freeObject, 404: { $ref: "Error#" }, 503: { $ref: "Error#" } },
      },
    },
    async (req, reply) => {
      const { id, version } = req.params as { id: string; version: number };
      const restored = await documents.restore(id, req.principal, version, (req.query as { named?: string }).named);
      if (!restored) return reply.code(404).send({ error: "no such version" });
      return { docId: id, restored: version, ...restored };
    },
  );

  // POST /docs/:id/replace — a .docx as the next version of a document, also while people have it open.
  app.post(
    "/docs/:id/replace",
    {
      onRequest: access.guard("write", { past: true, backend: true }),
      schema: {
        tags: ["docs"],
        summary: "Put a .docx in the place of the document, as a new version",
        description:
          "Body = raw .docx bytes, as for /upload. Needs an API key or a dashboard admin: a user's token never allows it. For a document that is also kept as a Word file somewhere else and was changed there. " +
          "Paragraphs, tables and cells that are the same or a later form of what is there keep their ids, so carets, comments and what others " +
          "are typing stay where they are. Comments stay, and those that only the file has are added. Suggestions become those of the file. " +
          "Their authors are names that the file gives, not people anybody has verified. No webhooks are sent for comments and suggestions that come with a file; " +
          "the host is told `document.replaced`. " +
          "A paragraph that somebody types in meanwhile stays, also if the file doesn't have it any more. " +
          "What a .docx can't hold stays where the file wasn't changed. `before` is the id of a named version of what there was: restore it to take this back. " +
          "If the file says what the document says, `changed` is false, there is no `before`, and nothing is stored. " +
          "X-User (JSON) says whose change it is.",
        security: [{ ApiKeyAuth: [] }, { BearerAuth: [] }],
        params: docIdParam,
        querystring: {
          type: "object",
          properties: {
            tracked: { type: "string", enum: ["keep", "accept"], default: "keep", description: "What to do with the file's tracked changes and comments: keep them as suggestions and comments, or accept the changes and leave the comments out" },
            ifTag: { type: "string", description: "The x-document-tag of the export that the file was made from, or the `tag` of the last answer. Only if the document and its suggestions are still the same. Otherwise 409. New comments don't count" },
          },
        },
        consumes: [DOCX_MIME, OCTET_STREAM_MIME],
        response: {
          200: {
            type: "object",
            properties: {
              docId: { type: "string", format: "uuid" },
              version: { type: "integer", description: "the version of the document now" },
              tag: { type: "string", description: "`ifTag` for the next file, if that is made from this one and this one was sent with `ifTag`: otherwise what people wrote while it was read is in the document, but not in the file" },
              changed: { type: "boolean" },
              before: { type: "string", format: "uuid" },
              warnings: { type: "array", items: { $ref: "ImportWarning#" } },
            },
          },
          400: { $ref: "Error#" }, 401: { $ref: "Error#" }, 403: { $ref: "Error#" }, 404: { $ref: "Error#" },
          409: { type: "object", properties: { error: { type: "string" }, version: { type: "integer", description: "the version it is at" }, tag: { type: "string", description: "its tag now" } } },
          413: { $ref: "Error#" }, 415: { $ref: "Error#" }, 422: { $ref: "Error#" }, 503: { $ref: "Error#" },
        },
      },
    },
    async (req, reply) => {
      const { id: docId } = req.params as { id: string };
      const { tracked, ifTag } = req.query as { tracked: "keep" | "accept"; ifTag?: string };
      const bytes = fileIn(req);
      const userHeader = headerStr(req.headers["x-user"]);
      const user = req.principal.user ?? (userHeader ? safeParseUser(userHeader) : undefined);
      const { namespace } = req.principal;
      const images: { hash: string; bytes: number }[] = [];
      try {
        const done = await replaceWithDocx(rootStore.scoped(namespace), documents, docId, { ...req.principal, ...(user ? { user } : {}) }, new Uint8Array(bytes), {
          tracked, fetcher, report, onStored: (hash, size) => images.push({ hash, bytes: size }), ...(ifTag !== undefined ? { ifTag } : {}),
        });
        if (!done) return reply.code(404).send({ error: "document not found" });
        if (done.before !== undefined) emit({ type: "document.replaced", namespace, docId, version: done.version, before: done.before, ...(user ? { userId: user.id } : {}) });
        return done;
      } catch (e) {
        if (e instanceof VersionError) return reply.code(409).send({ error: e.message, version: e.version, tag: e.tag });
        if (e instanceof FileRefusedError) return reply.code(e.statusCode).send({ error: e.message });
        throw e;
      } finally {
        for (const image of images) emit({ type: "media.stored", namespace, docId, ...image }); // stored, whatever came of the rest
      }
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
      description: "The header X-Document-Version says which version it is, X-Document-Tag stands for that version and its suggestions (see `ifTag` of /replace), and X-Export-Warnings what could not be written as it is in the document.",
      params: docIdParam,
      querystring: {
        type: "object",
        properties: {
          tracked: {
            type: "string", enum: format === "docx" ? ["accept", "reject", "keep"] : ["accept", "reject"], default: "reject",
            description: `What becomes of suggestions: reject gives the original, accept the text with all of them${format === "docx" ? ", keep writes them and the comments the way Word does (not with a download link)" : ""}`,
          },
        },
      },
      produces: [format === "pdf" ? PDF_MIME : DOCX_MIME],
      response: { 200: { type: "string", format: "binary" }, 404: { $ref: "Error#" } },
    }) as const;
  const exportHandler = (format: "docx" | "pdf") => async (req: FastifyRequest, reply: FastifyReply) => {
    const { id } = req.params as { id: string };
    const store = rootStore.scoped(req.principal.namespace);
    const { tracked } = req.query as { tracked: "accept" | "reject" | "keep" };
    // A link is for the document, and is passed on. What people said about it needs a credential.
    if (tracked === "keep" && req.byLink) return reply.code(403).send({ error: "a download link doesn't include comments and suggestions" });
    const started = Date.now();
    const exported = await exportDoc(id, format, store, tracked, fetcher, lacks(req.principal));
    if (!exported) return reply.code(404).send({ error: "document not found" });
    const { namespace } = req.principal;
    emit({ type: "export.completed", namespace, docId: id, format, bytes: exported.bytes.byteLength, durationMs: Date.now() - started });
    const filename = `${sanitizeFilename(exported.title ?? id)}.${format}`;
    const mime = format === "pdf" ? PDF_MIME : DOCX_MIME;
    return reply
      .code(200)
      .header("content-disposition", attachment(filename))
      .header("x-document-version", exported.version)
      .header("x-document-tag", exported.tag)
      .type(mime)
      // What could not be written as it is in the document. Codes only, no content.
      .headers(exported.warnings.length > 0 ? { "x-export-warnings": exported.warnings.join(",") } : {})
      .send(Buffer.from(exported.bytes));
  };
  app.get("/docs/:id/export.docx", { onRequest: access.guard("read", { signedLink: true }), schema: exportSchema("docx") }, exportHandler("docx"));
  app.get("/docs/:id/export.pdf", { onRequest: access.guard("read", { signedLink: true }), schema: exportSchema("pdf") }, exportHandler("pdf"));

  // GET /docs/:id/pages/:page/image — what a page looks like, for a list of documents.
  const pictures = new PagePictures(report, undefined, fetcher);
  app.get(
    "/docs/:id/pages/:page/image",
    {
      onRequest: access.guard("read"),
      schema: {
        tags: ["docs"],
        summary: "A page of the document as a picture",
        description:
          "A PNG that looks like the page in /export.pdf: without suggestions and comments. Ask with If-None-Match: 304 costs next to nothing, " +
          "and the ETag is another one after every change to the document. There is none as long as an image of the page or a font of the document is missing. X-Page-Empty: true means that nothing is to be seen on the page. " +
          "Of a long document only the beginning is laid out, as far as the page takes it. The number of pages in \"1 of 12\" is then \"…\", unless the page or one before it has " +
          "a table of contents or a reference to another page, or headers of the document show the name of the chapter. " +
          "Pictures are drawn one after another. With 503 there are too many waiting, or it failed this time: ask again after Retry-After seconds. With 422 this version of the document can't be drawn.",
        params: {
          type: "object",
          properties: { id: docIdParam.properties.id, page: { type: "integer", minimum: 1, maximum: 100_000, description: "the first is 1" } },
          required: ["id", "page"],
        },
        querystring: {
          type: "object",
          properties: { width: { type: "integer", minimum: 64, maximum: 1600, default: 480, description: "in pixels. The height follows from the page; one more than four times as high as wide gives a narrower picture" } },
        },
        produces: ["image/png"],
        response: {
          200: { type: "string", format: "binary" },
          304: { type: "null", description: "It is still the picture with the ETag in If-None-Match" },
          401: { $ref: "Error#" }, 403: { $ref: "Error#" },
          404: { type: "object", properties: { error: { type: "string" }, code: { type: "string", description: "no-such-page: there is a document, but it has fewer pages" } } },
          422: { $ref: "Error#" }, 503: { $ref: "Error#" },
        },
      },
    },
    async (req, reply) => {
      const { id: docId, page } = req.params as { id: string; page: number };
      const { width } = req.query as { width: number };
      const store = rootStore.scoped(req.principal.namespace);
      const wanted = { docId, page, width };
      const version = await pictures.version(store, docId);
      if (version === null) return reply.code(404).send({ error: "document not found" });
      const etag = `"${version}-${page}-${width}"`;
      // It may be kept, but not shown without asking: the document can have changed, and so can who may see it.
      const kept = { etag, "cache-control": "private, no-cache" };
      if (headerStr(req.headers["if-none-match"])?.split(",").some((t) => t.trim().replace(/^W\//, "") === etag)) return reply.code(304).headers(kept).send();
      try {
        const drawn = await pictures.get(store, wanted, version, lacks(req.principal), () => reply.raw.destroyed);
        if (drawn === undefined) return reply.code(503).send({ error: "nobody waits for it any more" });
        if (drawn === null) return reply.code(404).send({ error: "document not found" });
        const { picture, lacking } = drawn;
        if (!picture) return reply.code(404).send({ error: "the document has fewer pages", code: "no-such-page" });
        return reply
          .headers({ ...(lacking ? { "cache-control": "no-store" } : kept), "x-document-version": drawn.version, ...(picture.pages === undefined ? {} : { "x-page-count": picture.pages }), ...(picture.empty ? { "x-page-empty": "true" } : {}) })
          .type("image/png")
          .send(Buffer.from(picture.png.buffer, picture.png.byteOffset, picture.png.byteLength));
      } catch (e) {
        if (!(e instanceof FileRefusedError)) throw e;
        if (e.statusCode === 503) return reply.code(503).header("retry-after", e instanceof TryLater ? e.seconds : 60).send({ error: e.message });
        return reply.code(422).send({ error: e.message });
      }
    },
  );
}
