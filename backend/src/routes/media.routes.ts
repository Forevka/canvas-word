// Image bytes, addressed by content hash. An image belongs to the documents it was
// stored for: /docs/:id/media/:hash follows the document's permissions. The older
// /media/:hash has no document to check, so it exists only on an open server.
// Bodies/responses are raw bytes, so they're described via consumes/produces rather
// than JSON schemas (a schema would make Fastify validate/serialize the Buffer).
import { mediaIdForBytes, OCTET_STREAM_MIME } from "@cw/shared";
import type { FastifyInstance, FastifyReply, FastifyRequest } from "fastify";
import type { AppContext } from "../context";
import { headerStr } from "../http/headers";
import type { ChangeStore } from "../store/ChangeStore";

const hash = { type: "string", description: "sha256 hex of the bytes" } as const;
const putSchema = (params: object) => ({
  tags: ["media"],
  summary: "Store image bytes under their content hash",
  params,
  consumes: [OCTET_STREAM_MIME],
  response: {
    200: { type: "object", properties: { hash: { type: "string" } }, additionalProperties: true },
    400: { $ref: "Error#" },
  },
});
const getSchema = (params: object) => ({
  tags: ["media"],
  summary: "Fetch image bytes by content hash",
  params,
  produces: [OCTET_STREAM_MIME],
  response: { 200: { type: "string", format: "binary" }, 404: { $ref: "Error#" } },
});

export function registerMediaRoutes(app: FastifyInstance, { store: rootStore, access, emit }: AppContext): void {
  const put = async (store: ChangeStore, req: FastifyRequest, reply: FastifyReply): Promise<{ hash: string; bytes: number; fresh: boolean } | null> => {
    const { hash } = req.params as { hash: string };
    const bytes = new Uint8Array((req.body as Buffer | undefined) ?? Buffer.alloc(0));
    if ((await mediaIdForBytes(bytes)) !== hash) {
      await reply.code(400).send({ error: "the bytes do not match the hash" });
      return null;
    }
    const fresh = await store.putMedia({ hash, mime: headerStr(req.headers["content-type"]) ?? OCTET_STREAM_MIME, bytes });
    return { hash, bytes: bytes.byteLength, fresh };
  };
  const get = async (store: ChangeStore, req: FastifyRequest, reply: FastifyReply): Promise<FastifyReply> => {
    const rec = await store.getMedia((req.params as { hash: string }).hash);
    if (!rec) return reply.code(404).send({ error: "media not found" });
    return (
      reply
        .type(rec.mime)
        // The type is the uploader's claim. Opened directly, it must not run as a page.
        .header("x-content-type-options", "nosniff")
        .header("content-security-policy", "default-src 'none'; sandbox")
        .send(Buffer.from(rec.bytes))
    );
  };

  const docParams = { type: "object", properties: { id: { type: "string", format: "uuid" }, hash }, required: ["id", "hash"] };
  app.put("/docs/:id/media/:hash", { onRequest: access.guard("write"), schema: putSchema(docParams) }, async (req, reply) => {
    const { namespace } = req.principal;
    const docId = (req.params as { id: string }).id;
    const store = rootStore.scoped(namespace);
    const stored = await put(store, req, reply);
    if (stored === null) return reply;
    // First, because it has happened, and a retry would no longer be the first time.
    if (stored.fresh) emit({ type: "media.stored", namespace, docId, hash: stored.hash, bytes: stored.bytes });
    await store.linkMedia(docId, [stored.hash]);
    return { hash: stored.hash };
  });
  app.get("/docs/:id/media/:hash", { onRequest: access.guard("read"), schema: getSchema(docParams) }, async (req, reply) => {
    const { id, hash } = req.params as { id: string; hash: string };
    const store = rootStore.scoped(req.principal.namespace);
    if (!(await store.documentHasMedia(id, hash))) return reply.code(404).send({ error: "media not found" });
    return get(store, req, reply);
  });

  if (!access.isOpen) return;
  const hashParam = { type: "object", properties: { hash }, required: ["hash"] };
  app.put("/media/:hash", { schema: putSchema(hashParam) }, async (req, reply) => {
    const stored = await put(rootStore, req, reply);
    return stored === null ? reply : { hash: stored.hash };
  });
  app.get("/media/:hash", { schema: getSchema(hashParam) }, (req, reply) => get(rootStore, req, reply));
}
