// POST /upload — parse a .docx server-side, store it, return its docId so the
// caller can redirect into WordCanvas({ docId }). Body = raw file bytes (described
// via consumes, not a body schema, since our parser yields a Buffer); filename +
// optional user come from headers.
import { DOCX_MIME, OCTET_STREAM_MIME } from "@cw/shared";
import type { FastifyInstance } from "fastify";
import type { AppContext } from "../context";
import { FileRefusedError } from "../isolate/pool";
import { uploadAuthHook } from "../http/auth";
import { fileIn, filenameHeader, headerStr, safeParseUser } from "../http/headers";
import { parseAndStore } from "../import/serverImport";

export function registerUploadRoutes(app: FastifyInstance, { store, access, emit }: AppContext): void {
  app.post(
    "/upload",
    {
      onRequest: uploadAuthHook(access),
      schema: {
        tags: ["docs"],
        summary: "Upload a .docx; parse + store it server-side, returns its docId",
        description:
          "Body = raw .docx bytes. Auth: dashboard admin token OR an integration API key (X-API-Key or " +
          "Bearer). Filename comes from the X-Filename header; optional X-User (JSON) attributes the creator.",
        security: [{ ApiKeyAuth: [] }, { BearerAuth: [] }],
        querystring: { type: "object", properties: { tracked: { type: "string", enum: ["keep", "accept"], default: "keep", description: "What to do with tracked changes and comments: keep them as suggestions and comments, or accept the changes and leave the comments out" } } },
        consumes: [DOCX_MIME, OCTET_STREAM_MIME],
        response: {
          201: { type: "object", properties: { docId: { type: "string", format: "uuid" }, warnings: { type: "array", items: { $ref: "ImportWarning#" } } }, additionalProperties: true },
          400: { $ref: "Error#" },
          401: { $ref: "Error#" }, 413: { $ref: "Error#" }, 415: { $ref: "Error#" }, 422: { $ref: "Error#" }, 503: { $ref: "Error#" },
        },
      },
    },
    async (req, reply) => {
      const bytes = fileIn(req);
      const filename = filenameHeader(req.headers["x-filename"]) ?? "Untitled.docx";
      const userHeader = headerStr(req.headers["x-user"]);
      const user = userHeader ? safeParseUser(userHeader) : undefined;
      try {
        const { namespace } = req.principal;
        const images: { hash: string; bytes: number }[] = [];
        const result = await parseAndStore(new Uint8Array(bytes), filename, store.scoped(namespace), user, (hash, size) =>
          images.push({ hash, bytes: size }), (req.query as { tracked: "keep" | "accept" }).tracked,
        );
        const about = { namespace, docId: result.docId };
        emit({ type: "document.created", ...about, ...(user ? { userId: user.id } : {}) });
        for (const image of images) emit({ type: "media.stored", ...about, ...image });
        return reply.code(201).send(result);
      } catch (e) {
        if (e instanceof FileRefusedError) return reply.code(e.statusCode).send({ error: e.message });
        throw e; // ours: a 500, and reported
      }
    },
  );
}
