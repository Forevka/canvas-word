// The upload gate. Document routes use Access.guard (auth/access.ts).
import type { FastifyReply, FastifyRequest } from "fastify";
import { allows, type Access } from "../auth/access";
import { UPLOAD_REQUIRES_AUTH } from "../config";

/** Upload/render gate: server-side credentials only (a dashboard admin token or an
 *  integration API key), unless UPLOAD_PUBLIC=1. */
export function uploadAuthHook(access: Access) {
  return async (req: FastifyRequest, reply: FastifyReply): Promise<void> => {
    const p = await access.resolveBackend(req, !UPLOAD_REQUIRES_AUTH);
    if (!p) return void (await reply.code(401).send({ error: "unauthorized" }));
    if (!allows(p, "write") || p.docId !== "*") return void (await reply.code(403).send({ error: "not allowed" }));
    req.principal = p;
  };
}
