// Preconditions shared by route modules: the dashboard gate and the upload gate.
// Document routes use Access.guard (auth/access.ts).
import type { FastifyReply, FastifyRequest } from "fastify";
import { authFromRequest } from "../admin/auth";
import { OPEN, type Access } from "../auth/access";
import { UPLOAD_REQUIRES_AUTH } from "../config";

/** Admin gate: a valid dashboard bearer token, else 401. */
export async function requireAdmin(req: FastifyRequest, reply: FastifyReply): Promise<void> {
  if (!authFromRequest(req)) await reply.code(401).send({ error: "unauthorized" });
}

/** Upload/render gate: server-side credentials only (a dashboard admin token or an
 *  integration API key), unless UPLOAD_PUBLIC=1. */
export function uploadAuthHook(access: Access) {
  return async (req: FastifyRequest, reply: FastifyReply): Promise<void> => {
    const p = await access.resolveBackend(req);
    if (p) req.principal = p;
    else if (UPLOAD_REQUIRES_AUTH) await reply.code(401).send({ error: "unauthorized" });
    else req.principal = OPEN;
  };
}
