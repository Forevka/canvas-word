// Who may do what. Every document route and the /ws socket ask an `Access` object
// to turn a request's credential into a Principal, then act through a store bound to
// that principal's namespace. The server holds no accounts: the host app signs a
// short-lived token, or supplies its own `authorize` function.
import type { IncomingHttpHeaders } from "node:http";
import type { FastifyReply, FastifyRequest } from "fastify";
import type { UserInfo } from "@cw/shared";
import type { AdminAuth } from "../admin/auth";
import { headerStr } from "../http/headers";
import { DEFAULT_NAMESPACE, type ChangeStore } from "../store/ChangeStore";
import { hashToken } from "./apiToken";
import type { ExportLinks } from "./exportLink";

/** What a user may do with a document. Each role includes the ones before it. */
export type Role = "read" | "comment" | "write";
const RANK: Record<Role, number> = { read: 0, comment: 1, write: 2 };
export const isRole = (v: unknown): v is Role => typeof v === "string" && Object.hasOwn(RANK, v);
export const allows = (p: Principal, role: Role): boolean => RANK[p.role] >= RANK[role];

export interface Principal {
  namespace: string;
  role: Role;
  /** The one document this grants, or "*" for every document in the namespace. */
  docId: string;
  /** Verified identity. When set, it replaces whatever the client claims. */
  user?: UserInfo;
  /** Epoch ms after which the grant is void. */
  expiresAt?: number;
  /** Set on an AUTH_MODE=open server: identity is whatever the client says. */
  open?: true;
}

export interface Credential {
  /** Bearer token, or the token of the socket's hello message. */
  token: string | null;
  docId: string | null;
  headers: IncomingHttpHeaders;
}

/** Decide what a credential grants; null means it is not valid. */
export type Authorize = (credential: Credential) => Promise<Principal | null> | Principal | null;

/** What everyone may do on an AUTH_MODE=open server. */
export const OPEN: Principal = { namespace: DEFAULT_NAMESPACE, role: "write", docId: "*", open: true };

/** The namespace a dashboard admin or script addresses, from X-CW-Namespace. */
export const namespaceHeader = (headers: IncomingHttpHeaders): string =>
  headerStr(headers["x-cw-namespace"]) || DEFAULT_NAMESPACE;

function requestToken(headers: IncomingHttpHeaders): string | null {
  const key = headerStr(headers["x-api-key"]);
  if (key) return key;
  return /^Bearer\s+(.+)$/i.exec(headerStr(headers["authorization"])?.trim() ?? "")?.[1] ?? null;
}

declare module "fastify" {
  interface FastifyRequest {
    /** Set by Access.guard or the upload gate before the handler runs. */
    principal: Principal;
  }
}

export class Access {
  /** @param authorize null for an open server.
   *  @param admin null for a server without a dashboard. */
  constructor(
    private readonly store: ChangeStore,
    private readonly authorize: Authorize | null,
    private readonly admin: AdminAuth | null,
    private readonly links: ExportLinks,
  ) {}

  get isOpen(): boolean {
    return this.authorize === null;
  }

  /** Resolve a server-side credential: an integration API key or a dashboard admin
   *  token. Either opens every document in its namespace. */
  private async backend(c: Credential): Promise<Principal | null> {
    if (!c.token) return null;
    if (c.token.startsWith("cwk_")) {
      const namespace = await this.store.verifyApiToken(hashToken(c.token));
      return namespace === null ? null : { namespace, role: "write", docId: "*" };
    }
    return this.admin?.verifyToken(c.token) ? { namespace: namespaceHeader(c.headers), role: "write", docId: "*" } : null;
  }

  /** The dashboard admin behind a request, from the Authorization header only. */
  isAdmin(req: FastifyRequest): boolean {
    const token = /^Bearer\s+(.+)$/i.exec(headerStr(req.headers["authorization"])?.trim() ?? "")?.[1];
    return token !== undefined && !!this.admin?.verifyToken(token);
  }

  resolveBackend(req: FastifyRequest): Promise<Principal | null> {
    return this.backend({ token: requestToken(req.headers), docId: null, headers: req.headers });
  }

  /** Resolve any credential; null if it is not valid. */
  async resolve(c: Credential): Promise<Principal | null> {
    const backend = await this.backend(c);
    if (backend) return backend;
    if (!this.authorize) return OPEN;
    const p = await this.authorize(c);
    return p && (p.expiresAt === undefined || p.expiresAt > Date.now()) ? p : null;
  }

  resolveRequest(req: FastifyRequest, docId: string | null): Promise<Principal | null> {
    return this.resolve({ token: requestToken(req.headers), docId, headers: req.headers });
  }

  /** onRequest hook for what only a server-side credential may do, whatever a user's
   *  role in the document. */
  backendOnly = async (req: FastifyRequest, reply: FastifyReply): Promise<void> => {
    const p = await this.resolveBackend(req);
    if (!p) return void (await reply.code(401).send({ error: "needs an API key" }));
    req.principal = p;
  };

  /** onRequest hook (so it runs before the body is read) for `/docs/:id/…`: 401 without a valid credential, 403 when it does
   *  not cover this document or action, 404 when the document is not in its
   *  namespace. `signedLink` also accepts an expiring export link. */
  guard(role: Role, opts: { signedLink?: boolean } = {}) {
    return async (req: FastifyRequest, reply: FastifyReply): Promise<void> => {
      const { id } = req.params as { id: string };
      const link = opts.signedLink ? this.links.verify(req.url) : null;
      const p: Principal | null = link ? { ...link, role: "read" } : await this.resolveRequest(req, id);
      if (!p) return void (await reply.code(401).send({ error: "missing or invalid credentials" }));
      if ((p.docId !== "*" && p.docId !== id) || !allows(p, role)) {
        return void (await reply.code(403).send({ error: "not allowed" }));
      }
      if (!(await this.store.scoped(p.namespace).hasDocument(id))) {
        return void (await reply.code(404).send({ error: "document not found" }));
      }
      req.principal = p;
    };
  }
}
