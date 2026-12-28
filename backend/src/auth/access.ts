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
  /** False: only the document as it is now, and what happens from then on. No earlier
   *  versions, removed text or list of who edited. */
  history?: boolean;
  /** False: no comments. Suggestions stay, since the text can't be read without them. The
   *  role counts as "read" then. */
  comments?: boolean;
}

/** Whatever isn't clearly a yes is a no: an `authorize` of the host's may be plain JavaScript. */
const granted = (v: unknown): boolean => v === undefined || v === true;

export interface Credential {
  /** Bearer token, or the token of the socket's hello message. */
  token: string | null;
  docId: string | null;
  headers: IncomingHttpHeaders;
  /** What was asked for: the HTTP method and URL, or GET /ws?doc=… for a socket. */
  method: string;
  url: string;
  /** The route it leads to, such as `/docs/:id/versions`. Decide by this rather than by
   *  `url`, which can be written in several ways that lead to the same place. */
  route: string;
  /** An open socket is looked at again (see `recheckMs`): nothing new is being asked for. */
  recheck?: true;
}

/** Decide what a credential grants; null means it is not valid. */
export type Authorize = (credential: Credential) => Promise<Principal | null> | Principal | null;

/** Has the last word on every valid credential, API keys and admin tokens included: pass
 *  the principal on, lessen it, or return null to refuse. `history: false` and
 *  `comments: false` stay, also if what it returns doesn't mention them. Runs for each request, and for
 *  each token a socket presents, and again while the socket is open. To answer something other than 401, throw an error with
 *  a `statusCode`, such as 429. */
export type Restrict = (principal: Principal, credential: Credential) => Promise<Principal | null> | Principal | null;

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
    /** Let in by an export link alone, which anybody may have been given. */
    byLink?: boolean;
  }
}

/** What an editor has to be told it can't have. Silence means that it can. */
export const lacks = (p: Principal): { history?: false; comments?: false } => ({
  ...(p.history === false ? { history: false } : {}),
  ...(p.comments === false ? { comments: false } : {}),
});

export const NO_HISTORY = "the history of this document is not open to you";

export class Access {
  /** @param authorize null for an open server.
   *  @param admin null for a server without a dashboard. */
  constructor(
    private readonly store: ChangeStore,
    private readonly authorize: Authorize | null,
    private readonly admin: AdminAuth | null,
    private readonly links: ExportLinks,
    private readonly restriction: Restrict = (p) => p,
  ) {}

  private async restrict(p: Principal, c: Credential): Promise<Principal | null> {
    const had = { history: granted(p.history), comments: granted(p.comments) }; // it may change `p` itself
    const q = await this.restriction(p, c);
    if (!q) return null;
    const [history, comments] = [had.history && granted(q.history), had.comments && granted(q.comments)];
    if (history && comments) return q;
    return { ...q, history, comments, role: comments ? q.role : "read" };
  }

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

  private credential(req: FastifyRequest, docId: string | null): Credential {
    return { token: requestToken(req.headers), docId, headers: req.headers, method: req.method, url: req.url, route: req.routeOptions.url ?? "" };
  }

  /** A server-side credential, or null. `orPublic` lets a request without a valid one act
   *  as on an open server; the host's restriction applies to it all the same. */
  async resolveBackend(req: FastifyRequest, orPublic = false): Promise<Principal | null> {
    const c = this.credential(req, null);
    const p = (await this.backend(c)) ?? (orPublic ? { ...OPEN } : null);
    return p && this.restrict(p, c);
  }

  /** Resolve any credential; null if it is not valid. */
  async resolve(c: Credential): Promise<Principal | null> {
    const p = (await this.backend(c)) ?? (this.authorize ? await this.authorize(c) : { ...OPEN }); // a copy: restrict may change it
    return p && (p.expiresAt === undefined || p.expiresAt > Date.now()) ? this.restrict(p, c) : null;
  }

  resolveRequest(req: FastifyRequest, docId: string | null): Promise<Principal | null> {
    return this.resolve(this.credential(req, docId));
  }

  /** onRequest hook for what only a server-side credential may do, whatever a user's
   *  role in the document. */
  backendMay = (role: Role) => async (req: FastifyRequest, reply: FastifyReply): Promise<void> => {
    const p = await this.resolveBackend(req);
    if (!p) return void (await reply.code(401).send({ error: "needs an API key" }));
    // `restrict` may have left it less than an API key normally has.
    const { id } = req.params as { id?: string };
    if (!allows(p, role) || (p.docId !== "*" && p.docId !== id)) return void (await reply.code(403).send({ error: "not allowed" }));
    req.principal = p;
  };
  backendOnly = this.backendMay("write");

  /** onRequest hook (so it runs before the body is read) for `/docs/:id/…`: 401 without a valid credential, 403 when it does
   *  not cover this document or action, 404 when the document is not in its
   *  namespace. `signedLink` also accepts an expiring export link; `past` is for what
   *  shows how the document used to be; `backend` accepts a server-side credential only. */
  guard(role: Role, opts: { signedLink?: boolean; past?: boolean; backend?: boolean } = {}) {
    return async (req: FastifyRequest, reply: FastifyReply): Promise<void> => {
      const { id } = req.params as { id: string };
      const link = opts.signedLink ? this.links.verify(req.url) : null;
      const covers = (q: Principal): boolean => (q.docId === "*" || q.docId === id) && allows(q, role);
      let p: Principal | null = null;
      if (opts.backend) {
        p = await this.resolveBackend(req);
        if (!p) {
          const person = await this.resolveRequest(req, id);
          return void (await reply.code(person && !person.open ? 403 : 401).send({ error: "needs an API key" }));
        }
      }
      if (link && this.credential(req, id).token) {
        // Somebody with a credential of their own may do what that allows, link or not.
        const own = await (this.isOpen ? this.resolveBackend(req) : this.resolveRequest(req, id));
        if (own && own.namespace === link.namespace && covers(own)) p = own;
      }
      const byLink = link !== null && p === null;
      p ??= link ? await this.restrict({ ...link, role: "read" }, this.credential(req, id)) : await this.resolveRequest(req, id);
      if (!p) return void (await reply.code(401).send({ error: "missing or invalid credentials" }));
      if (!covers(p)) {
        return void (await reply.code(403).send({ error: "not allowed" }));
      }
      if (opts.past && p.history === false) return void (await reply.code(403).send({ error: NO_HISTORY }));
      if (!(await this.store.scoped(p.namespace).hasDocument(id))) {
        return void (await reply.code(404).send({ error: "document not found" }));
      }
      req.principal = p;
      req.byLink = byLink;
    };
  }
}
