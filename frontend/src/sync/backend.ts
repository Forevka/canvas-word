// Every request to the collaboration backend goes through here, so the host's
// credential is attached (and renewed) in one place. The host's `getAuthToken` supplies a
// token and the server judges it. The editor only looks how long one lasts, to renew it in time.

import { say } from "../texts/en/saving";

/** What a token is needed for. */
export interface AuthTokenRequest {
  docId: string;
  /** The document does not exist yet: the user is sharing a local one, under an id
   *  the editor just made up. Record who owns it before returning a token. */
  create: boolean;
}
/** Has to answer within 30 seconds, or it counts as failed and is called again when needed. */
export type GetAuthToken = (request: AuthTokenRequest) => string | Promise<string>;

/** The server refused the credential: 401 (none, invalid, expired) or 403. */
export class AuthError extends Error {
  constructor(
    readonly status: 401 | 403,
    message: string,
  ) {
    super(message);
  }
}
export class BackendError extends Error {
  constructor(
    readonly status: number,
    message: string,
  ) {
    super(message);
  }
}

/** How long nothing at all may come back until the connection counts as lost: from the server
 *  or the host's `getAuthToken`, and while a document loads, which takes the server longer. */
const LIMITS = { answer: 30_000, document: 60_000 };

/** What a browser says then is not for people ("Failed to fetch"), and each says it differently. */
const unreachable = (e: unknown): never => {
  throw e instanceof TypeError ? new Error(say("saving.unreachable"), { cause: e }) : e;
};

/** Fails once nothing has come for `ms`. What does come, however slowly, starts it anew. */
async function fetchUnlessSilent(url: string, init: RequestInit, ms: number): Promise<Response> {
  const quit = new AbortController();
  let timer: ReturnType<typeof setTimeout>;
  const wait = (): void => {
    clearTimeout(timer);
    timer = setTimeout(() => quit.abort(new Error(say("saving.noAnswer"))), ms);
  };
  const done = (): void => clearTimeout(timer);
  wait();
  const res = await fetch(url, { ...init, signal: quit.signal }).catch((e: unknown) => {
    done();
    throw e;
  });
  if (!res.body) {
    done();
    return res;
  }
  wait();
  const body = res.body.pipeThrough(new TransformStream<Uint8Array, Uint8Array>({
    transform(chunk, out) {
      wait();
      out.enqueue(chunk);
    },
    flush: done,
  }));
  return new Response(body, { status: res.status, statusText: res.statusText, headers: res.headers });
}

/** How long a JWT lasts from its beginning, if it says both ends. */
function lifetimeOf(token: string): number | undefined {
  try {
    const { iat, exp } = JSON.parse(atob(token.split(".")[1]!.replace(/-/g, "+").replace(/_/g, "/"))) as { iat?: unknown; exp?: unknown };
    return typeof iat === "number" && typeof exp === "number" && exp > iat ? (exp - iat) * 1000 : undefined;
  } catch {
    return undefined; // something else, which only the server can read
  }
}

export class Backend {
  private cached: { docId: string; token: Promise<string>; endsAt?: number | undefined } | null = null;
  readonly url: string;

  constructor(
    url: string,
    private readonly getAuthToken?: GetAuthToken | undefined,
    private readonly limits = LIMITS,
  ) {
    this.url = url.replace(/\/+$/, "");
  }

  get usesTokens(): boolean {
    return this.getAuthToken !== undefined;
  }

  get wsUrl(): string {
    return this.url.replace(/^http/, "ws");
  }

  /** A token for the document, or undefined when the host supplies none. Reused until
   *  `renew` asks for a new one. */
  async token(docId: string, opts: { renew?: boolean; create?: boolean } = {}): Promise<string | undefined> {
    if (!this.getAuthToken) return undefined;
    if (opts.renew || this.cached?.docId !== docId) {
      const { getAuthToken, limits } = this;
      const token = new Promise<string>((resolve, reject) => {
        const timer = setTimeout(() => reject(new Error("getAuthToken does not answer")), limits.answer);
        Promise.resolve(getAuthToken({ docId, create: opts.create ?? false })).then(resolve, reject).finally(() => clearTimeout(timer));
      });
      const entry: NonNullable<typeof this.cached> = { docId, token };
      this.cached = entry;
      token.then((text) => {
        const life = lifetimeOf(text);
        if (life !== undefined) entry.endsAt = performance.now() + life;
      }, () => {});
      // A failed call must not be remembered.
      token.catch(() => {
        if (this.cached === entry) this.cached = null;
      });
    }
    return this.cached!.token;
  }

  /** How many ms the token still lasts, going by when it came: the clock of this computer can be
   *  wrong. Undefined if the token doesn't say. */
  tokenLeft(docId: string): number | undefined {
    const endsAt = this.cached?.docId === docId ? this.cached.endsAt : undefined;
    return endsAt === undefined ? undefined : endsAt - performance.now();
  }

  /** Request `path` with the document's token, renewing it once if it was refused.
   *  Throws AuthError / BackendError for any other failure status, and an ordinary error when
   *  there is no answer. An `init.signal` replaces that limit, for what takes long to send. */
  async request(docId: string, path: string, init: RequestInit = {}, opts: { create?: boolean; loads?: "document" } = {}): Promise<Response> {
    for (let attempt = 0; ; attempt++) {
      const token = await this.token(docId, { ...opts, renew: attempt > 0 });
      const headers = new Headers(init.headers);
      if (token) headers.set("authorization", `Bearer ${token}`);
      const res = await (init.signal ? fetch(this.url + path, { ...init, headers }) : fetchUnlessSilent(this.url + path, { ...init, headers }, this.limits[opts.loads ?? "answer"])).catch(unreachable);
      if (res.ok) return res;
      if (res.status === 401 && token && attempt === 0) continue;
      const detail = await res.json().then((b: { error?: string }) => b.error, () => undefined);
      const message = `${detail ?? (res.status >= 500 ? say("saving.serverProblem") : say("saving.requestFailed"))} (${res.status})`;
      if (res.status === 401 || res.status === 403) throw new AuthError(res.status, message);
      throw new BackendError(res.status, message);
    }
  }

  /** Where a document's image lives. An open server also serves hash-only paths,
   *  which older servers know; with tokens the document decides who may read it. */
  mediaPath(docId: string, mediaId: string): string {
    const hash = encodeURIComponent(mediaId);
    return this.usesTokens ? `/docs/${encodeURIComponent(docId)}/media/${hash}` : `/media/${hash}`;
  }
}
