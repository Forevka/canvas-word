// Every request to the collaboration backend goes through here, so the host's
// credential is attached (and renewed) in one place. The editor never interprets a
// token: the host's `getAuthToken` supplies it and the server judges it.

/** What a token is needed for. */
export interface AuthTokenRequest {
  docId: string;
  /** The document does not exist yet: the user is sharing a local one, under an id
   *  the editor just made up. Record who owns it before returning a token. */
  create: boolean;
}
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

export class Backend {
  private cached: { docId: string; token: Promise<string> } | null = null;
  readonly url: string;

  constructor(
    url: string,
    private readonly getAuthToken?: GetAuthToken | undefined,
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
      const token = Promise.resolve(this.getAuthToken({ docId, create: opts.create ?? false }));
      const entry = { docId, token };
      this.cached = entry;
      // A failed call must not be remembered.
      token.catch(() => {
        if (this.cached === entry) this.cached = null;
      });
    }
    return this.cached!.token;
  }

  /** Request `path` with the document's token, renewing it once if it was refused.
   *  Throws AuthError / BackendError for any other failure status. */
  async request(docId: string, path: string, init: RequestInit = {}, opts: { create?: boolean } = {}): Promise<Response> {
    for (let attempt = 0; ; attempt++) {
      const token = await this.token(docId, { ...opts, renew: attempt > 0 });
      const headers = new Headers(init.headers);
      if (token) headers.set("authorization", `Bearer ${token}`);
      const res = await fetch(this.url + path, { ...init, headers });
      if (res.ok) return res;
      if (res.status === 401 && token && attempt === 0) continue;
      const detail = await res.json().then((b: { error?: string }) => b.error, () => undefined);
      const message = `${detail ?? "request failed"} (${res.status})`;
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
