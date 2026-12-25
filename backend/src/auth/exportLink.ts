// Expiring download links for webhook payloads: the receiver gets the file without
// holding a credential, and the link names one document and format until it expires.
import { createHmac, timingSafeEqual } from "node:crypto";

export class ExportLinks {
  private readonly key: Buffer;

  /** @param secret may be one that is also used elsewhere: only a key derived from it
   *  signs links. */
  constructor(
    secret: string,
    private readonly baseUrl: string,
    private readonly ttlMs: number = 24 * 60 * 60 * 1000,
  ) {
    this.key = createHmac("sha256", secret).update("cw:export-link").digest();
  }

  private signature(path: string, namespace: string, expires: string): Buffer {
    return createHmac("sha256", this.key).update(JSON.stringify([path, namespace, expires])).digest();
  }

  sign(namespace: string, docId: string, format: "docx" | "pdf"): string {
    const path = `/docs/${docId}/export.${format}`;
    const expires = String(Date.now() + this.ttlMs);
    const q = new URLSearchParams({ ns: namespace, expires, sig: this.signature(path, namespace, expires).toString("base64url") });
    return `${this.baseUrl}${path}?${q}`;
  }

  /** The grant a request URL's signature carries, or null if absent, altered or expired. */
  verify(url: string): { namespace: string; docId: string } | null {
    const { pathname, searchParams } = new URL(url, "http://internal");
    const [ns, expires, sig] = ["ns", "expires", "sig"].map((k) => searchParams.get(k));
    const docId = /^\/docs\/([^/]+)\/export\.(?:docx|pdf)$/.exec(pathname)?.[1];
    if (!ns || !expires || !sig || !docId) return null;
    const want = this.signature(pathname, ns, expires);
    const given = Buffer.from(sig, "base64url");
    if (given.length !== want.length || !timingSafeEqual(given, want)) return null;
    return Number(expires) > Date.now() ? { namespace: ns, docId } : null;
  }
}
