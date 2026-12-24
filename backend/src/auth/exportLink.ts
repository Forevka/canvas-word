// Expiring download links for webhook payloads: the receiver gets the file without
// holding a credential, and the link names one document and format until it expires.
import { createHmac, timingSafeEqual } from "node:crypto";
import { deriveKey } from "../admin/auth";

const TTL_MS = Number(process.env.EXPORT_LINK_TTL_MS ?? 24 * 60 * 60 * 1000);

const signature = (path: string, namespace: string, expires: string): Buffer =>
  createHmac("sha256", deriveKey("export-link")).update(JSON.stringify([path, namespace, expires])).digest();

export function signExportLink(baseUrl: string, namespace: string, docId: string, format: "docx" | "pdf"): string {
  const path = `/docs/${docId}/export.${format}`;
  const expires = String(Date.now() + TTL_MS);
  const q = new URLSearchParams({ ns: namespace, expires, sig: signature(path, namespace, expires).toString("base64url") });
  return `${baseUrl}${path}?${q}`;
}

/** The grant a request URL's signature carries, or null if absent, altered or expired. */
export function verifyExportLink(url: string): { namespace: string; docId: string } | null {
  const { pathname, searchParams } = new URL(url, "http://internal");
  const [ns, expires, sig] = ["ns", "expires", "sig"].map((k) => searchParams.get(k));
  const docId = /^\/docs\/([^/]+)\/export\.(?:docx|pdf)$/.exec(pathname)?.[1];
  if (!ns || !expires || !sig || !docId) return null;
  const want = signature(pathname, ns, expires);
  const given = Buffer.from(sig, "base64url");
  if (given.length !== want.length || !timingSafeEqual(given, want)) return null;
  return Number(expires) > Date.now() ? { namespace: ns, docId } : null;
}
