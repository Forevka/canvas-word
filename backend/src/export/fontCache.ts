// Server-side custom-font fetcher with an on-disk cache. The export pipeline needs
// each custom face's BYTES (fontkit measures + pdfkit embeds them); a document /
// render request only carries URLs. We fetch each URL once, cache it on disk keyed
// by the URL's sha256 (URLs are treated as immutable content addresses), and reuse
// it across every render — so a burst of exports doesn't re-download the same fonts.
//
// The face-key/style fallback mirrors the frontend (customRegistry.ts): a missing
// bold/italic/boldItalic uses the regular URL, and the registry keys faces by
// (family, style), so resolveFont in the package finds them.

import { createHash, randomUUID } from "node:crypto";
import { mkdir, readFile, rename, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import type {
  CustomFontFaceBytes,
  CustomFontPayload,
  ResolvedFontsConfig,
} from "@forevka/wordcanvas/export";
import { publicFetch } from "../http/publicFetch";

type FontStyleName = CustomFontFaceBytes["style"];
const STYLES: FontStyleName[] = ["Regular", "Bold", "Italic", "BoldItalic"];

interface FaceUrls {
  regular: string;
  bold?: string;
  italic?: string;
  boldItalic?: string;
}

function faceUrlForStyle(faces: FaceUrls, style: FontStyleName): string {
  switch (style) {
    case "Bold":
      return faces.bold ?? faces.regular;
    case "Italic":
      return faces.italic ?? faces.regular;
    case "BoldItalic":
      return faces.boldItalic ?? faces.regular;
    default:
      return faces.regular;
  }
}

/** Host of a URL, for log/error messages — never the full URL (presigned tokens,
 *  internal paths). Returns a placeholder when the URL won't parse. */
function hostOf(url: string): string {
  try {
    return new URL(url).host;
  } catch {
    return "<invalid-url>";
  }
}

/** Raised when a font URL can't be fetched (404 / network / non-OK). The message
 *  carries only the host (not the raw URL) so logs / 400 bodies don't leak tokens
 *  or internal hostnames; the full `url` stays on the instance for internal use. */
export class FontFetchError extends Error {
  constructor(public readonly url: string, message: string) {
    super(`font fetch failed (${hostOf(url)}): ${message}`);
    this.name = "FontFetchError";
  }
}

const CACHE_DIR = process.env.FONT_CACHE_DIR ?? join(tmpdir(), "wordcanvas-fonts");
// Dedupe concurrent fetches of the same URL within a process.
const inflight = new Map<string, Promise<Uint8Array>>();

/** What was fetched one way is not served to another: an app that may reach a private
 *  address must not put its fonts within reach of one that may not. */
const scopes = new WeakMap<typeof fetch, string>([[fetch, ""], [publicFetch, "public "]]);
function cacheKey(url: string, fetcher: typeof fetch): string {
  // Nothing is known about a host's own, so it shares with nobody, not even after a restart.
  if (!scopes.has(fetcher)) scopes.set(fetcher, `${randomUUID()} `);
  return createHash("sha256").update(scopes.get(fetcher)! + url).digest("hex");
}

/** Positive finite number from an env var, else the fallback — so a malformed
 *  FONT_FETCH_* value can't disable the size guard (`NaN > x` is always false) or
 *  make the timeout fire immediately (`setTimeout(fn, NaN)` ≈ 0). */
function posNum(raw: string | undefined, fallback: number): number {
  const n = Number(raw);
  return Number.isFinite(n) && n > 0 ? n : fallback;
}

/** Validate a request-supplied font URL: http/https only and, when
 *  FONT_FETCH_ALLOWED_HOSTS is set, an allowlisted host. Runs BEFORE the cache read
 *  so tightening the allowlist also rejects an already-cached URL. */
function validateFontUrl(url: string): void {
  let parsed: URL;
  try {
    parsed = new URL(url);
  } catch {
    throw new FontFetchError(url, "invalid URL");
  }
  if (parsed.protocol !== "http:" && parsed.protocol !== "https:") {
    throw new FontFetchError(url, "unsupported URL scheme");
  }
  const allowed = (process.env.FONT_FETCH_ALLOWED_HOSTS ?? "")
    .split(",")
    .map((h) => h.trim())
    .filter(Boolean);
  if (allowed.length > 0 && !allowed.includes(parsed.hostname)) {
    throw new FontFetchError(url, "host not allowed");
  }
}

/** Fetch a font URL through the disk cache. Reads the cached file if present, else
 *  downloads, writes atomically (temp + rename), and returns the bytes. */
export async function fetchAndCache(url: string, fetcher: typeof fetch = fetch): Promise<Uint8Array> {
  // Enforce the URL policy up front — before the cache read — so a URL that was
  // cached while allowed can't keep serving after the policy is tightened.
  validateFontUrl(url);
  const key = cacheKey(url, fetcher);
  const path = join(CACHE_DIR, `${key}.bin`);
  try {
    return new Uint8Array(await readFile(path));
  } catch {
    // not cached — fall through to fetch
  }
  let p = inflight.get(key);
  if (!p) {
    p = (async () => {
      const MAX = posNum(process.env.FONT_FETCH_MAX_BYTES, 10 * 1024 * 1024);
      const controller = new AbortController();
      const timeout = setTimeout(() => controller.abort(), posNum(process.env.FONT_FETCH_TIMEOUT_MS, 10000));
      let res: Response;
      try {
        // redirect:"error" — an allowlisted/validated URL must not be able to 30x-hop
        // to a disallowed or internal host after the up-front check.
        res = await fetcher(url, { signal: controller.signal, redirect: "error" });
      } catch (e) {
        if (e instanceof Error && e.name === "AbortError") throw new FontFetchError(url, "timeout");
        throw new FontFetchError(url, e instanceof Error ? e.message : String(e));
      } finally {
        clearTimeout(timeout);
      }
      if (!res.ok) throw new FontFetchError(url, `HTTP ${res.status}`);
      // Reject oversized fonts early (advertised length), then after download.
      const declared = res.headers.get("content-length");
      if (declared && Number(declared) > MAX) throw new FontFetchError(url, "font too large");
      const bytes = new Uint8Array(await res.arrayBuffer());
      if (bytes.byteLength > MAX) throw new FontFetchError(url, "font too large");
      await mkdir(CACHE_DIR, { recursive: true });
      const tmp = `${path}.${process.pid}.${bytes.byteLength}.tmp`;
      await writeFile(tmp, bytes);
      await rename(tmp, path);
      return bytes;
    })().finally(() => inflight.delete(key));
    inflight.set(key, p);
  }
  return p;
}

/** However many exports are waiting, only a few fonts are fetched at a time. */
const MOST_AT_ONCE = 8;
let fetching = 0;
const queue: (() => void)[] = [];
async function oneOfFew<T>(job: () => Promise<T>): Promise<T> {
  if (fetching >= MOST_AT_ONCE) await new Promise<void>((go) => queue.push(go)); // is given a place
  else fetching++;
  try {
    return await job();
  } finally {
    const next = queue.shift();
    if (next) next();
    else fetching--;
  }
}

/** Resolve a fonts config into a pipeline payload: fetch (cached) each face's bytes
 *  for every style, keyed by (family, style). A face that 404s is dropped (the
 *  pipeline's resolveFont then falls back), so one bad URL doesn't fail the export. */
export async function resolveCustomFontBytes(
  defs: ResolvedFontsConfig | undefined,
  fetcher?: typeof fetch,
): Promise<CustomFontPayload | undefined> {
  if (!defs || defs.fonts.length === 0) return undefined;
  const faces: CustomFontFaceBytes[] = [];
  await Promise.all(
    defs.fonts.flatMap((f) =>
      STYLES.map(async (style) => {
        try {
          const bytes = await oneOfFew(() => fetchAndCache(faceUrlForStyle(f.faces, style), fetcher));
          faces.push({ family: f.family, style, bytes });
        } catch (e) {
          console.warn(`[wordcanvas] custom font "${f.family}" ${style}: ${e instanceof Error ? e.message : e}`);
        }
      }),
    ),
  );
  return { defs, faces };
}
