// fontCache: fetch once, serve from disk thereafter, dedupe concurrent fetches, and
// surface a typed error on a bad URL. Uses a throwaway cache dir + a mocked global
// fetch (no network). FONT_CACHE_DIR is read at module load, so set it before the
// dynamic import.

import { mkdtempSync, rmSync } from "node:fs";
import { createServer } from "node:http";
import type { AddressInfo } from "node:net";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterAll, beforeAll, describe, expect, it, vi } from "vitest";

const CACHE = mkdtempSync(join(tmpdir(), "wc-fontcache-"));
process.env.FONT_CACHE_DIR = CACHE;

// eslint-disable-next-line @typescript-eslint/consistent-type-imports
let mod: typeof import("./fontCache");

beforeAll(async () => {
  mod = await import("./fontCache");
});

afterAll(() => {
  rmSync(CACHE, { recursive: true, force: true });
  vi.restoreAllMocks();
});

function mockFetch(impl: (url: string) => Response): void {
  vi.stubGlobal(
    "fetch",
    vi.fn((url: string) => Promise.resolve(impl(url))),
  );
}

function okResponse(bytes: Uint8Array): Response {
  return new Response(bytes as Uint8Array<ArrayBuffer>);
}

describe("fontCache", () => {
  it("fetches once, then serves the cached file", async () => {
    const bytes = new Uint8Array([1, 2, 3, 4]);
    const fetchSpy = vi.fn(() => Promise.resolve(okResponse(bytes)));
    vi.stubGlobal("fetch", fetchSpy);

    const url = "https://x/once.ttf";
    const a = await mod.fetchAndCache(url);
    const b = await mod.fetchAndCache(url);
    expect([...a]).toEqual([1, 2, 3, 4]);
    expect([...b]).toEqual([1, 2, 3, 4]);
    expect(fetchSpy).toHaveBeenCalledTimes(1); // second call hit disk
  });

  it("dedupes concurrent fetches of the same URL", async () => {
    const fetchSpy = vi.fn(() => Promise.resolve(okResponse(new Uint8Array([9]))));
    vi.stubGlobal("fetch", fetchSpy);
    const url = "https://x/concurrent.ttf";
    await Promise.all([mod.fetchAndCache(url), mod.fetchAndCache(url), mod.fetchAndCache(url)]);
    expect(fetchSpy).toHaveBeenCalledTimes(1);
  });

  it("throws FontFetchError on a non-OK response", async () => {
    mockFetch(() => ({ ok: false, status: 404 }) as unknown as Response);
    await expect(mod.fetchAndCache("https://x/missing.ttf")).rejects.toBeInstanceOf(mod.FontFetchError);
  });

  it("doesn't keep an answer without anything in it", async () => {
    const url = "https://x/empty.ttf";
    for (const empty of [new Response(null), okResponse(new Uint8Array())]) {
      mockFetch(() => empty);
      await expect(mod.fetchAndCache(url)).rejects.toThrow("empty");
    }
    mockFetch(() => okResponse(new Uint8Array([6])));
    expect([...(await mod.fetchAndCache(url))]).toEqual([6]);
  });

  it("resolveCustomFontBytes fetches one face per style (regular fallback)", async () => {
    const fetchSpy = vi.fn(() => Promise.resolve(okResponse(new Uint8Array([7]))));
    vi.stubGlobal("fetch", fetchSpy);
    const payload = await mod.resolveCustomFontBytes({
      disableBuiltin: [],
      fonts: [{ family: "Inter", faces: { regular: "https://x/Inter.ttf" }, sizing: { ascent: 0.9, descent: 0.2 } }],
    });
    expect(payload?.faces.map((f) => f.style).sort()).toEqual(["Bold", "BoldItalic", "Italic", "Regular"]);
    // All four styles fall back to the single regular URL → one network fetch.
    expect(fetchSpy).toHaveBeenCalledTimes(1);
  });

  it("returns undefined when there are no custom fonts", async () => {
    expect(await mod.resolveCustomFontBytes(undefined)).toBeUndefined();
    expect(await mod.resolveCustomFontBytes({ disableBuiltin: [], fonts: [] })).toBeUndefined();
  });
});

describe("a font server that doesn't answer", () => {
  const config = (urls: string[]) => ({ disableBuiltin: [], fonts: urls.map((regular, i) => ({ family: `F${i}`, faces: { regular }, sizing: { ascent: 0.9, descent: 0.2 } })) });

  it("takes no longer than whoever asks can wait, and nobody else's turn after that", async () => {
    const warned = vi.spyOn(console, "warn").mockReturnValue(undefined);
    const asked: string[] = [];
    const fetcher = vi.fn((url: string, { signal }: { signal: AbortSignal }) => {
      asked.push(url);
      return url.includes("good") ? Promise.resolve(okResponse(new Uint8Array([5]))) : new Promise((_, stop) => signal.addEventListener("abort", () => stop(signal.reason)));
    }) as unknown as typeof fetch;
    await mod.fetchAndCache("https://x/good-kept", fetcher);
    const dead = Array.from({ length: 20 }, (_, i) => `https://x/dead${i}`);
    const stop = new AbortController();
    const slow = mod.resolveCustomFontBytes(config(dead), fetcher, stop.signal);
    await vi.waitFor(() => expect(asked).toHaveLength(9));
    // One that is on the disk needs no turn. One that isn't gets it when the others are over.
    expect((await mod.resolveCustomFontBytes(config(["https://x/good-kept"]), fetcher))!.faces).toHaveLength(mod.FACES);
    const next = mod.resolveCustomFontBytes(config(["https://x/good-new"]), fetcher);
    stop.abort();
    expect((await slow)!.faces).toEqual([]);
    expect((await next)!.faces).toHaveLength(mod.FACES);
    expect(asked).toHaveLength(10);

    // For a minute, whoever can't wait does without those that failed.
    warned.mockClear();
    const again = await mod.resolveCustomFontBytes(config(dead.slice(0, 8)), fetcher, new AbortController().signal);
    expect([again!.faces, asked.length, warned.mock.calls.length]).toEqual([[], 10, 0]);
    const clock = vi.spyOn(Date, "now").mockReturnValue(Date.now() + 61_000);
    const later = new AbortController();
    const tried = mod.resolveCustomFontBytes(config(dead.slice(0, 1)), fetcher, later.signal);
    await vi.waitFor(() => expect(asked).toHaveLength(11));
    later.abort();
    await tried;
    clock.mockRestore();
    warned.mockRestore();
  });
});

describe("a font server that never ends", () => {
  it("has no more time for the font than for the headers, and can't send more than a font may have", async () => {
    let every = 20; // ms
    let open = 0;
    const server = createServer((_req, res) => {
      open++;
      res.writeHead(200); // says no length
      const drip = setInterval(() => res.write(Buffer.alloc(100)), every);
      res.on("close", () => (open--, clearInterval(drip)));
    });
    await new Promise<void>((go) => server.listen(0, "127.0.0.1", go));
    const base = `http://127.0.0.1:${(server.address() as AddressInfo).port}`;
    vi.unstubAllGlobals();
    vi.stubEnv("FONT_FETCH_TIMEOUT_MS", "400");
    try {
      await expect(mod.fetchAndCache(`${base}/slow`)).rejects.toThrow("timeout");
      vi.stubEnv("FONT_FETCH_TIMEOUT_MS", "20000");
      vi.stubEnv("FONT_FETCH_MAX_BYTES", "1000");
      every = 1;
      await expect(mod.fetchAndCache(`${base}/large`)).rejects.toThrow("font too large");
      await vi.waitFor(() => expect(open).toBe(0)); // neither goes on
    } finally {
      vi.unstubAllEnvs();
      server.closeAllConnections();
      server.close();
    }
  }, 10_000);
});

describe("two apps in one place", () => {
  it("don't get each other's fonts, unless both fetch in the same way", async () => {
    const url = "https://intranet/secret.ttf";
    const inside = vi.fn(async () => okResponse(new Uint8Array([7]))) as unknown as typeof fetch;
    const outside = vi.fn(async () => { throw new Error("not a public address"); }) as unknown as typeof fetch;
    expect(await mod.fetchAndCache(url, inside)).toEqual(new Uint8Array([7]));
    await expect(mod.fetchAndCache(url, outside)).rejects.toThrow("not a public address");
    await mod.fetchAndCache(url, inside);
    expect(inside).toHaveBeenCalledTimes(1);
  });
});
