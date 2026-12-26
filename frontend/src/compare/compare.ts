import { mediaIdForBytes, unnamedImages, type Comparison, type Document } from "@cw/shared";
import type { FromCompareWorker, ToCompareWorker } from "./worker";

/** Compare two documents, in a worker. Rejects with an AbortError when `signal` fires. */
export async function compareInWorker(before: Document, after: Document, signal: AbortSignal): Promise<Comparison> {
  // The same picture has another address in each document.
  const imageKeys: Record<string, string> = {};
  await Promise.all(
    [...new Set([...unnamedImages(before), ...unnamedImages(after)].map((img) => img.src))].map(async (src) => {
      try {
        imageKeys[src] = await mediaIdForBytes(new Uint8Array(await (await fetch(src, { signal })).arrayBuffer()));
      } catch {
        // Can't be read: then its address has to do.
      }
    }),
  );
  signal.throwIfAborted();
  const worker = new Worker(new URL("./worker.ts", import.meta.url), { type: "module" });
  try {
    return await new Promise<Comparison>((resolve, reject) => {
      signal.addEventListener("abort", () => reject(signal.reason), { once: true });
      worker.onmessage = (e: MessageEvent<FromCompareWorker>): void => ("error" in e.data ? reject(new Error(e.data.error)) : resolve(e.data.comparison));
      worker.onerror = (e): void => reject(new Error(e.message));
      const msg: ToCompareWorker = { before, after, imageKeys, siteId: `cmp${Math.random().toString(36).slice(2, 10)}` };
      worker.postMessage(msg);
    });
  } finally {
    worker.terminate();
  }
}
