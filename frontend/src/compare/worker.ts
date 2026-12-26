// Compares off the main thread, so that a long document doesn't freeze the page.

import { compareDocuments, configureIds, type Comparison, type Document } from "@cw/shared";

export interface ToCompareWorker {
  before: Document;
  after: Document;
  imageKeys: Record<string, string>;
  /** Makes the ids of what it creates different from those in the documents. */
  siteId: string;
}
export type FromCompareWorker = { comparison: Comparison } | { error: string };

const ctx = self as unknown as { postMessage(message: FromCompareWorker): void; onmessage: ((e: MessageEvent<ToCompareWorker>) => void) | null };

ctx.onmessage = (e): void => {
  const { before, after, imageKeys, siteId } = e.data;
  configureIds(siteId);
  try {
    ctx.postMessage({ comparison: compareDocuments(before, after, { imageKeys }) });
  } catch (err) {
    ctx.postMessage({ error: err instanceof Error ? err.message : String(err) });
  }
};
