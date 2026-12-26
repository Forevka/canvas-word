import { bakeSuggestions, serializeDocument, type BakeMode } from "@cw/shared";
import { mediaIdsIn } from "../auth/authorship";
import type { ChangeStore, CreateDocumentOptions } from "./ChangeStore";
import { loadWithReview } from "./history";
import { withoutLostNotes } from "./lostNotes";

export interface CopyOptions extends Pick<CreateDocumentOptions, "docId" | "title" | "createdBy"> {
  /** Copy the document as it was at this version. Default: as it is now. */
  version?: number;
  /** What becomes of suggestions. Default "keep". */
  tracked?: BakeMode | "keep";
  /** Whether comments come along. Default false. */
  comments?: boolean;
}

/** Make a new document from an existing one of the same namespace, without its history.
 *  Null if there is no such document or version. */
export async function copyDocument(store: ChangeStore, from: string, opts: CopyOptions = {}): Promise<{ docId: string; version: number } | null> {
  const { version, tracked = "keep", comments = false, ...create } = opts;
  const [then, brief, fontsConfig] = await Promise.all([loadWithReview(store, from, version), store.getBrief(from), store.getFontsConfig(from)]);
  if (!then || !brief) return null;
  const { doc: whole, review: left } = tracked === "keep" ? then : bakeSuggestions(then.doc, then.review, tracked);
  const review = { ...left, baseVersion: 0, threads: comments ? left.threads : [] };
  const snapshot = serializeDocument(withoutLostNotes(whole, review));
  // An id in the content is only a claim. The copy may show what the original may.
  const claimed = mediaIdsIn([snapshot, review]);
  const has = await Promise.all(claimed.map((hash) => store.documentHasMedia(from, hash)));
  return store.createDocument(snapshot, {
    ...(brief.title !== null ? { title: brief.title } : {}),
    ...create,
    media: claimed.filter((_, i) => has[i]),
    ...(fontsConfig ? { fontsConfig } : {}),
    ...(review.suggestions.length > 0 || review.threads.length > 0 ? { review } : {}),
  });
}
