// A Word file in the place of a document that exists, as its next version. Somebody saved the
// document as a file, or had it from one, and changed it in Word; meanwhile others may have it open.

import type { Document } from "../model/document";
import type { Op } from "../model/ops";
import { withoutLeftovers } from "../definitions";
import { createIdGenerator } from "../ids";
import { tryApplyEdit } from "../replay";
import type { Comment, CommentThread, ReviewLayer, Suggestion } from "../review/model";
import { mapSuggestion } from "../review/rebase";
import { mapThread } from "../review/places";
import { soundDocument, soundReview } from "../sound";
import { transformOps } from "../transform";
import { textsKept, textsReplaced } from "../transformRestored";
import { mergeFile, same, saysTheSame } from "./merge";
import { pairsOf, Renaming, type Pairs } from "./pair";
import { readThreads, suggestionsAfter, suggestionsIn, threadsIn, withRead, type ReadThread } from "./review";

/** A document with its comments and suggestions. */
export interface Reviewed {
  doc: Document;
  review: ReviewLayer;
}

export interface LaterVersion {
  doc: Document;
  suggestions: Suggestion[];
  /** The comments of the file, with the ids of the paragraphs in `doc`. */
  threads: ReadThread[];
  /** Neither the document nor its suggestions are any different. There may be new comments all the same. */
  same: boolean;
}

/** What `now` becomes with `file` in its place. `own` is `now` saved as such a file and read again: what is
 *  the same in both wasn't changed by anybody, and stays as it is in `now`. `siteId` begins new ids. In steps,
 *  since it takes a while for a long document. */
export function* laterVersion(now: Reviewed, file: Reviewed, own: Reviewed | undefined, siteId: string): Generator<void, LaterVersion> {
  const ids = createIdGenerator(siteId);
  function* renamed({ doc, review }: Reviewed, ...was: Document[]): Generator<void, Reviewed> {
    const pairs: Pairs[] = [];
    for (const one of was) {
      pairs.push(pairsOf(one, doc));
      yield;
    }
    const names = new Renaming(pairs, doc, () => ids.next());
    const { suggestions, threads } = soundReview(review);
    const groups = new Map<string, string>();
    const group = (id: string): string => groups.get(id) ?? (groups.set(id, ids.next()), groups.get(id)!);
    const named = names.document();
    yield;
    return {
      doc: named,
      review: {
        ...review,
        suggestions: names.of(suggestions).map((s) => ({ ...s, id: ids.next(), ...(s.groupId ? { groupId: group(s.groupId) } : {}) })),
        threads: names.of(threads).map((t) => ({ ...t, id: ids.next(), comments: t.comments.map((c) => ({ ...c, id: ids.next() })) })),
      },
    };
  }
  const sound = (r: Reviewed): Reviewed => ({ ...r, doc: soundDocument(r.doc) });
  const back = own && (yield* renamed(sound(own), now.doc));
  // Both files number their parts from the beginning, so the same content has the same ids.
  const unchanged = own !== undefined && same(own.doc, file.doc);
  if (unchanged && same(own.review, file.review)) return { doc: now.doc, suggestions: now.review.suggestions, threads: placedIn(back!.doc, now.doc, readThreads(back!.review, back!.review)), same: true };
  const used = ({ doc, review }: Reviewed): Document => withoutLeftovers(doc, review.suggestions, true);
  const mended = sound(file);
  yield;
  let read = yield* renamed(mended, now.doc);
  const asItIs = unchanged || saysTheSame(used(now), used(read));
  yield;
  // What we wrote is closer to the file than the document is: the same went missing on the way.
  if (!asItIs && back) read = yield* renamed(mended, back.doc, now.doc);
  const merged = asItIs ? now.doc : soundDocument(back ? mergeFile(now.doc, back.doc, read.doc, read.review.suggestions) : read.doc);
  yield;
  const suggestions = suggestionsAfter(now, back, read, merged, (id) => id.startsWith(siteId));
  const doc = asItIs ? merged : withoutLeftovers(merged, suggestions, true);
  yield;
  return {
    doc, suggestions, threads: placedIn(read.doc, doc, readThreads(back?.review, read.review)),
    same: (asItIs || saysTheSame(used(now), doc)) && same(byId(now.review.suggestions), byId(suggestions)),
  };
}
/** Of a part that stays as it is in the document, the text may be another in the file: a page number, say. */
function placedIn(file: Document, doc: Document, read: readonly ReadThread[]): ReadThread[] {
  const threads = threadsIn(file, doc, read.map((t) => t.thread));
  return read.map((t, i) => ({ ...t, thread: threads[i]! }));
}
const byId = (all: readonly Suggestion[]): Suggestion[] => [...all].sort((a, b) => (a.id < b.id ? -1 : 1));

/** `later`, made from `was`, on top of `now`: `edits` were made in between. They are carried over like those
 *  of somebody who is offline while a version is restored (transformRestored.ts). */
export function onTopOf(later: LaterVersion, was: Reviewed, now: Reviewed, edits: readonly Op[]): LaterVersion {
  if (edits.length === 0 && same(was.review.suggestions, now.review.suggestions)) return later;
  const replaced = textsReplaced(was.doc, later.doc);
  const kept = textsKept(was.doc, later.doc, replaced);
  let { doc, suggestions, threads } = later;
  for (const op of transformOps(edits, [{ type: "setDocument", doc, replaced, kept }], "right")) {
    const done = tryApplyEdit(doc, op);
    if (!done) continue;
    doc = done.doc;
    suggestions = suggestions.map((s) => mapSuggestion(s, done.mapPosition));
    threads = threads.map((t) => ({ ...t, thread: mapThread(t.thread, done.mapPosition) }));
  }
  if (later.same) return { ...later, doc: now.doc, suggestions: now.review.suggestions, threads };
  // What was suggested meanwhile, typed on or decided, as far as its text is in the new version.
  const before = new Map(was.review.suggestions.map((s) => [s.id, s]));
  const present = new Set(now.review.suggestions.map((s) => s.id));
  const unchanged = new Set(later.suggestions.filter((s) => before.get(s.id) === s).map((s) => s.id));
  const follow = now.review.suggestions.filter((s) => s.kind !== "structural" && (unchanged.has(s.id) || !before.has(s.id)));
  const rest = suggestions.filter((s) => !unchanged.has(s.id) || (s.kind === "structural" && present.has(s.id)));
  return { ...later, doc, suggestions: [...rest, ...suggestionsIn(now.doc, doc, follow)], threads };
}
/** The comments of `now` in the new version, and those that the file adds. `gone` were deleted here. */
export function commentsIn(later: LaterVersion, now: Reviewed, gone: readonly Comment[]): CommentThread[] {
  return withRead(threadsIn(now.doc, later.doc, now.review.threads), later.threads, gone);
}
