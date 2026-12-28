// The comments and suggestions of a document that a file takes the place of.

import type { Document, Paragraph } from "../model/document";
import type { Op } from "../model/ops";
import { textOfRuns } from "../model/text";
import { userDisplayName } from "../change";
import { stretchesIn } from "../kept";
import { applyEdit } from "../replay";
import type { Comment, CommentThread, ReviewLayer, Suggestion } from "../review/model";
import { mapThread } from "../review/places";
import { isCollapsedAnchor, rangesOf } from "../review/model";
import { withRanges } from "../review/rebase";
import { blocksIn } from "./pair";
import { same } from "./merge";

const words = (runs: readonly { text: string }[]): string => runs.map((r) => r.text).join("").trim();
/** Our own files say the second, Word leaves it out when it saves. */
const minute = (at: number): number => Math.floor(at / 60_000);
/** All that a Word file says about who did something and when: a name, and the minute. */
const signed = (x: Pick<Comment, "author" | "createdAt">): string => JSON.stringify([userDisplayName(x.author).replace(/\s+/g, " "), minute(x.createdAt)]);

/** Which of `known` each of `read` is: the first with the same key that is still free. */
function recognized<T extends object, K extends object>(read: readonly T[], known: readonly K[], ...keys: { of: (x: T) => string | undefined; for: (x: K) => string | undefined; single?: true }[]): Map<T, K> {
  const found = new Map<T, K>();
  const taken = new Set<K>();
  for (const key of keys) {
    const group = <X extends object>(all: readonly X[], of: (x: X) => string | undefined): Map<string, X[]> => {
      const by = new Map<string, X[]>();
      for (const x of all) {
        const k = of(x);
        if (k !== undefined) by.set(k, [...(by.get(k) ?? []), x]);
      }
      return by;
    };
    const free = group(known.filter((x) => !taken.has(x)), key.for);
    for (const [k, all] of group(read.filter((x) => !found.has(x)), key.of)) {
      const there = free.get(k) ?? [];
      if (key.single && (all.length !== 1 || there.length !== 1)) continue;
      for (const x of all) {
        const y = there.shift();
        if (y) found.set(x, y), taken.add(y);
      }
    }
  }
  return found;
}

// ---- suggestions ----------------------------------------------------------------------------

const textIn = (texts: ReadonlyMap<string, string>, s: Suggestion): string =>
  rangesOf(s).map(({ start, end }) => (start.blockId === end.blockId ? texts.get(start.blockId)?.slice(start.offset, end.offset) : `${start.blockId} ${end.blockId}`)).join("");
export const textsOf = (doc: Document): Map<string, string> => new Map([...blocksIn(doc)].flatMap((b) => (b.kind === "paragraph" ? [[b.id, textOfRuns(b.runs)]] : [])));

interface Read {
  doc: Document;
  review: ReviewLayer;
}

function knownSuggestions(read: Read, now: Read): Map<Suggestion, Suggestion> {
  const [a, b] = [textsOf(read.doc), textsOf(now.doc)];
  const kind = (s: Suggestion): string => `${s.kind} ${s.structural?.op.type ?? ""} ${signed(s)}`;
  return recognized(read.review.suggestions, now.review.suggestions,
    { of: (s) => `${kind(s)} ${JSON.stringify(s.anchor)}`, for: (s) => `${kind(s)} ${JSON.stringify(s.anchor)}` },
    { of: (s) => `${kind(s)} ${textIn(a, s)}`, for: (s) => `${kind(s)} ${textIn(b, s)}` },
    { of: kind, for: kind, single: true });
}

/** Those of the file. One that the document has too stays as it is there, or is the same one with
 *  what the file says of it. One that got lost on the way to the file stays with its text. `isNew`: ids that
 *  aren't from the document. */
export function suggestionsAfter(now: Read, own: Read | undefined, file: Read, doc: Document, isNew: (id: string) => boolean): Suggestion[] {
  const known = knownSuggestions(file, now);
  const back = own ? new Map([...knownSuggestions(own, now)].map(([s, mine]) => [mine, s])) : new Map<Suggestion, Suggestion>();
  const groups = new Map([...known].flatMap(([s, mine]) => (s.groupId && mine.groupId ? [[s.groupId, mine.groupId]] : [])));
  const [was, is] = [textsOf(now.doc), textsOf(doc)];
  const untouched = (s: Suggestion): boolean => !s.structural && rangesOf(s).every((r) => [r.start, r.end].every(({ blockId }) => was.has(blockId) && was.get(blockId) === is.get(blockId)));
  // Of what a suggestion would put in, only the document can tell the ids.
  const said = ({ id: _, groupId: __, ...s }: Suggestion): string => JSON.stringify({ ...s, createdAt: minute(s.createdAt) }, (_key, v: unknown) => (typeof v === "string" && isNew(v) ? "" : v));
  const lost = own ? now.review.suggestions.filter((s) => !back.has(s) && untouched(s)) : [];
  const unchanged = (s: Suggestion): Suggestion | undefined => {
    const mine = known.get(s);
    const read = mine && back.get(mine);
    return mine && read && said(read) === said(s) && (same(read.anchor, mine.anchor) || untouched(mine)) ? mine : undefined;
  };
  const theirs = file.review.suggestions.filter((s) => !lost.includes(known.get(s)!));
  const changed = new Map(suggestionsIn(file.doc, doc, theirs.filter((s) => !unchanged(s))).map((s) => [s.id, s]));
  return [
    ...lost,
    ...theirs.flatMap((read): Suggestion[] => {
      const mine = known.get(read);
      const s = changed.get(read.id);
      if (!s) return unchanged(read) ? [mine!] : [];
      return [{ ...s, ...(mine ? { id: mine.id, author: mine.author, createdAt: mine.createdAt } : {}), ...(s.groupId ? { groupId: groups.get(s.groupId) ?? s.groupId } : {}) }];
    }),
  ];
}

/** Suggestions about the text of `before` where that is in `after`, without those whose text isn't. */
export function suggestionsIn(before: Document, after: Document, suggestions: readonly Suggestion[]): Suggestion[] {
  const about = suggestions.map((s) => (s.kind === "structural" ? [] : rangesOf(s)));
  const placed = threadsIn(before, after, about.flat().map((anchor): CommentThread => ({ id: "", anchor, status: "open", comments: [] }))).map((t) => t.anchor);
  return suggestions.map((s, i) => (about[i]!.length > 0 ? withRanges(s, placed.splice(0, about[i]!.length)) : s)).filter((s) => s.kind === "structural" || !isCollapsedAnchor(s.anchor));
}

// ---- comments -------------------------------------------------------------------------------

/** A comment thread of the file. `moved`: Word has it at another place than the document had when it gave it away. */
export interface ReadThread {
  thread: CommentThread;
  moved: boolean;
}

const commentKeys = [
  { of: (c: Comment) => `${signed(c)} ${words(c.body)}`, for: (c: Comment) => `${signed(c)} ${words(c.body)}` },
  // Its text was changed, here or there.
  { of: (c: Comment) => (c.createdAt > 0 ? signed(c) : undefined), for: (c: Comment) => (c.createdAt > 0 ? signed(c) : undefined), single: true as const },
];
const commentsOf = (threads: readonly CommentThread[]): Comment[] => threads.flatMap((t) => t.comments);

export function readThreads(own: ReviewLayer | undefined, file: ReviewLayer): ReadThread[] {
  const known = recognized(commentsOf(file.threads), commentsOf(own?.threads ?? []), ...commentKeys);
  const places = new Map(own?.threads.map((t) => [t.comments[0], t.anchor]));
  return file.threads.map((thread) => {
    const was = places.get(known.get(thread.comments[0]!));
    return { thread, moved: was !== undefined && !same(was, thread.anchor) };
  });
}

/** `threads` with those of the file that aren't there yet. One that is there gets the replies it
 *  lacks, and its place in the file if somebody moved it. What was deleted here (`gone`) stays so. */
export function withRead(threads: readonly CommentThread[], read: readonly ReadThread[], gone: readonly Comment[]): CommentThread[] {
  const homes = new Map(threads.flatMap((t) => t.comments.map((c) => [c, t] as const)));
  const known = recognized(commentsOf(read.map((r) => r.thread)), [...homes.keys(), ...gone], ...commentKeys);
  const out = new Map(threads.map((t) => [t.id, t]));
  for (const { thread, moved } of read) {
    const added = thread.comments.filter((c) => !known.has(c));
    const home = thread.comments.map((c) => homes.get(known.get(c)!)).find((t) => t !== undefined);
    if (!home) {
      if (added.length > 0) out.set(thread.id, { ...thread, comments: added });
      continue;
    }
    const { lost, ...now } = out.get(home.id)!;
    const [first, ...replies] = [...now.comments, ...added];
    out.set(home.id, {
      ...now, ...(moved ? { anchor: thread.anchor } : lost ? { lost } : {}),
      comments: added.length > 0 ? [first!, ...replies.sort((a, b) => a.createdAt - b.createdAt)] : now.comments,
    });
  }
  return [...out.values()];
}

/** The threads of `before` in `after`, which has its paragraphs by the same ids. Where the words are gone,
 *  they are where an edit that took those away would have left them, and know what they were about. */
export function threadsIn(before: Document, after: Document, threads: readonly CommentThread[]): CommentThread[] {
  const wanted = new Set(threads.flatMap(({ anchor }) => [anchor.start.blockId, anchor.end.blockId]));
  if (wanted.size === 0) return [...threads];
  const now = new Map([...blocksIn(after)].map((b) => [b.id, b.kind === "paragraph" ? textOfRuns(b.runs) : ""]));
  const flat = [...blocksIn(before)].filter((b) => now.has(b.id) || wanted.has(b.id)).map((b): Paragraph => ({
    kind: "paragraph", id: b.id, revision: 0, runs: b.kind === "paragraph" ? b.runs : [], style: {} as Paragraph["style"],
  }));
  if (!flat.some((p) => now.has(p.id)) && now.size > 0) flat.push({ kind: "paragraph", id: [...now.keys()][0]!, revision: 0, runs: [], style: {} as Paragraph["style"] });
  let [doc, out] = [{ ...before, blocks: flat } as Document, [...threads]];
  const edit = (op: Op): void => {
    const done = applyEdit(doc, op);
    doc = done.doc;
    out = out.map((t) => mapThread(t, done.mapPosition));
  };
  const left = { cells: 20_000_000 };
  for (const p of flat) {
    if (!wanted.has(p.id)) continue;
    const [was, is] = [textOfRuns(p.runs), now.get(p.id)];
    if (is === undefined) {
      edit({ type: "removeBlock", blockId: p.id });
      continue;
    }
    if (is === was) continue;
    // From the end, so that offsets further up stay what they are.
    let [wasTo, isTo] = [was.length, is.length];
    for (const s of [...stretchesIn(was, is, left).reverse(), { was: 0, is: 0, length: 0 }]) {
      const [from, at] = [s.was + s.length, s.is + s.length];
      if (from < wasTo) edit({ type: "deleteRange", blockId: p.id, start: from, end: wasTo });
      if (at < isTo) edit({ type: "insertText", at: { blockId: p.id, offset: from }, text: is.slice(at, isTo) });
      [wasTo, isTo] = [s.was, s.is];
    }
  }
  return out;
}
