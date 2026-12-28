// The comments and suggestions of a document that a file takes the place of.

import type { Block, CharStyle, Document, Paragraph, ParaStyle } from "../model/document";
import type { MapPosition, Op } from "../model/ops";
import { textOfRuns } from "../model/text";
import { userDisplayName } from "../change";
import { stretchesIn, type Stretch } from "../kept";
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
const nameOf = (x: Pick<Comment, "author">): string => userDisplayName(x.author).replace(/\s+/g, " ");
/** All that a Word file says about who did something and when: a name, and the minute. */
const signed = (x: Pick<Comment, "author" | "createdAt">): string => JSON.stringify([nameOf(x), minute(x.createdAt)]);

/** The only one of these from the same time in another time zone. */
function elsewhere<X>(at: number, all: ReadonlyMap<string, X[]>): X | undefined {
  const found: X[] = [];
  for (let by = -14 * 60; by <= 14 * 60 && found.length < 2; by += 15) found.push(...(all.get(String(minute(at) + by)) ?? []).slice(0, 2));
  return found.length === 1 ? found[0] : undefined;
}

/** Which of `known` each of `read` is: the first with the same key that is still free. `single`: only if it is
 *  the only one. `zone`: that too, and one of them says the time in UTC and the other that of where somebody was. */
function recognized<T extends { createdAt: number }, K extends { createdAt: number }>(read: readonly T[], known: readonly K[], ...keys: { of: (x: T) => string | undefined; for: (x: K) => string | undefined; single?: true; zone?: true }[]): Map<T, K> {
  const found = new Map<T, K>();
  const taken = new Set<K>();
  for (const key of keys) {
    const group = <X extends object>(all: readonly X[], of: (x: X) => string | undefined): Map<string, X[]> => {
      const by = new Map<string, X[]>();
      for (const x of all) {
        const k = of(x);
        if (k === undefined) continue;
        const same = by.get(k);
        if (same) same.push(x);
        else by.set(k, [x]);
      }
      return by;
    };
    const free = group(known.filter((x) => !taken.has(x)), key.for);
    for (const [k, all] of group(read.filter((x) => !found.has(x)), key.of)) {
      const there = free.get(k) ?? [];
      if (key.single && (all.length !== 1 || there.length !== 1)) continue;
      if (key.zone) {
        const time = (x: T | K): string | undefined => (x.createdAt > 0 ? String(minute(x.createdAt)) : undefined);
        const [theirs, mine] = [group(all, time), group(there, time)];
        for (const x of all) {
          const y = x.createdAt > 0 ? elsewhere(x.createdAt, mine) : undefined;
          if (y && elsewhere(y.createdAt, theirs) === x) (found.set(x, y), taken.add(y));
        }
        continue;
      }
      all.slice(0, there.length).forEach((x, i) => (found.set(x, there[i]!), taken.add(there[i]!)));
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
  const what = (s: Suggestion): string => `${s.kind} ${s.structural?.op.type ?? ""}`;
  const kind = (s: Suggestion): string => `${what(s)} ${signed(s)}`;
  const anytime = (texts: ReadonlyMap<string, string>, s: Suggestion): string => `${what(s)} ${nameOf(s)} ${textIn(texts, s)} ${JSON.stringify(s.anchor)}`;
  return recognized(read.review.suggestions, now.review.suggestions,
    { of: (s) => `${kind(s)} ${JSON.stringify(s.anchor)}`, for: (s) => `${kind(s)} ${JSON.stringify(s.anchor)}` },
    { of: (s) => `${kind(s)} ${textIn(a, s)}`, for: (s) => `${kind(s)} ${textIn(b, s)}` },
    { of: kind, for: kind, single: true },
    { of: (s) => anytime(a, s), for: (s) => anytime(b, s), zone: true });
}

/** Those of the file. One that the document has too stays as it is there, or is the same one with
 *  what the file says of it. One that got lost on the way to the file stays with its text. `isNew`: ids that
 *  aren't from the document. */
export function suggestionsAfter(now: Read, own: Read, file: Read, doc: Document, isNew: (id: string) => boolean): Suggestion[] {
  const known = knownSuggestions(file, now);
  const back = new Map([...knownSuggestions(own, now)].map(([s, mine]) => [mine, s]));
  const groups = new Map([...known].flatMap(([s, mine]) => (s.groupId && mine.groupId ? [[s.groupId, mine.groupId]] : [])));
  const [was, is] = [textsOf(now.doc), textsOf(doc)];
  const untouched = (s: Suggestion): boolean => !s.structural && rangesOf(s).every((r) => [r.start, r.end].every(({ blockId }) => was.has(blockId) && was.get(blockId) === is.get(blockId)));
  // Of what a suggestion would put in, only the document can tell the ids. When it was made is how it was found.
  const said = ({ id: _, groupId: __, createdAt: ___, ...s }: Suggestion): string => JSON.stringify(s, (_key, v: unknown) => (typeof v === "string" && isNew(v) ? "" : v));
  const lost = now.review.suggestions.filter((s) => !back.has(s) && untouched(s));
  const unchanged = (s: Suggestion): Suggestion | undefined => {
    const mine = known.get(s);
    const read = mine && back.get(mine);
    return mine && read && said(read) === said(s) && (same(read.anchor, mine.anchor) || untouched(mine)) ? mine : undefined;
  };
  const isLost = new Set(lost);
  const theirs = file.review.suggestions.filter((s) => !isLost.has(known.get(s)!));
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
  const about = suggestions.map((s) => (s.kind === "structural" ? [s.anchor] : rangesOf(s)));
  const placed = threadsIn(before, after, about.flat().map((anchor): CommentThread => ({ id: "", anchor, status: "open", comments: [] }))).map((t) => t.anchor);
  let from = 0;
  return suggestions.map((s, i) => {
    const ranges = placed.slice(from, (from += about[i]!.length));
    return s.kind === "structural" ? { ...s, anchor: ranges[0]! } : withRanges(s, ranges);
  }).filter((s) => s.kind === "structural" || !isCollapsedAnchor(s.anchor));
}

// ---- comments -------------------------------------------------------------------------------

/** A comment thread of the file. `moved`: Word has it at another place than the document had when it gave it away. */
export interface ReadThread {
  thread: CommentThread;
  moved: boolean;
}

/** Which of the comments that are `known` here those of the file are. Somebody can write the same in several places
 *  within a minute, so the place counts first. `gone` were deleted here, and nobody knows from where. */
function knownComments(read: readonly CommentThread[], known: readonly CommentThread[], gone: readonly Comment[] = []): Map<Comment, Comment> {
  const place = new Map([...read, ...known].flatMap(({ anchor: { start, end }, comments }) => comments.map((c) => [c, { paragraph: start.blockId, exact: JSON.stringify([start.blockId, start.offset, end.blockId, end.offset]) }] as const)));
  const text = (c: Comment): string => `${signed(c)} ${words(c.body)}`;
  /** Only for one at the same place, so not for `gone`: what somebody wrote anew would be lost if it was taken for
   *  another. To have one twice is better. */
  const anytime = (c: Comment): string => `${nameOf(c)} ${words(c.body)}`;
  /** For one whose text was changed, here or there. Without a time, a name alone says too little, and with the same
   *  words it can still be another one, unless it is at the same place. */
  const by = (c: Comment): string | undefined => (c.createdAt > 0 ? signed(c) : undefined);
  const key = (what: (c: Comment) => string | undefined, where?: "exact" | "paragraph") => {
    const of = (c: Comment): string | undefined => {
      const [said, at] = [what(c), where && place.get(c)?.[where]];
      return said === undefined || (where && at === undefined) ? undefined : `${said} ${at}`;
    };
    return { of, for: of };
  };
  return recognized(commentsOf(read), [...commentsOf(known), ...gone],
    key(text, "exact"), key(text, "paragraph"), key(by, "exact"), key((c) => by(c) && text(c)), key(by, "paragraph"), { ...key(by), single: true },
    { ...key(anytime, "exact"), zone: true });
}
const commentsOf = (threads: readonly CommentThread[]): Comment[] => threads.flatMap((t) => t.comments);

export function readThreads(own: ReviewLayer, file: ReviewLayer): ReadThread[] {
  const known = knownComments(file.threads, own.threads);
  const places = new Map(own.threads.map((t) => [t.comments[0], t.anchor]));
  return file.threads.map((thread) => {
    const was = places.get(known.get(thread.comments[0]!));
    return { thread, moved: was !== undefined && !same(was, thread.anchor) };
  });
}

/** `threads` with those of the file that aren't there yet. One that is there gets the replies it
 *  lacks, and its place in the file if somebody moved it. What was deleted here (`gone`) stays so. */
export function withRead(threads: readonly CommentThread[], read: readonly ReadThread[], gone: readonly Comment[]): CommentThread[] {
  const homes = new Map(threads.flatMap((t) => t.comments.map((c) => [c, t] as const)));
  const known = knownComments(read.map((r) => r.thread), threads, gone);
  const out = new Map(threads.map((t) => [t.id, t]));
  const replies = new Map<string, Comment[]>();
  for (const { thread, moved } of read) {
    const added = thread.comments.filter((c) => !known.has(c));
    const home = thread.comments.map((c) => homes.get(known.get(c)!)).find((t) => t !== undefined);
    if (!home) {
      if (added.length > 0) out.set(thread.id, { ...thread, comments: added });
      continue;
    }
    if (moved) {
      const { lost: _, ...now } = out.get(home.id)!;
      out.set(home.id, { ...now, anchor: thread.anchor });
    }
    const all = replies.get(home.id) ?? [];
    for (const c of added) all.push(c);
    if (all.length > 0) replies.set(home.id, all);
  }
  for (const [id, added] of replies) {
    const now = out.get(id)!;
    const [first, ...others] = [...now.comments, ...added];
    out.set(id, { ...now, comments: [first!, ...others.sort((a, b) => a.createdAt - b.createdAt)] });
  }
  return [...out.values()];
}

/** The threads of `before` in `after`, which has its paragraphs by the same ids. Where the words are gone,
 *  they are where an edit that took those away would have left them, and know what they were about.
 *  Only what a comment is at is looked at, once: a file can have thousands of them. */
export function threadsIn(before: Document, after: Document, threads: readonly CommentThread[]): CommentThread[] {
  const out = [...threads];
  /** The comments that begin or end in a paragraph. */
  const at = new Map<string, number[]>();
  threads.forEach(({ anchor }, i) => {
    for (const id of new Set([anchor.start.blockId, anchor.end.blockId])) {
      const all = at.get(id);
      if (all) all.push(i);
      else at.set(id, [i]);
    }
  });
  if (at.size === 0) return out;
  const said = (b: Block): string => (b.kind === "paragraph" ? textOfRuns(b.runs) : "");
  const now = new Map([...blocksIn(after)].map((b) => [b.id, said(b)]));
  const left = { cells: 20_000_000 };
  const gone: { id: string; text: string; next?: string }[] = [];
  let last: string | undefined;
  let waiting = 0; // those of `gone` behind which nothing that stays has come yet
  for (const b of blocksIn(before)) {
    const [here, is] = [at.get(b.id), now.get(b.id)];
    if (is !== undefined) {
      last = b.id;
      for (; waiting < gone.length; waiting++) gone[waiting]!.next = b.id;
      if (here && is !== said(b)) followText(b.id, said(b), stretchesIn(said(b), is, left), is, here, out);
    } else if (here) gone.push({ id: b.id, text: said(b) });
  }
  const other = last ?? now.keys().next().value;
  for (const { id, text, next = other } of gone) {
    const { mapPosition } = applyEdit(only([id, text], ...(next === undefined ? [] : [[next, ""] as const])), { type: "removeBlock", blockId: id });
    for (const i of at.get(id)!) out[i] = mapThread(out[i]!, mapPosition);
  }
  return out;
}

/** A document of nothing but these paragraphs. */
const only = (...paragraphs: (readonly [id: string, text: string])[]): Document => ({
  section: {},
  blocks: paragraphs.map(([id, text]): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: {} as CharStyle }], style: {} as ParaStyle })),
}) as Document;

/** Takes the comments `here` through what makes the paragraph's text `was` into `is`. Each end of one is touched by one
 *  of those changes at most. By the others it is only moved. */
function followText(id: string, was: string, stretches: readonly Stretch[], is: string, here: readonly number[], out: CommentThread[]): void {
  /** What is new between two stretches that stay, and by how much all changes up to it make the text longer. */
  const changes: { from: number; to: number; text: string; longer: number }[] = [];
  let [from, at] = [0, 0];
  for (const s of [...stretches, { was: was.length, is: is.length, length: 0 }]) {
    if (s.was > from || s.is > at) changes.push({ from, to: s.was, text: is.slice(at, s.is), longer: (changes.at(-1)?.longer ?? 0) + (s.is - at) - (s.was - from) });
    [from, at] = [s.was + s.length, s.is + s.length];
  }
  /** How many changes end before this place. */
  const before = (offset: number): number => {
    let [low, high] = [0, changes.length];
    while (low < high) {
      const middle = (low + high) >> 1;
      if (changes[middle]!.to < offset) low = middle + 1;
      else high = middle;
    }
    return low;
  };
  const longer = (n: number): number => changes[n - 1]?.longer ?? 0;
  const known = new Map<number, MapPosition[]>();
  const through = (n: number): MapPosition[] => {
    let mappers = known.get(n);
    if (!mappers) {
      const { from: start, to: end, text } = changes[n]!;
      const ops: Op[] = [
        ...(start < end ? [{ type: "deleteRange", blockId: id, start, end } as const] : []),
        ...(text !== "" ? [{ type: "insertText", at: { blockId: id, offset: start }, text } as const] : []),
      ];
      let doc = only([id, was]);
      mappers = ops.map((op) => {
        const done = applyEdit(doc, op);
        doc = done.doc;
        return done.mapPosition;
      });
      known.set(n, mappers);
    }
    return mappers;
  };
  for (const i of here) {
    let thread = out[i]!;
    const ends = (["start", "end"] as const).filter((side) => thread.anchor[side].blockId === id).map((side) => ({ side, n: before(thread.anchor[side].offset), offset: thread.anchor[side].offset }));
    const touched = [...new Set(ends.filter(({ n, offset }) => n < changes.length && changes[n]!.from <= offset).map(({ n }) => n))].sort((a, b) => b - a);
    for (const n of touched) for (const mapPosition of through(n)) thread = mapThread(thread, mapPosition);
    const anchor = { ...thread.anchor };
    for (const { side, n } of ends) {
      const counted = touched.filter((k) => k < n).reduce((sum, k) => sum + longer(k + 1) - longer(k), 0);
      const by = longer(n) - counted;
      if (by !== 0) anchor[side] = { ...anchor[side], offset: anchor[side].offset + by };
    }
    out[i] = same(anchor, thread.anchor) ? thread : { ...thread, anchor };
  }
}
