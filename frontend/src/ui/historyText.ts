// What the history says, and of which rows it consists. Without anything that draws it.

import type { EditAmounts, Sitting, SittingPerson } from "@cw/shared";
import { sameDay, type Times } from "./when";
import { say } from "../texts/en/history";
import { formatNumber } from "../texts/texts";

/** Somebody without one is a service. Some servers call them "Unknown". */
export const hasName = (p: Pick<SittingPerson, "firstName" | "lastName">): boolean => !["", "Unknown"].includes(`${p.firstName} ${p.lastName}`.trim());

export const personName = (p: Pick<SittingPerson, "firstName" | "lastName">): string => hasName(p) ? `${p.firstName} ${p.lastName}`.trim() : say("history.unknown");

/** "Ada Lovelace", "Ada and Bob", "Ada, Bob and 2 others". */
export function namesOf(people: readonly SittingPerson[]): string {
  if (people.length < 2) return people.map(personName).join("");
  const firsts = people.map((p) => p.firstName.trim() || personName(p));
  const [a, b] = people.map((p, i) => (firsts.indexOf(firsts[i]!) !== firsts.lastIndexOf(firsts[i]!) ? personName(p) : firsts[i]!)) as [string, string];
  const more = people.length - 2;
  return more === 0 ? say("history.namesTwo", { a, b }) : say("history.namesMore", { a, b, n: more });
}

/** What a row is called: who it was, or what became of the document. */
export const headOf = (s: Sitting): string =>
  s.whole === "restored" ? (s.name ? say("history.restoredNamed", { name: s.name }) : say("history.restoredEarlier"))
  : s.whole === "file" ? say("history.replacedWithFile")
  : s.whole ? say("history.replacedWhole")
  : namesOf(s.people);

/** A single edit. Older servers don't tell what it did. */
export function editText(a: EditAmounts | undefined): string {
  const of = (n: number): { n: number; count: string } => ({ n, count: formatNumber(n) });
  if (a?.written) return say(a.suggested === a.written ? "history.charactersSuggested" : "history.charactersWritten", of(a.written));
  return a?.deleted ? say("history.charactersDeleted", of(a.deleted)) : say("history.edited");
}

/** With two figures at most: it is an estimate, and shouldn't look like more. */
function about(n: number): number {
  const unit = 10 ** Math.max(0, Math.floor(Math.log10(n)) - 1);
  return Math.round(n / unit) * unit;
}

/** "about 240 words written, 30 deleted", or "3 changes" if it was less than a word. `perWord`: how
 *  many characters there are to a word in this document, as that isn't the same in every language. */
export function amountOf(s: Sitting, perWord: number): string {
  const [written, deleted] = [s.written, s.deleted].map((n) => about(Math.round((n ?? 0) / perWord))) as [number, number];
  const suggested = !!s.suggested && s.suggested === s.written;
  const said = { n: written || deleted, count: formatNumber(written || deleted) };
  if (written > 0 && deleted > 0) return say(suggested ? "history.wordsSuggestedAndDeleted" : "history.wordsWrittenAndDeleted", { ...said, deleted: formatNumber(deleted) });
  if (written > 0) return say(suggested ? "history.wordsSuggested" : "history.wordsWritten", said);
  if (deleted > 0) return say("history.wordsDeleted", said);
  return suggested ? say("history.suggestedChanges") : say("history.changes", { n: s.edits, count: formatNumber(s.edits) });
}

export interface Shown {
  start: number;
  end: number;
}

/** A time by somebody else's clock, or what another program said it was: not later than now, and one that can be written. */
export const saneTime = (t: number, now: number): number => (Number.isFinite(t) ? Math.min(Math.max(t, 0), now) : now);

/** The times to show for these sittings, newest first. The log says in which order they were; the times
 *  are by the clocks of those who wrote, and a clock can be wrong. Nothing is later than now, and a day
 *  never comes back further down: what contradicts most of the others is put between its neighbours. */
export function shownTimes(sittings: readonly Pick<Sitting, "start" | "end">[], now: number): Shown[] {
  const ends = sittings.map((s) => saneTime(s.end, now));
  // The longest row of them that only goes back in time. Of two that contradict each other, the later:
  // rather somebody was offline than that a clock is fast. A time still to come is wrong in any case.
  const tails: number[] = [];
  const before: number[] = [];
  ends.forEach((t, i) => {
    if (t !== sittings[i]!.end) return;
    let [lo, hi] = [0, tails.length];
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (ends[tails[mid]!]! >= t) lo = mid + 1;
      else hi = mid;
    }
    before[i] = tails[lo - 1] ?? -1;
    tails[lo] = i;
  });
  const right = new Set<number>();
  for (let i = tails.at(-1) ?? -1; i >= 0; i = before[i]!) right.add(i);

  const older: number[] = [];
  for (let i = ends.length - 1, t = 0; i >= 0; i--) older[i] = t = right.has(i) ? ends[i]! : t;
  let newer = now;
  return sittings.map((s, i) => {
    const own = ends[i]!;
    const fits = (newer = Math.max(Math.min(own, newer), older[i]!));
    // On the day it has to be, its own time is as good as any, unless that is still to come.
    if (own !== s.end || !sameDay(fits, own)) return { start: fits, end: fits };
    return { start: Math.min(saneTime(s.start, now), own), end: own };
  });
}

/** "14:05 – 14:50", with the day it began on if that isn't the one it ended on, or with `day`. */
export function spanOf({ start, end }: Shown, times: Times, day = false): string {
  const [from, to] = [times.time(start), times.time(end)];
  if (!sameDay(start, end)) return `${times.date(start)}, ${from} – ${day ? `${times.date(end)}, ` : ""}${to}`;
  return `${day ? `${times.date(end)}, ` : ""}${from === to ? to : `${from} – ${to}`}`;
}

export interface Page {
  sittings: Sitting[];
  next: number | null;
}

/** The rows that are shown, after the first page was read again. Later pages stay as they are if
 *  they still go on where the first one ends. */
export function withFirst(shown: Page, first: Page): Page {
  if (first.next === null) return first;
  const at = shown.sittings.findIndex((s) => s.to === first.next! - 1);
  return at < 0 ? first : { sittings: [...first.sittings, ...shown.sittings.slice(at)], next: shown.next };
}

/** What is asked before a version is restored: only what holds for this document. */
export function restoreText(o: { suggestions: boolean; comments: boolean; others: readonly string[] }): string[] {
  const [who, more] = [o.others.slice(0, 3), o.others.length - 3];
  const [names, last] = [who.slice(0, -1).join(", "), who.at(-1) ?? ""];
  const others = more > 0 ? say("history.openForMore", { names: who.join(", "), n: more }) : who.length > 1 ? say("history.openForSeveral", { names, last }) : say("history.openForOne", { name: last });
  return [
    say("history.staysInHistory"),
    ...(o.suggestions ? [say("history.suggestionsWillBe")] : []),
    ...(o.comments ? [say("history.commentsStay")] : []),
    ...(o.others.length > 0 ? [others] : []),
  ];
}
