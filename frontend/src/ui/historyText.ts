// What the history says, and of which rows it consists. Without anything that draws it.

import type { EditAmounts, Sitting, SittingPerson } from "@cw/shared";
import { sameDay, type Times } from "./when";

export const personName = (p: Pick<SittingPerson, "firstName" | "lastName">): string => `${p.firstName} ${p.lastName}`.trim() || "Unknown";

/** "Ada Lovelace", "Ada and Bob", "Ada, Bob and 2 others". */
export function namesOf(people: readonly SittingPerson[]): string {
  if (people.length < 2) return people.map(personName).join("");
  const firsts = people.map((p) => p.firstName.trim() || personName(p));
  const [a, b] = people.map((p, i) => (firsts.indexOf(firsts[i]!) !== firsts.lastIndexOf(firsts[i]!) ? personName(p) : firsts[i]!)) as [string, string];
  const more = people.length - 2;
  return more === 0 ? `${a} and ${b}` : `${a}, ${b} and ${more} other${more === 1 ? "" : "s"}`;
}

/** What a row is called: who it was, or what became of the document. */
export const headOf = (s: Sitting): string =>
  s.whole === "restored" ? (s.name ? `Restored \u201c${s.name}\u201d` : "Restored an earlier version")
  : s.whole === "file" ? "Replaced with a Word file"
  : s.whole ? "Replaced the whole document"
  : namesOf(s.people);

/** A single edit. Older servers don't tell what it did. */
export function editText(a: EditAmounts | undefined): string {
  const characters = (n: number): string => `${n.toLocaleString("en-US")} character${n === 1 ? "" : "s"}`;
  if (a?.written) return `${characters(a.written)} ${a.suggested === a.written ? "suggested" : "written"}`;
  return a?.deleted ? `${characters(a.deleted)} deleted` : "edited";
}

/** With two figures at most: it is an estimate, and shouldn't look like more. */
function about(n: number): string {
  const unit = 10 ** Math.max(0, Math.floor(Math.log10(n)) - 1);
  return (Math.round(n / unit) * unit).toLocaleString("en-US");
}

/** "about 240 words written, 30 deleted", or "3 changes" if it was less than a word. `perWord`: how
 *  many characters there are to a word in this document, as that isn't the same in every language. */
export function amountOf(s: Sitting, perWord: number): string {
  const [written, deleted] = [s.written, s.deleted].map((n) => Math.round((n ?? 0) / perWord)) as [number, number];
  const suggested = !!s.suggested && s.suggested === s.written;
  const words = (n: number): string => `${about(n)} word${n === 1 ? "" : "s"}`;
  const said = [
    ...(written > 0 ? [`${words(written)} ${suggested ? "suggested" : "written"}`] : []),
    ...(deleted > 0 ? [`${written > 0 ? about(deleted) : words(deleted)} deleted`] : []),
  ];
  if (said.length > 0) return `about ${said.join(", ")}`;
  return suggested ? "suggested changes" : s.edits === 1 ? "1 change" : `${s.edits.toLocaleString("en-US")} changes`;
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
  const others = more > 0 ? `${who.join(", ")} and ${more} other${more === 1 ? "" : "s"} have` : who.length > 1 ? `${who.slice(0, -1).join(", ")} and ${who.at(-1)} have` : `${who[0]} has`;
  return [
    "The document as it is now stays in the history, and you can go back to it.",
    ...(o.suggestions ? ["Suggestions made since then go, and those that were open then are open again."] : []),
    ...(o.comments ? ["Comments stay, also those on words that this version doesn't have."] : []),
    ...(o.others.length > 0 ? [`${others} the document open. It changes for them too.`] : []),
  ];
}
