// The history as people read it: not one line for every edit, but one for what was done in one
// go. The server groups the log in pages; an editor on an older server does it itself.

import type { Op } from "./model/ops";

/** Who pauses for so long begins anew. By their own clock: those of two people are never compared. */
export const SITTING_GAP_MS = 10 * 60_000;
/** So many edits of others in between count as a pause too. It says how far the log has to be read
 *  on to be sure of where a sitting began. */
export const SITTING_REACH = 1_000;
/** People can take turns all day without a pause. From this length on a sitting is cut, where the
 *  number of an edit is a multiple of it: at the same place, wherever a page began. */
export const SITTING_MOST = 5_000;

/** How many characters an edit put in and took away, as far as it says so itself. */
export interface EditAmounts {
  written: number;
  /** How many of `written` were only suggested. */
  suggested: number;
  /** Null if something went whose length the edit doesn't tell, such as a paragraph as a whole. */
  deleted: number | null;
}

/** One entry of the log, as much as the history needs of it. */
export interface HistoryEdit {
  seq: number;
  userId: string | null;
  firstName: string;
  lastName: string;
  /** By the author's clock. */
  ts: number;
  /** Older servers don't tell. */
  amounts?: EditAmounts;
  /** All of the document was replaced: an earlier version, or a file. */
  whole?: boolean;
}

export interface SittingPerson {
  userId: string | null;
  firstName: string;
  lastName: string;
}

/** What one or more people did in one go: the edits `from` to `to`, and none of others in between. */
export interface Sitting {
  from: number;
  to: number;
  /** By the clocks of those who wrote it, so it can be later than now, or than the sitting after it. */
  start: number;
  end: number;
  edits: number;
  /** Who did the most first. */
  people: SittingPerson[];
  /** Left out if the edits don't tell. */
  written?: number;
  suggested?: number;
  deleted?: number;
  /** All of the document was replaced: by an earlier version (`name`, if that had one), by a Word file, or
   *  by something the log doesn't tell. */
  whole?: "restored" | "file" | "unknown";
  name?: string;
}

const letters = (text: string): number => [...text].length; // as Postgres counts them

/** The characters of all text in there, however deep. */
function textIn(x: unknown): number {
  if (Array.isArray(x)) return x.reduce((n: number, y) => n + textIn(y), 0);
  if (!x || typeof x !== "object") return 0;
  return Object.entries(x).reduce(
    (n, [k, v]) => n + (k === "runs" && Array.isArray(v) ? v.reduce((m: number, r: { text?: unknown }) => m + (typeof r?.text === "string" ? letters(r.text) : 0), 0) : 0) + textIn(v), 0);
}

/** The same in SQL: AMOUNTS in the server's ChangeStore. */
export function amountsOf(ops: readonly Op[]): EditAmounts {
  const sum: EditAmounts = { written: 0, suggested: 0, deleted: 0 };
  for (const op of ops) {
    switch (op.type) {
      case "insertText":
      case "insertRuns": {
        const n = op.type === "insertText" ? letters(op.text) : textIn({ runs: op.runs });
        sum.written += n;
        if (op.suggestion !== undefined) sum.suggested += n;
        break;
      }
      case "insertBlock":
      case "insertTableRow":
      case "insertTableColumn":
        if (!("moved" in op && op.moved === true)) sum.written += textIn(op);
        break;
      case "deleteRange":
        if (sum.deleted !== null) sum.deleted += Math.max(0, op.end - op.start);
        break;
      case "removeBlock":
      case "removeTableRow":
      case "removeTableColumn":
        if (!("moved" in op && op.moved === true)) sum.deleted = null;
        break;
    }
  }
  return sum;
}

const who = (e: HistoryEdit): string => e.userId ?? "";

/** Whether an edit goes on with what the same person did in the later one. */
const goesOn = (later: { seq: number; ts: number }, e: HistoryEdit): boolean =>
  Math.abs(later.ts - e.ts) < SITTING_GAP_MS && later.seq - e.seq <= SITTING_REACH;

/** The index of the oldest edit of the sitting whose newest one is at `first`. What several people
 *  did is one sitting if it overlaps in the log. Null if the edits don't reach far enough to tell. */
function oldestOf(edits: readonly HistoryEdit[], first: number, complete: boolean): number | null {
  if (edits[first]!.whole) return first;
  /** What each person is at, going back: `newest` is the index where it ended. */
  const runs = new Map<string, { newest: number; seq: number; ts: number }>();
  let end = first;
  let line = Infinity;
  const open = (): boolean => [...runs.values()].some((r) => r.newest <= end);
  for (let i = first; i < edits.length; i++) {
    const e = edits[i]!;
    if (e.whole || edits[end]!.seq - e.seq > SITTING_REACH || (i > end && !open())) return end;
    if (line === Infinity && i - first >= SITTING_MOST && (e.seq + 1) % SITTING_MOST === 0) line = i;
    const run = runs.get(who(e));
    if (!run || !goesOn(run, e)) {
      runs.set(who(e), { newest: i, seq: e.seq, ts: e.ts });
      continue;
    }
    run.seq = e.seq;
    run.ts = e.ts;
    if (run.newest > end) continue;
    if (i >= line) return line - 1;
    end = i;
  }
  return complete || !open() ? end : null;
}

/** From when to when. Of clocks that contradict each other, those that most of the edits agree with count. */
function timesOf(edits: readonly HistoryEdit[]): { start: number; end: number } {
  const last = new Map<string, { seq: number; ts: number; start: number; end: number; edits: number }>();
  const runs: { start: number; end: number; edits: number }[] = [];
  for (const e of edits) {
    let run = last.get(who(e));
    if (!run || !goesOn(run, e)) {
      run = { seq: e.seq, ts: e.ts, start: e.ts, end: e.ts, edits: 0 };
      last.set(who(e), run);
      runs.push(run);
    }
    Object.assign(run, { seq: e.seq, ts: e.ts, start: Math.min(run.start, e.ts), end: Math.max(run.end, e.ts), edits: run.edits + 1 });
  }
  const together: { start: number; end: number; edits: number }[] = [];
  for (const { start, end, edits: n } of runs.sort((a, b) => a.start - b.start)) {
    const before = together.at(-1);
    if (before && start - before.end < SITTING_GAP_MS) Object.assign(before, { end: Math.max(before.end, end), edits: before.edits + n });
    else together.push({ start, end, edits: n });
  }
  const { start, end } = together.reduce((a, b) => (b.edits > a.edits ? b : a));
  return { start, end };
}

function sittingOf(edits: readonly HistoryEdit[]): Sitting {
  const people = new Map<string, { person: SittingPerson; edits: number }>();
  let sum: EditAmounts | undefined = { written: 0, suggested: 0, deleted: 0 };
  for (const e of edits) {
    const p = people.get(who(e)) ?? { person: { userId: e.userId, firstName: e.firstName, lastName: e.lastName }, edits: 0 };
    p.edits++;
    people.set(who(e), p);
    const a = e.amounts;
    sum = sum && a && {
      written: sum.written + a.written,
      suggested: sum.suggested + a.suggested,
      deleted: sum.deleted === null || a.deleted === null ? null : sum.deleted + a.deleted,
    };
  }
  return {
    from: edits.at(-1)!.seq,
    to: edits[0]!.seq,
    ...timesOf(edits),
    edits: edits.length,
    people: [...people.values()].sort((a, b) => b.edits - a.edits).map((p) => p.person),
    ...(edits[0]!.whole ? { whole: "unknown" as const }
      : sum ? { written: sum.written, suggested: sum.suggested, ...(sum.deleted === null ? {} : { deleted: sum.deleted }) } : {}),
  };
}

/** The newest sittings in this part of the log (newest first), at most `limit`. `complete`: there is
 *  nothing older. Without that, only those are given that nothing older can still belong to. The
 *  next page is what lies before edit `next`; it begins there with a sitting of its own. */
export function sittingsOf(edits: readonly HistoryEdit[], limit: number, complete: boolean): { sittings: Sitting[]; next: number | null } {
  const sittings: Sitting[] = [];
  let i = 0;
  while (i < edits.length && sittings.length < limit) {
    const end = oldestOf(edits, i, complete);
    if (end === null) break;
    sittings.push(sittingOf(edits.slice(i, end + 1)));
    i = end + 1;
  }
  const from = sittings.at(-1)?.from ?? 0;
  return { sittings, next: from === 0 || (complete && i >= edits.length) ? null : from };
}
