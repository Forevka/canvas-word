import { describe, expect, it } from "vitest";
import type { Op } from "./model/ops";
import { amountsOf, SITTING_GAP_MS, SITTING_MOST, SITTING_REACH, sittingsOf, type HistoryEdit, type Sitting } from "./sittings";

const MIN = 60_000;
const NOON = Date.UTC(2026, 11, 22, 12);

/** "a0 b3 a5": who, and at which minute. The log from its beginning. */
const log = (text: string): HistoryEdit[] =>
  text.split(" ").map((e, seq) => {
    const [, name, minute, whole] = /^([a-z])(-?[\d.]+)(!?)$/.exec(e)!;
    return { seq, userId: name!, firstName: name!.toUpperCase(), lastName: "", ts: NOON + Number(minute) * MIN, amounts: { written: 1, suggested: 0, deleted: 0 }, ...(whole ? { whole: true } : {}) };
  });
const all = (edits: HistoryEdit[]): Sitting[] => sittingsOf([...edits].reverse(), Infinity, true).sittings;
/** "ab 0-5": who, and which edits, the newest row first. */
const rows = (text: string): string[] => all(log(text)).map((s) => `${s.people.map((p) => p.userId).sort().join("")} ${s.from}-${s.to}`);

describe("what was done in one go", () => {
  it("ends with a pause of ten minutes", () => {
    expect(SITTING_GAP_MS).toBe(10 * MIN);
    expect(rows("a0 a5 a14.9 a25")).toEqual(["a 3-3", "a 0-2"]);
  });

  it("is one row for people who write at once, and one each for those who come after each other", () => {
    expect(rows("a0 b1 a2 b3")).toEqual(["ab 0-3"]);
    expect(rows("a0 a1 b2 b3")).toEqual(["b 2-3", "a 0-1"]);
    // Ada and Cy never wrote at the same time, but both did while Bob did.
    expect(rows("a0 b1 a2 c3 b4 c5")).toEqual(["abc 0-5"]);
    // Cy's edit lies in the middle of what Ada did, however long ago Cy's clock says it was.
    expect(rows("a0 c-600 a2")).toEqual(["ac 0-2"]);
  });

  it("never compares the clocks of two people", () => {
    // Bob's clock is a day ahead.
    expect(rows("a0 b1441 a2 b1443")).toEqual(["ab 0-3"]);
    expect(rows("a0 a1 b0 b1")).toEqual(["b 2-3", "a 0-1"]);
  });

  it("takes its times from the clocks that most of it agrees with", () => {
    const [s] = all(log("a0 b1441 a2 b1443 a4 c3 a5 c9 a6"));
    expect([s!.start, s!.end]).toEqual([NOON, NOON + 9 * MIN]);
  });

  it("is cut by a version that takes the place of everything", () => {
    expect(rows("a0 a1 b2! a3 a4")).toEqual(["a 3-4", "b 2-2", "a 0-1"]);
    expect(all(log("a0 a1!"))[0]).toMatchObject({ whole: "unknown" });
    expect(all(log("a0 a1!"))[0]).not.toHaveProperty("written");
  });

  it("names those who did the most first", () => {
    expect(all(log("a0 b1 b2 b3 a4"))[0]!.people.map((p) => p.userId)).toEqual(["b", "a"]);
  });

  it("adds up what was written, and leaves out what isn't told", () => {
    const edits = log("a0 a1 a2");
    edits[1]!.amounts = { written: 10, suggested: 10, deleted: 7 };
    expect(all(edits)[0]).toMatchObject({ edits: 3, written: 12, suggested: 10, deleted: 7 });
    edits[2]!.amounts = { written: 1, suggested: 0, deleted: null };
    expect(all(edits)[0]).toMatchObject({ written: 12 });
    expect(all(edits)[0]).not.toHaveProperty("deleted");
    delete edits[0]!.amounts; // an older server
    expect(all(edits)[0]).not.toHaveProperty("written");
  });
});

describe("pages of the history", () => {
  /** A log of several people with pauses, always the same. */
  const long = (n: number, people: number, pause: number): HistoryEdit[] => {
    let seed = 7;
    const random = (): number => (seed = (seed * 48271) % 2147483647) / 2147483647;
    let t = 0;
    return Array.from({ length: n }, (_, seq) => {
      t += random() < pause ? 12 * MIN * random() * 3 : 2_000;
      const userId = `u${Math.floor(random() ** 3 * people)}`;
      return { seq, userId, firstName: userId, lastName: "", ts: NOON + t + (userId === "u1" ? 400 * MIN : 0), ...(random() < 0.002 ? { whole: true } : {}) };
    });
  };

  it("end with a whole sitting and go on with the next, as if it had been one page", () => {
    for (const edits of [long(6_000, 4, 0.05), long(6_000, 1, 0.02), long(3_000, 9, 0.3)]) {
      const newest = [...edits].reverse();
      const want = sittingsOf(newest, Infinity, true).sittings;
      expect(want.length).toBeGreaterThan(20);
      // Without gaps, and nothing twice.
      expect(want[0]!.to).toBe(edits.length - 1);
      want.forEach((s, i) => expect(s.to + 1).toBe(want[i - 1]?.from ?? edits.length));
      expect(want.at(-1)!.from).toBe(0);
      const got: Sitting[] = [];
      for (let before: number | null = edits.length; before !== null; ) {
        const page = sittingsOf(newest.filter((e) => e.seq < before!), 7, true);
        got.push(...page.sittings);
        before = page.next;
      }
      expect(got).toEqual(want);
    }
  });

  it("say nothing of a sitting that older edits may belong to", () => {
    const newest = log("a0 a60 a61 b62").reverse();
    expect(sittingsOf(newest.slice(0, 2), 9, false)).toEqual({ sittings: [], next: null }); // Bob may have begun before Ada
    const some = log("b0 a0 a60 b61").reverse();
    expect(sittingsOf(some.slice(0, 3), 9, false).sittings).toEqual([]);
    expect(sittingsOf(some, 9, false).sittings).toMatchObject([{ from: 3 }, { from: 2 }]);
    expect(sittingsOf(some, 9, true)).toMatchObject({ sittings: [{ from: 3 }, { from: 2 }, { from: 1 }, { from: 0 }], next: null });
  });

  it("need no more of the log than so many edits of others to be sure", () => {
    const others = Array.from({ length: SITTING_REACH + 2 }, (_, i): HistoryEdit => ({ seq: 900 + i, userId: "b", firstName: "", lastName: "", ts: NOON + i * 11 * MIN }));
    const ada: HistoryEdit = { seq: 900 + others.length, userId: "a", firstName: "", lastName: "", ts: NOON };
    const { sittings, next } = sittingsOf([ada, ...others.reverse()], 1, false);
    expect(sittings).toMatchObject([{ from: ada.seq, to: ada.seq }]);
    expect(next).toBe(ada.seq);
  });

  it("cut a sitting without an end at the same places, wherever a page began", () => {
    // Two people take turns all day, and the next one too.
    const edits = Array.from({ length: 23_456 }, (_, seq): HistoryEdit => ({ seq, userId: seq % 2 ? "a" : "b", firstName: "", lastName: "", ts: NOON + seq * 5_000 }));
    const cuts = (n: number): number[] => sittingsOf(edits.slice(0, n).reverse(), Infinity, true).sittings.map((s) => s.from);
    expect(cuts(23_456)).toEqual([15_000, 10_000, 5_000, 0]);
    expect(cuts(20_100)).toEqual([15_000, 10_000, 5_000, 0]);
    expect(cuts(20_001)).toEqual([15_000, 10_000, 5_000, 0]);
    expect(cuts(9_999)).toEqual([0]);
    // So much of it is enough to give a row, whoever takes turns.
    const read = 2 * SITTING_MOST + SITTING_REACH;
    expect(sittingsOf(edits.slice(-read).reverse(), 9, false).sittings.length).toBeGreaterThan(0);
  });
});

describe("how much an edit wrote and deleted", () => {
  const at = { blockId: "p", offset: 0 };
  const style = {} as never;
  const p = (text: string) => ({ kind: "paragraph" as const, id: "x", revision: 0, runs: [{ text, style }], style });
  const cell = (text: string) => ({ id: "c", blocks: [p(text)] });
  it.each<[string, unknown[], object]>([
    ["text", [{ type: "insertText", at, text: "h\u{1f600}y" }], { written: 3, suggested: 0, deleted: 0 }],
    ["runs", [{ type: "insertRuns", at, runs: [{ text: "ab", style }, { text: "c", style }] }], { written: 3, suggested: 0, deleted: 0 }],
    ["suggested text", [{ type: "insertText", at, text: "abc", suggestion: "s" }, { type: "insertText", at, text: "d" }], { written: 4, suggested: 3, deleted: 0 }],
    ["a paragraph", [{ type: "insertBlock", index: 0, block: p("abcd") }], { written: 4, suggested: 0, deleted: 0 }],
    ["a table", [{ type: "insertBlock", index: 0, block: { kind: "table", id: "t", rows: [{ cells: [cell("ab"), cell("c")] }] } }], { written: 3, suggested: 0, deleted: 0 }],
    ["a row", [{ type: "insertTableRow", tableId: "t", rowIndex: 0, row: { cells: [cell("ab")] } }], { written: 2, suggested: 0, deleted: 0 }],
    ["a deletion", [{ type: "deleteRange", blockId: "p", start: 2, end: 9 }], { written: 0, suggested: 0, deleted: 7 }],
    ["a paragraph taken away", [{ type: "deleteRange", blockId: "p", start: 2, end: 9 }, { type: "removeBlock", blockId: "p" }], { written: 0, suggested: 0, deleted: null }],
    ["a move", [{ type: "insertBlock", index: 0, block: p("abcd"), moved: true }, { type: "removeBlock", blockId: "p", moved: true }], { written: 0, suggested: 0, deleted: 0 }],
    ["a new look", [{ type: "setRuns", blockId: "p", runs: [{ text: "abc", style }] }], { written: 0, suggested: 0, deleted: 0 }],
  ])("%s", (_, ops, want) => expect(amountsOf(ops as Op[])).toEqual(want));
});
