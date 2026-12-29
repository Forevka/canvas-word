import type { Sitting, SittingPerson } from "@cw/shared";
import { describe, expect, it } from "vitest";
import { amountOf, editText, headOf, namesOf, restoreText, saneTime, shownTimes, spanOf, withFirst, type Page } from "./historyText";
import { sameDay, timesIn } from "./when";

const at = (day: number, hour = 12, minute = 0): number => new Date(2026, 11, day, hour, minute).getTime();
const NOW = at(29, 16);
/** As the browser writes it: with a narrow space before PM. */
const plain = (s: string): string => s.replace(/[\u202f\u00a0]/g, " ");

describe("times of the history", () => {
  it("are in English, with the hours and the order of the browser's language", () => {
    const [de, us, sv] = ["de-DE", "en-US", "sv-SE"].map(timesIn) as [ReturnType<typeof timesIn>, ReturnType<typeof timesIn>, ReturnType<typeof timesIn>];
    expect(de.day(at(22, 14, 5), NOW)).toBe("Tuesday, 22 December 2026");
    expect(us.day(at(22, 14, 5), NOW)).toBe("Tuesday, December 22, 2026");
    expect([de.time(at(22, 14, 5)), plain(us.time(at(22, 14, 5))), sv.time(at(22, 0, 5))]).toEqual(["14:05", "2:05 PM", "00:05"]);
    expect(de.time(at(22, 4, 5), true)).toBe("04:05:00");
    expect(timesIn("ja-JP").date(at(22))).toBe("December 22, 2026");
  });

  it("say today and yesterday by the calendar, not by 24 hours", () => {
    const t = timesIn("en-GB");
    expect([at(29, 0, 1), at(28, 0, 1), at(27, 23, 59)].map((x) => t.day(x, NOW))).toEqual(["Today", "Yesterday", "Sunday, 27 December 2026"]);
    expect([at(29, 9), at(28, 9), at(3, 9)].map((x) => t.short(x, NOW))).toEqual(["09:00", "Yesterday, 09:00", "3 December 2026"]);
    expect(t.day(new Date(2025, 11, 31, 23).getTime(), new Date(2026, 0, 1, 1).getTime())).toBe("Yesterday");
  });

  it("are a span, or one time if it was short", () => {
    const t = timesIn("de-DE");
    expect(spanOf({ start: at(22, 14, 5), end: at(22, 14, 50) }, t)).toBe("14:05 – 14:50");
    expect(spanOf({ start: at(22, 14, 5), end: at(22, 14, 5) + 30_000 }, t)).toBe("14:05");
    expect(spanOf({ start: at(21, 23, 50), end: at(22, 0, 30) }, t)).toBe("21 December 2026, 23:50 – 00:30");
    expect(spanOf({ start: at(22, 14, 5), end: at(22, 14, 50) }, t, true)).toBe("22 December 2026, 14:05 – 14:50");
    expect(spanOf({ start: at(21, 23, 50), end: at(22, 0, 30) }, t, true)).toBe("21 December 2026, 23:50 – 22 December 2026, 00:30");
  });
});

describe("clocks that are wrong", () => {
  const show = (...ends: number[]): number[] => shownTimes(ends.map((end) => ({ start: end - 1000, end })), NOW).map((s) => s.end);

  it("never show a time later than now", () => {
    expect(show(at(31), at(29, 10))).toEqual([NOW, at(29, 10)]);
    expect(show(at(29, 10), at(400), at(28))).toEqual([at(29, 10), at(29, 10), at(28)]); // a clock a year ahead, further down
    expect(show(NaN, 1e300, at(28))).toEqual([NOW, NOW, at(28)]);
    expect(shownTimes([{ start: NaN, end: at(28) }], NOW)).toEqual([{ start: at(28), end: at(28) }]);
  });

  it("never give a time that can't be written", () => {
    const { date, time } = timesIn("de-DE");
    for (const t of [-9e15, 9e15, NaN]) expect(() => date(t)).toThrow(RangeError);
    expect([-9e15, -1, at(28), at(30), 9e15, NaN].map((t) => saneTime(t, NOW))).toEqual([0, 0, at(28), NOW, NOW, NOW]);
    expect(() => [-9e15, 9e15, NaN].map((t) => date(saneTime(t, NOW)) + time(saneTime(t, NOW), true))).not.toThrow();
  });

  it("move only their own row, to the day of its neighbours", () => {
    expect(show(at(29, 12), at(29, 11), at(-300), at(29, 10), at(28))).toEqual([at(29, 12), at(29, 11), at(29, 10), at(29, 10), at(28)]);
    expect(show(at(29, 12), at(27, 15), at(28, 9), at(27, 14), at(26))).toEqual([at(29, 12), at(28, 9), at(28, 9), at(27, 14), at(26)]);
  });

  it("keep their own time where it doesn't change the day", () => {
    // Written offline in the morning, and sent when others had written at noon.
    expect(show(at(29, 9), at(29, 12), at(28))).toEqual([at(29, 9), at(29, 12), at(28)]);
  });

  it("never make a day come back, whatever they say", () => {
    let seed = 11;
    const random = (): number => (seed = (seed * 48271) % 2147483647) / 2147483647;
    for (let round = 0; round < 300; round++) {
      const ends = Array.from({ length: 40 }, (_, i) => NOW - i * 5 * 3_600_000 + (random() < 0.3 ? (random() - 0.5) * 400 * 86_400_000 : 0));
      const shown = shownTimes(ends.map((end) => ({ start: end - random() * 3_600_000, end })), NOW);
      shown.forEach((s, i) => {
        expect(s.start).toBeLessThanOrEqual(s.end);
        expect(s.end).toBeLessThanOrEqual(NOW);
        const above = shown[i - 1];
        if (above) expect(s.end <= above.end || sameDay(s.end, above.end)).toBe(true);
      });
    }
  });
});

const person = (firstName: string, lastName = ""): SittingPerson => ({ userId: `${firstName}${lastName}`, firstName, lastName });
const sitting = (s: Partial<Sitting>): Sitting => ({ from: 0, to: 0, start: 0, end: 0, edits: 3, people: [], ...s });

describe("a row of the history", () => {
  it("names who it was", () => {
    const [ada, bob, cy, dee] = [person("Ada", "Lovelace"), person("Bob", "Ross"), person("Cy"), person("Dee")];
    expect([[ada], [ada, bob], [ada, bob, cy], [ada, bob, cy, dee]].map(namesOf)).toEqual(["Ada Lovelace", "Ada and Bob", "Ada, Bob and 1 other", "Ada, Bob and 2 others"]);
    expect(namesOf([ada, person("Ada", "King")])).toBe("Ada Lovelace and Ada King");
    expect(namesOf([{ userId: null, firstName: "", lastName: "" }])).toBe("Unknown");
  });

  it("says what became of the document", () => {
    const say = (s: Partial<Sitting>): string => headOf(sitting({ people: [person("Ada")], ...s }));
    expect([say({}), say({ whole: "restored", name: "Sent to the client" }), say({ whole: "restored" }), say({ whole: "file" }), say({ whole: "unknown" })])
      .toEqual(["Ada", "Restored “Sent to the client”", "Restored an earlier version", "Replaced with a Word file", "Replaced the whole document"]);
  });

  it("says what a single edit did, if the server tells", () => {
    const say = (written: number, suggested: number, deleted: number | null): string => editText({ written, suggested, deleted });
    expect([say(1, 0, 0), say(12, 12, 3), say(0, 0, 3), say(0, 0, null), editText(undefined)]).toEqual(["1 character written", "12 characters suggested", "3 characters deleted", "edited", "edited"]);
  });

  it("says about how much", () => {
    const say = (s: Partial<Sitting>, perWord = 6): string => amountOf(sitting(s), perWord);
    expect(say({ written: 1443, suggested: 0, deleted: 180 })).toBe("about 240 words written, 30 deleted");
    expect(say({ written: 12_345, suggested: 0, deleted: 0 })).toBe("about 2,100 words written");
    expect(say({ written: 6, suggested: 0 })).toBe("about 1 word written");
    expect(say({ written: 0, suggested: 0, deleted: 60 })).toBe("about 10 words deleted");
    expect(say({ written: 240, suggested: 0, deleted: 0 }, 1.1)).toBe("about 220 words written"); // Chinese
    expect(say({ written: 600, suggested: 600, deleted: 0 })).toBe("about 100 words suggested");
    expect(say({ written: 600, suggested: 60, deleted: 0 })).toBe("about 100 words written");
    expect(say({ written: 1, suggested: 1, deleted: 0 })).toBe("suggested changes");
    expect([say({ written: 2, suggested: 0, deleted: 1 }), say({ edits: 1 }), say({ edits: 1234 })]).toEqual(["3 changes", "1 change", "1,234 changes"]);
  });
});

describe("the rows after the newest were read again", () => {
  const page = (next: number | null, ...rows: [number, number][]): Page => ({ sittings: rows.map(([from, to]) => sitting({ from, to })), next });
  const rows = (p: Page): unknown => [p.sittings.map((s) => [s.from, s.to]), p.next];

  it("keep the pages after the first, if they go on from there", () => {
    const shown = page(10, [50, 59], [40, 49], [30, 39], [10, 29]);
    expect(rows(withFirst(shown, page(40, [50, 63], [40, 49])))).toEqual([[[50, 63], [40, 49], [30, 39], [10, 29]], 10]);
    expect(rows(withFirst(shown, page(50, [60, 63], [50, 59])))).toEqual([[[60, 63], [50, 59], [40, 49], [30, 39], [10, 29]], 10]);
  });

  it("begin again if one row has become of several", () => {
    const shown = page(10, [50, 59], [40, 49], [30, 39], [10, 29]);
    expect(rows(withFirst(shown, page(35, [35, 63])))).toEqual([[[35, 63]], 35]);
    expect(rows(withFirst(shown, page(null, [0, 63])))).toEqual([[[0, 63]], null]);
  });
});

describe("what is asked before a version is restored", () => {
  const ask = (o: Partial<Parameters<typeof restoreText>[0]>): string[] => restoreText({ suggestions: false, comments: false, others: [], ...o }).slice(1);
  it("says only what holds for this document", () => {
    expect(restoreText({ suggestions: false, comments: false, others: [] })).toHaveLength(1);
    expect(ask({ suggestions: true })[0]).toBe("The suggestions will be those you see here.");
    expect(ask({ comments: true })[0]).toMatch(/^Comments stay/);
    expect(ask({ others: ["Ada"] })).toEqual(["Ada has the document open. It changes for them too."]);
    expect(ask({ others: ["Ada", "Bob"] })).toEqual(["Ada and Bob have the document open. It changes for them too."]);
    expect(ask({ others: ["Ada", "Bob", "Cy", "Dee", "Eve"] })).toEqual(["Ada, Bob, Cy and 2 others have the document open. It changes for them too."]);
  });
});
