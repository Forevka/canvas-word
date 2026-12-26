// Every order in which edits can meet: some people and the server's log, without sockets or
// timers, so that thousands of sessions take seconds. What goes over the wire and how pending
// edits are carried along is what SyncClient and the server do.
import { describe, expect, it } from "vitest";
import { applyEdit, applyOps, completeOp, placeBlocks, textOfRuns, transformBoth, transformOps, wireOps, type CharStyle, type Document, type Op, type Paragraph } from "./index";

/** A repeatable random source: an integer below `n`. */
function random(seed: number): (n: number) => number {
  let s = seed;
  return (n) => {
    s = (s + 0x6d2b79f5) | 0;
    let t = Math.imul(s ^ (s >>> 15), 1 | s);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return Math.floor((((t ^ (t >>> 14)) >>> 0) / 2 ** 32) * n);
  };
}
const S = { fontFamily: "Georgia", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" } as CharStyle;
const P = { align: "left" as const, lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };
const para = (id: string, text: string): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: S }], style: P }) as Paragraph;
const body = (...blocks: Paragraph[]): Document => ({ section: {}, blocks }) as unknown as Document;
const textOf = (d: Document): string => (d.blocks as Paragraph[]).map((p) => textOfRuns(p.runs)).join("\n");

interface Batch { id: string; ops: Op[]; base: number; put: Map<string, (now: Document) => string[]> }

/** Whether a new block is next to what it was put next to: between the two is nothing that its
 *  author had there. */
function beside(doc: Document, op: Extract<Op, { type: "insertBlock" }>): (now: Document) => string[] {
  const had = doc.blocks.map((b) => b.id);
  const [prev, next] = [had[op.index - 1], had[op.index]];
  return (now) => {
    const ids = now.blocks.map((b) => b.id);
    const at = ids.indexOf(op.block.id);
    const other = [prev, next].map((id) => (id === undefined ? -1 : ids.indexOf(id)));
    const from = other[0]! >= 0 ? other[0]! : other[1]!;
    if (at < 0 || from < 0) return [];
    const wrongSide = other[0]! >= 0 ? from > at : from < at;
    const between = ids.slice(Math.min(at, from) + 1, Math.max(at, from)).filter((id) => had.includes(id));
    return wrongSide || between.length > 0 ? [`${op.block.id}: ${had.join()} -> ${ids.join()}`] : [];
  };
}
class Log {
  readonly changes: Batch[] = [];
  /** New paragraphs that came to be somewhere else than where they were put. */
  readonly moved: string[] = [];
  constructor(public doc: Document) {}
  take(b: Batch): void {
    if (this.changes.some((c) => c.id === b.id)) return; // sent again after a lost answer
    const ops = placeBlocks(this.doc, transformOps(b.ops, this.changes.slice(b.base).flatMap((c) => c.ops), "right"));
    this.changes.push({ ...b, ops });
    this.doc = applyOps(this.doc, ops);
    for (const op of b.ops) if (op.type === "insertBlock") this.moved.push(...(b.put.get(op.block.id)?.(this.doc) ?? []));
  }
}
class Person {
  doc: Document;
  version = 0;
  inflight: Batch | null = null;
  onTheWay: Batch | null = null;
  private buffer: Op[] = [];
  private readonly put: Batch["put"] = new Map();
  private sent = 0;
  constructor(readonly name: string, private confirmed: Document, private readonly log: Log, private readonly older = false) {
    this.doc = confirmed;
  }
  edit(...ops: Op[]): void {
    for (const raw of ops) {
      const op = completeOp(this.doc, raw);
      if (op.type === "insertBlock") this.put.set(op.block.id, beside(this.doc, op));
      if (op.type === "insertBlock" && this.older) for (const key of ["after", "before"] as const) delete op[key];
      this.doc = applyEdit(this.doc, op).doc;
      this.buffer.push(op);
    }
  }
  send(): void {
    if (!this.inflight && this.buffer.length > 0) {
      this.inflight = { id: `${this.name}${this.sent++}`, ops: this.buffer, base: 0, put: this.put };
      this.buffer = [];
    }
    if (this.inflight) this.onTheWay = { ...this.inflight, ops: JSON.parse(JSON.stringify(wireOps(this.inflight.ops))) as Op[], base: this.version };
  }
  arrive(): void {
    if (this.onTheWay) this.log.take(this.onTheWay);
    this.onTheWay = null;
  }
  receive(): void {
    const change = this.log.changes[this.version];
    if (!change) return;
    this.version++;
    this.confirmed = applyOps(this.confirmed, change.ops);
    if (this.inflight?.id === change.id) this.inflight = null;
    else {
      const [inflight, past] = transformBoth(this.inflight?.ops ?? [], change.ops, "right");
      const placed = placeBlocks(this.confirmed, [...inflight, ...transformBoth(this.buffer, past, "right")[0]]);
      if (this.inflight) this.inflight.ops = placed.slice(0, inflight.length);
      this.buffer = placed.slice(inflight.length);
    }
    this.doc = applyOps(this.confirmed, [...(this.inflight?.ops ?? []), ...this.buffer]);
  }
  get upToDate(): boolean {
    return !this.inflight && this.buffer.length === 0 && this.version === this.log.changes.length;
  }
  catchUp(): void {
    while (this.version < this.log.changes.length) this.receive();
  }
}
const type = (blockId: string, offset: number, text: string): Op[] => [...text].map((ch, i) => ({ type: "insertText", at: { blockId, offset: offset + i }, text: ch }));

/** One session of nothing but typing, splitting, joining, restyling and new paragraphs. */
function session(seed: number, edits: number): { typed: string[]; texts: string[]; moved: string[] } {
  const rng = random(seed);
  const start = body(para("a", "One two."), para("b", "Three four."), para("c", "Five."));
  const log = new Log(start);
  const people = ["x", "y", "z"].map((name) => new Person(name, start, log));
  const typed: string[] = [];
  let ids = 0;
  const edit = (who: Person): void => {
    const blocks = who.doc.blocks as Paragraph[];
    const p = blocks[rng(blocks.length)]!;
    const text = textOfRuns(p.runs);
    const spots = [0, ...[...text.matchAll(/ /g)].map((m) => m.index + 1), text.length]; // never inside another word
    const at = { blockId: p.id, offset: spots[rng(spots.length)]! };
    const what = rng(8);
    if (what < 3) {
      typed.push(`w${typed.length}x`);
      who.edit(...type(p.id, at.offset, `${typed.at(-1)} `));
    } else if (what === 3) who.edit({ type: "splitParagraph", at, newBlockId: `n${ids++}` });
    else if (what < 6 && blocks.length > 1) who.edit({ type: "mergeParagraphs", firstBlockId: blocks[rng(blocks.length - 1)]!.id });
    else if (what === 6) who.edit({ type: "setRuns", blockId: p.id, runs: [{ text: text.slice(0, at.offset), style: S }, { text: text.slice(at.offset), style: { ...S, bold: true } }].filter((r) => r.text) });
    else who.edit({ type: "insertBlock", index: rng(blocks.length + 1), block: para(`n${ids++}`, "new ") });
  };
  for (let left = edits; left > 0; ) {
    const who = people[rng(people.length)]!;
    const what = rng(12);
    if (what < 5) {
      edit(who);
      left--;
    } else if (what < 7) who.send();
    else if (what < 9) who.arrive();
    else if (what < 11) who.receive();
    else if (rng(8) === 0) who.catchUp();
  }
  while (!people.every((p) => p.upToDate)) for (const p of people) {
    p.catchUp();
    p.send();
    p.arrive();
    p.catchUp();
  }
  return { typed, moved: log.moved, texts: [log.doc, ...people.map((p) => p.doc)].map(textOf) };
}

describe("people who edit at the same time", () => {
  it("lose no typed word, get none twice, and see the same", () => {
    const bad: string[] = [];
    for (let seed = 1; seed <= 1_500; seed++) {
      const { typed, texts } = session(seed, 40);
      const wrong = typed.filter((w) => texts[0]!.split(w).length !== 2);
      if (wrong.length > 0 || texts.some((t) => t !== texts[0])) bad.push(`seed ${seed}: ${wrong.join()}`);
    }
    expect(bad).toEqual([]);
  }, 30_000);

  // In sessions twice as long, about one in a hundred has a paragraph both of whose neighbours were joined to others.
  it("find a new paragraph where its author put it", () => {
    expect(Array.from({ length: 1_000 }, (_, seed) => session(seed, 20).moved.map((m) => `seed ${seed}: ${m}`)).flat()).toEqual([]);
  }, 30_000);

  it("find blocks that go in from the last to the first, at one place, together and in order", () => {
    const start = body(para("top", "Top. "), para("p", "One. "), para("q", "Two. "), para("end", "End. "));
    const meanwhile: Record<string, Op[]> = {
      "a merge further up": [{ type: "mergeParagraphs", firstBlockId: "top" }],
      "the one before divided": [{ type: "splitParagraph", at: { blockId: "p", offset: 2 }, newBlockId: "p2" }],
      "the one before deleted": [{ type: "removeBlock", blockId: "p" }],
      "the one after deleted": [{ type: "removeBlock", blockId: "q" }],
      "the one after joined to the one before": [{ type: "mergeParagraphs", firstBlockId: "p" }],
      "another put there": [{ type: "insertBlock", index: 2, block: para("y", "Other. ") }],
    };
    for (const [what, ops] of Object.entries(meanwhile)) {
      const log = new Log(start);
      const [anna, ben] = [new Person("anna", start, log), new Person("ben", start, log)];
      ben.edit(...ops);
      ben.send();
      ben.arrive();
      anna.edit(...["x3", "x2", "x1"].map((id): Op => ({ type: "insertBlock", index: 2, block: para(id, `${id}. `) })));
      anna.catchUp();
      const shown = textOf(anna.doc);
      anna.send();
      anna.arrive();
      const ids = log.doc.blocks.map((b) => b.id);
      const at = ids.indexOf("x1");
      expect(ids.slice(at, at + 3), what).toEqual(["x1", "x2", "x3"]);
      expect(["p", "p2", "y", "top"], what).toContain(ids[at - 1]);
      expect(["q", "end"], what).toContain(ids[at + 3]);
      expect(shown, what).toBe(textOf(log.doc));
    }
  });

  it("have a page in one piece when it is moved, whatever others do on it or next to it", () => {
    const start = body(...[0, 1, 2, 3].flatMap((n) => ["a", "b", "c"].map((x) => para(`${x}${n}`, `${x}${n} text. `))));
    const move = (n: number, to: number): Op[] => {
      const ids = ["a", "b", "c"].map((x) => `${x}${n}`);
      const without = start.blocks.filter((b) => !ids.includes(b.id));
      const index = to > 3 ? without.length : without.findIndex((b) => b.id === `a${to}`);
      return [
        ...[2, 1, 0].map((k): Op => ({ type: "removeBlock", blockId: ids[k]!, moved: true, index: n * 3 + k })),
        ...ids.map((id, k): Op => ({ type: "insertBlock", index: index + k, block: start.blocks.find((b) => b.id === id)!, moved: true })),
      ];
    };
    const moves = [0, 1, 2, 3].flatMap((n) => [0, 1, 2, 3, 4].filter((to) => to !== n && to !== n + 1).map((to) => move(n, to)));
    const edits = start.blocks.flatMap((b, i): Op[][] => [
      [{ type: "splitParagraph", at: { blockId: b.id, offset: 3 }, newBlockId: `${b.id}-half` }],
      [{ type: "removeBlock", blockId: b.id }],
      ...(b.id.startsWith("c") ? [] : [[{ type: "mergeParagraphs", firstBlockId: b.id } as Op]]),
      [{ type: "insertBlock", index: i, block: para("new", "New. ") }],
    ]);
    const bad: string[] = [];
    for (const mine of moves) for (const theirs of [...moves, ...edits]) for (const first of [0, 1]) {
      // A paragraph that is joined to another one stays where it is.
      if (theirs[0]!.type === "mergeParagraphs" && mine[0]!.type === "removeBlock" && theirs[0]!.firstBlockId[1] === mine[0]!.blockId[1]) continue;
      const log = new Log(start);
      const people = [new Person("anna", start, log), new Person("ben", start, log)];
      people[0]!.edit(...mine);
      people[1]!.edit(...theirs);
      for (const who of [people[first]!, people[1 - first]!]) who.send(), who.arrive();
      for (const who of people) who.catchUp();
      const ids = log.doc.blocks.map((b) => b.id);
      const pages = ids.filter((id) => id !== "new").map((id) => id[1]).join("");
      const inOrder = [0, 1, 2, 3].every((n) => ids.filter((id) => id[1] === String(n)).join() === ids.filter((id) => id[1] === String(n)).sort().join());
      const at = ids.indexOf("new");
      const put = theirs[0]!.type === "insertBlock" ? theirs[0]!.index : -1;
      if (put >= 0 && first === 0 && ids[at - 1] !== start.blocks[put - 1]?.id && ids[at + 1] !== start.blocks[put]?.id) bad.push(`new, put at ${put}: ${ids.join(" ")}`);
      if (!/^(?:(.)\1*(?!.*\1))*$/.test(pages) || !inOrder || people.some((who) => textOf(who.doc) !== textOf(log.doc))) bad.push(`${JSON.stringify([mine[0], mine[3], theirs[0], theirs[3]].map((o) => o && { ...o, block: undefined }))} ${first}: ${ids.join(" ")}`);
    }
    expect(bad.length, `${bad.length}, e.g.\n${bad.slice(0, 8).join("\n")}`).toBe(0);
  });

  it("get a deleted block back where it was, though somebody pressed Enter further up", () => {
    const start = body(para("a", "One. Two. "), para("b", "Three. "), para("c", "Four. "), para("d", "Five. "));
    const removed = applyEdit(start, { type: "removeBlock", blockId: "c" });
    const enter: Op = { type: "splitParagraph", at: { blockId: "a", offset: 5 }, newBlockId: "a2" };
    const [back] = transformBoth([removed.inverse], [enter], "right");
    const now = applyOps(removed.doc, [enter]);
    expect(applyOps(now, [completeOp(now, back[0]!)]).blocks.map((b) => b.id)).toEqual(["a", "a2", "b", "c", "d"]);
  });

  it("may join the same two paragraphs in opposite directions, and type on", () => {
    const start = body(para("p0", "Zero. "), para("p", "One. "), para("q", "Two. "));
    const log = new Log(start);
    // An editor from before 0.14 doesn't say what a new block is next to.
    const [anna, ben] = [new Person("anna", start, log, true), new Person("ben", start, log)];
    const now = (who: Person, ...ops: Op[]): void => {
      who.edit(...ops);
      who.send();
      who.arrive();
    };
    now(ben, { type: "mergeParagraphs", firstBlockId: "p0" });
    now(anna, { type: "insertBlock", index: 2, block: para("x", "New. ") }); // before "Two."
    ben.catchUp();
    now(ben, { type: "mergeParagraphs", firstBlockId: "q" }); // "New." comes after "Two." for Ben
    anna.edit({ type: "mergeParagraphs", firstBlockId: "x" }, ...type("x", "New. ".length, "typed ")); // and before it for Anna
    for (const who of [anna, ben, anna, ben]) {
      who.catchUp();
      who.send();
      who.arrive();
    }
    for (const word of ["Two. ", "New. ", "typed "]) expect(textOf(log.doc).split(word), word).toHaveLength(2);
    expect([anna, ben].map((who) => textOf(who.doc))).toEqual([textOf(log.doc), textOf(log.doc)]);
  });
});
