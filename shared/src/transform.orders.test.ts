// Every order in which edits can meet: some people and the server's log, without sockets or
// timers, so that thousands of sessions take seconds. What goes over the wire and how pending
// edits are carried along is what SyncClient and the server do.
import { describe, expect, it } from "vitest";
import { applyEdit, applyOps, completeOp, textOfRuns, transformBoth, transformOps, wireOps, type CharStyle, type Document, type Op, type Paragraph } from "./index";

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

interface Batch { id: string; ops: Op[]; base: number }
class Log {
  readonly changes: Batch[] = [];
  constructor(public doc: Document) {}
  take(b: Batch): void {
    if (this.changes.some((c) => c.id === b.id)) return; // sent again after a lost answer
    const ops = transformOps(b.ops, this.changes.slice(b.base).flatMap((c) => c.ops), "right");
    this.changes.push({ ...b, ops });
    this.doc = applyOps(this.doc, ops);
  }
}
class Person {
  doc: Document;
  version = 0;
  inflight: Batch | null = null;
  onTheWay: Batch | null = null;
  private buffer: Op[] = [];
  private sent = 0;
  constructor(readonly name: string, private confirmed: Document, private readonly log: Log) {
    this.doc = confirmed;
  }
  edit(...ops: Op[]): void {
    for (const raw of ops) {
      const op = completeOp(this.doc, raw);
      this.doc = applyEdit(this.doc, op).doc;
      this.buffer.push(op);
    }
  }
  send(): void {
    if (!this.inflight && this.buffer.length > 0) {
      this.inflight = { id: `${this.name}${this.sent++}`, ops: this.buffer, base: 0 };
      this.buffer = [];
    }
    if (this.inflight) this.onTheWay = JSON.parse(JSON.stringify({ ...this.inflight, ops: wireOps(this.inflight.ops), base: this.version })) as Batch;
  }
  arrive(): void {
    if (this.onTheWay) this.log.take(this.onTheWay);
    this.onTheWay = null;
  }
  receive(): void {
    const change = this.log.changes[this.version];
    if (!change) return;
    this.version++;
    if (this.inflight?.id === change.id) this.inflight = null;
    else {
      const [inflight, past] = transformBoth(this.inflight?.ops ?? [], change.ops, "right");
      if (this.inflight) this.inflight.ops = inflight;
      this.buffer = transformBoth(this.buffer, past, "right")[0];
    }
    this.confirmed = applyOps(this.confirmed, change.ops);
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
function session(seed: number, edits: number): { typed: string[]; texts: string[] } {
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
  return { typed, texts: [log.doc, ...people.map((p) => p.doc)].map(textOf) };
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

  it("may join the same two paragraphs in opposite directions, and type on", () => {
    const start = body(para("p0", "Zero. "), para("p", "One. "), para("q", "Two. "));
    const log = new Log(start);
    const [anna, ben] = [new Person("anna", start, log), new Person("ben", start, log)];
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
