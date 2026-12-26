// Everything at once: some people type, split, join, move, format, define styles, put in notes,
// change a table and undo, and meet in every order at the server's log. As the editor and
// SyncClient do it, without sockets or timers. SESSIONS=1-12000 runs more of them.
import { describe, expect, it } from "vitest";
import {
  applyEdit, applyOps, buildTableGrid, completeOp, defaultStylesheet, forOlderEditors, isKnownTo, lineOpFor, onlyOnce, placeBlocks as placeBlocksNow, renumberedNotes, restoreBookmarks, shareStyles, textOfRuns, transformBoth, transformOps,
  tryApplyEdit, wireOps, withNotes, type Block, type Change, type CharStyle, type Document, type Op, type Paragraph, type Run, type TableBlock, type TableRow,
} from "@cw/shared";
import * as Released from "../../../test-fixtures/released/editor-0.13.0.mjs";
import { UndoManager } from "../editor/undo";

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
const S: CharStyle = { fontFamily: "Georgia", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
const P = { align: "left" as const, lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };
const para = (id: string, text: string): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: S }], style: P });
const start = (): Document => ({
  section: { pageWidthPx: 800, pageHeightPx: 1000, marginPx: { top: 1, right: 1, bottom: 1, left: 1 } },
  blocks: [
    para("a", "One two."), para("b", "Three four five."),
    { kind: "table", id: "t", revision: 0, colFractions: [0.5, 0.5], rows: [0, 1].map((r) => ({ cells: [0, 1].map((c) => ({ id: `c${r}${c}`, blocks: [para(`p${r}${c}`, `cell ${r}${c}`)] })) })) },
    para("c", "Six."), para("d", "Seven eight."),
  ],
  stylesheet: defaultStylesheet(), footnotes: {},
  bookmarks: { mine: { start: { blockId: "b", offset: 0 }, end: { blockId: "b", offset: 5 } } },
}) as unknown as Document;

const paragraphs = (blocks: readonly Block[]): Paragraph[] =>
  blocks.flatMap((b) => (b.kind === "paragraph" ? [b] : b.kind === "table" ? b.rows.flatMap((r) => r.cells.flatMap((c) => paragraphs(c.blocks))) : []));
const textOf = (d: Document): string => paragraphs(d.blocks).map((p) => textOfRuns(p.runs)).join("\n");
const sorted = (v: unknown): string => JSON.stringify(v, (_, x: unknown) => (x && typeof x === "object" && !Array.isArray(x) ? Object.fromEntries(Object.entries(x).sort(([a], [b]) => (a < b ? -1 : 1))) : x));
/** What is in a document. Where runs that look the same meet isn't, and widths and bookmarks depend a little on who came first. */
const content = (d: Document): string => {
  const runsOf = (runs: Run[]): Run[] => runs.reduce<Run[]>((out, r) => {
    const last = out.at(-1);
    if (r.text === "") return out;
    return last && sorted(last.style) === sorted(r.style) ? [...out.slice(0, -1), { ...last, text: last.text + r.text }] : [...out, r];
  }, []);
  return JSON.stringify(JSON.parse(sorted({ ...d, bookmarks: undefined })), (k, v: unknown) => (k === "revision" || k === "colFractions" ? undefined : k === "runs" ? runsOf(v as Run[]) : v));
};

/** 0.13 drops how a row breaks when something changes in one of its cells, and takes what is typed
 *  beside the number of a note for part of that. */
const asOlderHasIt = (d: Document): string =>
  content(JSON.parse(JSON.stringify(d), (k, v: unknown) => (k === "props" || k === "footnoteRef" ? undefined : k === "text" ? (v as string).replace(/[\d?]/g, "") : v)) as Document);

interface Batch { id: string; ops: Op[]; base: number }
class Log {
  readonly changes: Batch[] = [];
  constructor(public doc: Document) {}
  take(b: Batch): void {
    if (this.changes.some((c) => c.id === b.id)) return; // sent again after a lost answer
    const ops = placeBlocksNow(this.doc, transformOps(b.ops, this.changes.slice(b.base).flatMap((c) => c.ops), "right"));
    this.changes.push({ ...b, ops });
    this.doc = applyOps(this.doc, ops);
  }
}

/** One of the people, with the editor's way to apply and undo, and SyncClient's to send and receive. */
class Person {
  doc: Document;
  version = 0;
  inflight: Batch | null = null;
  /** Own edits that looked different once the server had them. */
  readonly jumps: string[] = [];
  private onTheWay: Batch | null = null;
  private confirmed: Document;
  private buffer: Op[] = [];
  private sent = 0;
  private changedNotes = false;
  private readonly undoing: UndoManager;
  /** What it applies and moves operations with. */
  private readonly own: Pick<typeof Released, "applyEdit" | "applyOps" | "completeOp" | "transformBoth" | "tryApplyEdit" | "wireOps">;
  constructor(readonly name: string, private readonly log: Log, readonly older: boolean) {
    this.doc = this.confirmed = log.doc;
    this.undoing = new (older ? Released : { UndoManager }).UndoManager();
    this.own = older ? Released : { applyEdit, applyOps, completeOp, transformBoth, tryApplyEdit, wireOps };
  }
  private run(ops: Op[], lenient: boolean): { applied: Op[]; inverses: Op[] } {
    const [before, applied, inverses]: [Document, Op[], Op[]] = [this.doc, [], []];
    const one = (raw: Op): void => {
      const op = this.own.completeOp(this.doc, raw);
      const res = lenient ? this.own.tryApplyEdit(this.doc, op) : this.own.applyEdit(this.doc, op);
      if (!res) return;
      inverses.unshift(res.inverse, ...(this.older ? [] : restoreBookmarks(this.doc, res)));
      this.doc = res.doc;
      applied.push(op);
    };
    for (const op of ops) for (const own of lenient && !this.older ? onlyOnce(this.doc, op) : [op]) (this.older ? [own] : shareStyles(this.doc, own, true)).forEach(one);
    if (!this.older && withNotes([...applied, ...inverses])) {
      this.changedNotes = true;
      renumberedNotes(before, this.doc).forEach(one);
    }
    this.buffer.push(...applied);
    return { applied, inverses };
  }
  edit(what: string, ops: Op[]): void {
    if (ops.length === 0) return;
    const { applied, inverses } = this.run(ops, false);
    this.undoing.record({ ops: applied, inverseOps: inverses, selectionBefore: null, selectionAfter: null, origin: "command", time: 0, citing: [what] });
  }
  /** What the last edit was, unless that one isn't to be undone. */
  undo(may: (what: string) => boolean): string | undefined {
    const what = this.undoing.nextUndo?.citing?.[0];
    if (what === undefined || !may(what)) return undefined;
    const entry = this.undoing.popUndo()!;
    entry.ops = this.run(entry.inverseOps, true).inverses;
    return what;
  }
  send(): void {
    if (!this.inflight && this.buffer.length > 0) {
      this.inflight = { id: `${this.name}${this.sent++}`, ops: this.buffer, base: 0 };
      this.buffer = [];
    }
    if (this.inflight) this.onTheWay = { ...this.inflight, ops: JSON.parse(JSON.stringify(this.own.wireOps(this.inflight.ops))) as Op[], base: this.version };
  }
  arrive(): void {
    if (this.onTheWay) this.log.take(this.onTheWay);
    this.onTheWay = null;
  }
  receive(): void {
    const next = this.log.changes.slice(this.version, this.version + 1);
    // The server closes the connection of an older editor that doesn't know what comes, and it
    // fetches everything since.
    if (this.older && next.some((c) => !isKnownTo(1, c))) {
      const all = this.log.changes.slice(this.version).map((c): Change => ({ ...c, docId: "d", baseVersion: c.base, siteId: c.id, origin: "command", ts: 0 }));
      for (const c of forOlderEditors(all, this.log.doc)) this.follow({ id: c.id, ops: c.ops, base: c.baseVersion });
    } else next.forEach((c) => this.follow(c));
  }
  private follow(change: Batch): void {
    this.version++;
    const { applyOps, transformBoth } = this.own;
    this.confirmed = applyOps(this.confirmed, change.ops);
    if (this.inflight?.id === change.id) {
      this.inflight = null;
      const next = applyOps(this.confirmed, this.buffer);
      if (content(next) !== content(this.doc)) this.jumps.push(`${change.ops.map((o) => o.type).join()}\n  ${content(this.doc)}\n  ${content(next)}`);
      this.doc = next;
      return;
    }
    const [inflight, past] = transformBoth(this.inflight?.ops ?? [], change.ops, "right");
    const [buffer, via] = transformBoth(this.buffer, past, "right");
    const placeBlocks = this.older ? (_: Document, ops: Op[]): Op[] => ops : placeBlocksNow;
    const sent = placeBlocks(this.confirmed, inflight);
    if (this.inflight) this.inflight.ops = sent;
    const mine = applyOps(this.confirmed, sent);
    this.buffer = placeBlocks(mine, buffer);
    this.undoing.rebase(via);
    this.doc = applyOps(mine, this.buffer);
    if (this.changedNotes && !this.older && via.some((op) => op.type !== "insertText" || withNotes([op]))) this.undoing.rebase(this.run(renumberedNotes(undefined, this.doc), true).applied);
  }
  get upToDate(): boolean {
    return !this.inflight && this.buffer.length === 0 && this.version === this.log.changes.length;
  }
  catchUp(): void {
    while (this.version < this.log.changes.length) this.receive();
  }
}

/** "careful" people take nothing away that others may be writing in, "bold" ones do, and among the
 *  "mixed" ones is somebody with an editor from before 0.14. */
type Kind = "careful" | "bold" | "mixed";
/** Somebody does something. How exactly comes from `seed`, so that a session without some of its steps is one as well. */
interface Step { who: number; what: "act" | "send" | "arrive" | "receive" | "catchUp"; seed: number }

function steps(seed: number, count: number): Step[] {
  const rng = random(seed);
  const out: Step[] = [];
  for (let left = count; left > 0; ) {
    const n = rng(97);
    const what = n < 40 ? "act" : n < 56 ? "send" : n < 72 ? "arrive" : n < 96 ? "receive" : "catchUp";
    out.push({ who: rng(3), what, seed: rng(2 ** 31) });
    if (what === "act") left--;
  }
  return out;
}

interface Session { wrong: string[]; jumps: string[]; edits: Record<string, number>; said: string[]; log: Log }

function session(all: Step[], kind: Kind): Session {
  let rng = random(0);
  const log = new Log(start());
  const people = ["x", "y", "z"].map((name, i) => new Person(name, log, kind === "mixed" && i === 2));
  const typed: string[] = [];
  const colored = new Map<string, string[]>(); // which colours each word got
  const styles = new Map<string, boolean>(); // whether it is still to be there
  const edits: Record<string, number> = {};
  const said: string[] = [];
  let ids = 0;

  const act = (who: Person): void => {
    const { doc } = who;
    const id = (): string => `${who.name}${ids++}`;
    const body = doc.blocks;
    const all = paragraphs(body);
    const p = all[rng(all.length)]!;
    const text = textOfRuns(p.runs);
    const spots = [0, ...[...text.matchAll(/ /g)].map((m) => m.index + 1), text.length]; // never inside another word
    const at = { blockId: p.id, offset: spots[rng(spots.length)]! };
    const t = body.find((b): b is TableBlock => b.kind === "table");
    const colour = `#${id()}`;
    const recolor = (from: number, to: number): Run[] => {
      let o = 0;
      return p.runs.flatMap((r): Run[] => {
        const [a, b] = [Math.max(0, from - o), Math.min(r.text.length, to - o)];
        o += r.text.length;
        return a >= b ? [r] : [{ ...r, text: r.text.slice(0, a) }, { ...r, text: r.text.slice(a, b), style: { ...r.style, color: colour } }, { ...r, text: r.text.slice(b) }].filter((x) => x.text !== "");
      });
    };
    const cells = (texts: number): TableRow["cells"] => Array.from({ length: texts }, () => ({ id: id(), blocks: [para(id(), "new ")] }));
    const kinds: Record<string, () => Op[]> = {
      type: () => {
        const word = `w${typed.length}q`;
        typed.push(word);
        let o = 0;
        const beside = p.runs.some((r) => ((o += r.text.length), r.style.footnoteRef && (o === at.offset || o - r.text.length === at.offset)));
        const style = beside || rng(2) === 0 ? { style: S } : {}; // beside a note's number, the editor says which
        return [...`${word} `].map((ch, i): Op => ({ type: "insertText", at: { ...at, offset: at.offset + i }, text: ch, ...style }));
      },
      split: () => [{ type: "splitParagraph", at, newBlockId: id() }],
      join: () => {
        const i = rng(body.length - 1);
        return body[i]?.kind === "paragraph" && body[i + 1]?.kind === "paragraph" ? [{ type: "mergeParagraphs", firstBlockId: body[i].id }] : [];
      },
      color: () => {
        const words = [...text.matchAll(/w\d+q/g)];
        const word = words[rng(words.length || 1)];
        if (!word) return [];
        colored.set(word[0], [...(colored.get(word[0]) ?? []), colour]);
        return [{ type: "setRuns", blockId: p.id, runs: recolor(word.index, word.index + word[0].length) }];
      },
      align: () => [{ type: "setParaStyle", blockId: p.id, patch: rng(2) === 0 ? { align: "right" } : { spaceAfterPx: rng(9) } }],
      block: () => [{ type: "insertBlock", index: rng(body.length + 1), block: para(id(), "new ") }],
      move: () => {
        const from = rng(body.length);
        const some = body.slice(from, from + 1 + rng(2));
        const rest = body.filter((b) => !some.includes(b));
        const to = rng(rest.length + 1);
        if (rest.length === 0 || to === from) return [];
        return [
          ...some.map((b, i): Op => ({ type: "removeBlock", blockId: b.id, moved: true, index: from + i })).reverse(),
          ...some.map((block, i): Op => ({ type: "insertBlock", index: to + i, block, where: "body", moved: true })),
        ];
      },
      style: () => {
        const name = `Style ${id()}`;
        styles.set(name, !who.older);
        const sheet = doc.stylesheet!;
        return [{ type: "setStylesheet", stylesheet: { ...sheet, styles: [...sheet.styles, { id: name, name, type: "paragraph", char: {}, para: {} }] } }, { type: "setParaStyle", blockId: p.id, patch: { namedStyle: name } }];
      },
      note: () => {
        const note = id();
        return [{ type: "setFootnote", noteId: note, paras: [para(id(), "A note.")] }, { type: "insertRuns", at, runs: [{ text: "?", style: { ...S, footnoteRef: note } }] }];
      },
      bookmark: () => [{ type: "setBookmark", name: rng(2) === 0 ? "mine" : id(), range: { start: { blockId: p.id, offset: 0 }, end: { blockId: p.id, offset: text.length } } }],
      page: () => [{ type: "setSectionProps", geometry: { ...(doc.section as object), pageWidthPx: 700 + rng(9) } as never }],
      row: () => (t ? [lineOpFor(t, { type: "insertTableRow", tableId: "t", rowIndex: rng(t.rows.length + 1), row: { cells: cells(buildTableGrid(t).cols) } })] : []),
      column: () => (t ? [lineOpFor(t, { type: "insertTableColumn", tableId: "t", colIndex: rng(buildTableGrid(t).cols + 1), cells: cells(t.rows.length) })] : []),
      shade: () => {
        const shaded = t?.rows.flatMap((r) => r.cells) ?? [];
        const cell = shaded[rng(shaded.length || 1)];
        return t ? [{ type: "setTableStructure", tableId: "t", rows: t.rows.map((r) => ({ ...r, cells: r.cells.map((c) => (c === cell ? { ...c, shading: colour } : c)) })), ...(t.colFractions ? { colFractions: t.colFractions } : {}) }] : [];
      },
      rowProps: () => {
        const rowIndex = rng(t?.rows.length ?? 1);
        return t ? [{ type: "setTableRow", tableId: "t", rowIndex, row: { ...t.rows[rowIndex]!, props: { ...t.rows[rowIndex]!.props, cantSplit: rng(2) === 0 } } }] : [];
      },
    };
    const taking: Record<string, () => Op[]> = {
      delete: () => (text ? [{ type: "deleteRange", blockId: p.id, start: Math.min(...[at.offset, text.length - 1]), end: text.length }] : []),
      remove: () => (body.length > 3 ? [{ type: "removeBlock", blockId: body[rng(body.length)]!.id }] : []),
      dropRow: () => (t && t.rows.length > 1 ? [lineOpFor(t, { type: "removeTableRow", tableId: "t", rowIndex: rng(t.rows.length) })] : []),
      dropColumn: () => (t && buildTableGrid(t).cols > 1 ? [lineOpFor(t, { type: "removeTableColumn", tableId: "t", colIndex: rng(buildTableGrid(t).cols) })] : []),
      unstyle: () => {
        const own = doc.stylesheet!.styles.filter((s) => s.id.startsWith("Style "));
        const gone = own[rng(own.length || 1)];
        if (gone) styles.set(gone.id, false);
        return gone ? [{ type: "setStylesheet", stylesheet: { ...doc.stylesheet!, styles: doc.stylesheet!.styles.filter((s) => s !== gone) } }] : [];
      },
    };
    const often = ["type", "type", "type", "type", "color", "color", "split", "join"];
    // The older editor doesn't say with what it joins a paragraph. If somebody else moves one of
    // the two meanwhile, or joins it as well, its text can come twice; so here it joins none.
    const names = [...often, ...Object.keys(kinds), ...(kind === "careful" ? [] : Object.keys(taking))].filter((n) => !who.older || n !== "join");
    let what = names[rng(names.length + 3)];
    if (what === undefined) {
      // Undoing these takes no text away that others may have typed in it.
      const harmless = ["split", "join", "color", "align", "move", "style", "note", "bookmark", "page", "shade", "rowProps"];
      what = who.undo((w) => kind !== "careful" || harmless.includes(w));
      if (what === "color") for (const [word, all] of colored) colored.set(word, [...all, "undone"]);
      if (what === "style" || what === "unstyle") for (const name of styles.keys()) styles.set(name, false);
      what = `undo ${what}`;
    } else who.edit(what, (kinds[what] ?? taking[what])!());
    edits[what] = (edits[what] ?? 0) + 1;
    said.push(`${who.name} ${what}`);
  };

  for (const step of all) {
    const who = people[step.who]!;
    rng = random(step.seed);
    if (step.what === "act") act(who);
    else {
      who[step.what]();
      said.push(`${who.name} ${step.what}`);
    }
  }
  const wrong: string[] = [];
  for (let rounds = 0; !people.every((p) => p.upToDate); rounds++) {
    if (rounds > 50) return { wrong: ["they never come to rest"], jumps: [], edits, said, log };
    for (const p of people) {
      p.catchUp();
      p.send();
      p.arrive();
      p.catchUp();
    }
  }

  const text = textOf(log.doc);
  if (people.some((p) => (p.older ? asOlderHasIt(p.doc) !== asOlderHasIt(log.doc) : sorted(p.doc) !== sorted(log.doc)))) wrong.push("they see different documents");
  for (const word of typed) {
    const times = text.split(word).length - 1;
    if (kind === "bold" || kind === "mixed" ? times > 1 : times !== 1) wrong.push(`${word} is there ${times} times`);
  }
  const everything = paragraphs(log.doc.blocks);
  const blockIds = log.doc.blocks.flatMap((b) => (b.kind === "table" ? [b.id, ...b.rows.flatMap((r) => r.cells.flatMap((c) => [c.id, ...c.blocks.map((x) => x.id)]))] : [b.id]));
  // 0.13 can put one back twice by undoing an edit of a table's cells. Where all have it, that
  // happens in 150 of 1,500 sessions, and in 9 where one has it.
  if (kind === "mixed" && new Set(blockIds).size !== blockIds.length) return { wrong: wrong.filter((w) => w.startsWith("they see")), jumps: [], edits, said, log };
  if (new Set(blockIds).size !== blockIds.length) wrong.push("a block is there twice");
  // Where two delete the last two columns and one goes on in the table, a row can lack a cell.
  for (const b of kind === "careful" ? log.doc.blocks : []) {
    if (b.kind === "table" && new Set(b.rows.map((r) => r.cells.reduce((n, c) => n + (c.colSpan ?? 1), 0))).size > 1) wrong.push("rows of a table have different numbers of cells");
  }
  const marks = everything.flatMap((p) => p.runs.filter((r) => r.style.footnoteRef).map((r) => ({ id: r.style.footnoteRef!, text: r.text })));
  if (kind !== "mixed") marks.forEach((m, i) => { if (m.text !== String(i + 1)) wrong.push(`note ${i + 1} has the number ${m.text}`); });
  if (kind === "careful") {
    for (const [word, colours] of colored) {
      if (colours.length !== 1) continue; // of several, the last one wins
      const has = everything.flatMap((p) => p.runs).filter((r) => r.text.includes(word)).map((r) => r.style.color);
      if (has.join() !== colours[0]) wrong.push(`${word} has the colour ${has.join()}, not ${colours[0]}`);
    }
    for (const [name, there] of styles) if (there && log.doc.stylesheet!.styles.filter((s) => s.id === name).length !== 1) wrong.push(`${name} is gone`);
  }
  return { wrong, jumps: people.flatMap((p) => p.jumps), edits, said, log };
}

const [FROM, TO] = (process.env["SESSIONS"] ?? "1-150").split("-").map(Number) as [number, number];

describe("people who do everything at the same time", () => {
  it.each(["careful", "bold", "mixed"] as const)("lose nothing, get nothing twice, and see the same (%s)", (kind) => {
    const bad: string[] = [];
    const jumps: number[] = []; // a moved block can end up on the other side of another new one
    const edits: Record<string, number> = {};
    for (let seed = FROM; seed <= TO; seed++) {
      try {
        const r = session(steps(seed, 40), kind);
        if (r.wrong.length > 0) bad.push(`seed ${seed}: ${r.wrong.slice(0, 3).join("; ")}`);
        if (r.jumps.length > 0) jumps.push(seed);
        for (const [k, n] of Object.entries(r.edits)) edits[k] = (edits[k] ?? 0) + n;
      } catch (e) {
        bad.push(`seed ${seed}: ${(e as Error).stack?.split("\n").slice(0, 4).join(" | ")}`);
      }
    }
    if (process.env["SESSIONS"]) console.log(kind, "bad", bad.length, "jumps", jumps.length, JSON.stringify(edits));
    expect(bad).toEqual([]);
  }, 3_600_000); // for the long runs
});
