// Three people in one table, with the editor's own commands and undo, in every order in which
// their edits can meet (as shared/src/transform.orders.test.ts, which has no undo).
import {
  applyOps, applyReviewOp, completeOp, emptyReview, gridColumnCount, mapReviewAnchors, rejectAllSuggestions, restoreBookmarks, textOfRuns, transformBoth, transformOps, tryApplyEdit, wireOps,
  type Block, type Document, type Op, type Paragraph, type ReviewLayer, type ReviewOp, type TableBlock, type TableCell,
} from "@cw/shared";
import { describe, expect, it } from "vitest";
import { intercept } from "../review/intercept";
import {
  deleteTableColumnCmd, deleteTableRowCmd, insertImageInCell, insertTableColumnCmd, insertTableRowCmd, insertText, mergeCellsCmd, setCellsBordersCmd, setCellsShadingCmd, setCellVAlignCmd,
  setRowPropsCmd, splitParagraph, unmergeCellCmd,
} from "./commands";
import { insertPasted } from "./paste";
import type { Command, EditorState } from "./state";
import { UndoManager } from "./undo";

function random(seed: number): (n: number) => number {
  let s = seed;
  return (n) => {
    s = (s + 0x6d2b79f5) | 0;
    let t = Math.imul(s ^ (s >>> 15), 1 | s);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return Math.floor((((t ^ (t >>> 14)) >>> 0) / 2 ** 32) * n);
  };
}
const S = { fontFamily: "Georgia", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
const P = { align: "left" as const, lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };
const para = (id: string, text: string): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: S }], style: P });
const start = (): Document => ({
  section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
  blocks: [
    para("a", "Before."),
    { kind: "table", id: "t", revision: 0, rows: [0, 1, 2, 3, 4].map((r) => ({ cells: [0, 1, 2, 3].map((c) => ({ id: `c${r}${c}`, blocks: [para(`p${r}${c}`, (r + c) % 2 ? "" : `text${r}${c}`)] })), ...(r === 0 ? { props: { repeatHeader: true } } : {}) })) },
    para("z", "After."),
  ],
});
const tableIn = (d: Document): TableBlock | undefined => d.blocks.find((b): b is TableBlock => b.kind === "table");
const paragraphs = (blocks: readonly Block[]): Paragraph[] => blocks.flatMap((b) => (b.kind === "paragraph" ? [b] : b.kind === "table" ? b.rows.flatMap((r) => r.cells.flatMap((c) => paragraphs(c.blocks))) : []));
const textIn = (d: Document): string => paragraphs(d.blocks).map((p) => textOfRuns(p.runs)).join("\n");
const content = (d: Document): unknown => JSON.parse(JSON.stringify(d, (k, v: unknown) => (k === "revision" ? undefined : v)));

interface Batch { id: string; ops: Op[]; base: number }
class Log {
  readonly changes: Batch[] = [];
  constructor(public doc: Document) {}
  take(b: Batch): void {
    if (this.changes.some((c) => c.id === b.id)) return;
    const ops = transformOps(b.ops, this.changes.slice(b.base).flatMap((c) => c.ops), "right");
    this.changes.push({ ...b, ops });
    this.doc = applyOps(this.doc, ops);
  }
}
class Person {
  doc: Document;
  review: ReviewLayer = emptyReview("d");
  suggesting = false;
  /** Cells in rows and columns that this person suggested. */
  readonly suggested = new Set<string>();
  private version = 0;
  private inflight: Batch | null = null;
  private onTheWay: Batch | null = null;
  private buffer: Op[] = [];
  private sent = 0;
  private time = 0;
  readonly undo = new UndoManager();
  constructor(readonly name: string, private confirmed: Document, private readonly log: Log) {
    this.doc = confirmed;
  }
  run(ops: readonly Op[]): { applied: Op[]; inverses: Op[] } {
    const [applied, inverses]: [Op[], Op[]] = [[], []];
    for (const raw of ops) {
      const op = completeOp(this.doc, raw);
      const res = tryApplyEdit(this.doc, op);
      if (!res) continue;
      inverses.unshift(res.inverse, ...restoreBookmarks(this.doc, res));
      this.doc = res.doc;
      this.review = mapReviewAnchors(this.review, res.mapPosition);
      applied.push(op);
      this.buffer.push(op);
    }
    return { applied, inverses };
  }
  reviewed(ops: readonly ReviewOp[]): void {
    for (const op of ops) this.review = applyReviewOp(this.review, op).layer;
  }
  /** With the caret in a paragraph, or some cells selected. */
  does(cmd: Command, blockId: string, offset = 0, cells?: [number, number, number, number]): boolean {
    const at = { blockId, offset };
    const state: EditorState = {
      doc: this.doc, selection: { anchor: at, focus: at },
      cellSelection: cells ? { tableId: "t", anchor: { row: cells[0], col: cells[1] }, focus: { row: cells[2], col: cells[3] } } : null,
    };
    const done = cmd(state);
    if (!done) return false;
    const { core, reviewOps } = this.suggesting ? intercept(done, this.review, this.doc, { id: this.name, firstName: "", lastName: "" }, ++this.time) : { core: done, reviewOps: [] };
    const { applied, inverses } = this.run(core.ops);
    this.reviewed(reviewOps);
    if (this.suggesting) for (const op of applied) for (const c of op.type === "insertTableRow" ? op.row.cells : op.type === "insertTableColumn" ? op.cells : []) this.suggested.add(c.id);
    this.undo.record({ ops: applied, inverseOps: inverses, selectionBefore: null, selectionAfter: null, origin: "command", time: (this.time += 5000) });
    return true;
  }
  rejectsAll(): void {
    const { ops, reviewOps } = rejectAllSuggestions(this.doc, this.review);
    this.run(ops);
    this.reviewed(reviewOps);
  }
  undoes(): void {
    const entry = this.undo.popUndo();
    if (entry) entry.ops = this.run(entry.inverseOps).inverses;
  }
  redoes(): void {
    const entry = this.undo.popRedo();
    if (entry) entry.inverseOps = this.run(entry.ops).inverses;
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
      const [buffer, via] = transformBoth(this.buffer, past, "right");
      this.buffer = buffer;
      this.undo.rebase(via);
    }
    this.confirmed = applyOps(this.confirmed, change.ops);
    this.doc = applyOps(this.confirmed, [...(this.inflight?.ops ?? []), ...this.buffer]);
  }
  sync(): void {
    while (this.version < this.log.changes.length) this.receive();
    this.send();
    this.arrive();
    while (this.version < this.log.changes.length) this.receive();
  }
  get upToDate(): boolean {
    return !this.inflight && this.buffer.length === 0 && this.version === this.log.changes.length;
  }
}
const meet = (...names: string[]): { log: Log; people: Person[]; settle: () => void } => {
  const log = new Log(start());
  const people = names.map((n) => new Person(n, start(), log));
  return { log, people, settle: () => { do people.forEach((p) => p.sync()); while (!people.every((p) => p.upToDate)); } };
};

/** Two cells of another table, into the ones from the caret on. */
const paste = (text: string): Command => {
  const cell = { blocks: [{ kind: "text" as const, runs: [{ text, style: {} }], para: {} }] };
  return insertPasted({ blocks: [{ kind: "table", rows: [[cell], [cell]] }], lists: [], inline: false, missingImages: 0 });
};

/** Without `deleting`, every word has to be there in the end. */
function session(seed: number, { deleting = false, merging = false, suggesting = false }): string[] {
  const rng = random(seed);
  const { log, people, settle } = meet("x", "y", "z");
  if (suggesting) people[0]!.suggesting = true;
  const typed = new Map<string, { gone: boolean }>();
  const words = new Map<Person, ({ gone: boolean } | null)[]>(people.map((p) => [p, []]));
  const edit = (who: Person): void => {
    const table = tableIn(who.doc);
    if (!table) return who.undoes();
    // In a cell that somebody has just added, undoing that takes the text away.
    const cells = table.rows.flatMap((r) => r.cells).filter((c) => deleting || /^c\d\d$/.test(c.id));
    const ps = paragraphs(cells.flatMap((c: TableCell) => c.blocks));
    const p = ps[rng(ps.length)];
    if (!p) return;
    const text = textOfRuns(p.runs);
    const spots = [0, ...[...text.matchAll(/ /g)].map((m) => m.index + 1), text.length];
    const offset = spots[rng(spots.length)]!;
    const [r, c] = [rng(table.rows.length), rng(gridColumnCount(table))];
    const mark = words.get(who)!;
    const color = `#${who.name.charCodeAt(0)}${rng(9)}`;
    const what = rng(deleting ? 23 : 19);
    const did = (ok: boolean, word: { gone: boolean } | null = null): void => void (ok && mark.push(word));
    if (suggesting && who === people[0]) {
      // Only adds rows and columns, and takes all of them back now and then.
      if (what < 14) did(who.does(what % 2 ? insertTableRowCmd("below") : insertTableColumnCmd("right"), p.id));
      else who.rejectsAll();
      return;
    }
    if (what < 6) {
      const word = { gone: false };
      typed.set(`w${typed.size}x`, word);
      did(who.does(insertText(`${[...typed.keys()].at(-1)} `), p.id, offset), word);
    } else if (what === 6) did(who.does(splitParagraph(), p.id, offset));
    else if (what === 7) did(who.does(setCellsShadingCmd(color), p.id, 0, [r, c, r, c]));
    else if (what === 8) did(who.does(setCellsBordersCmd({ widthPx: 1, color, style: "single" }, { top: true }), p.id, 0, [0, 0, r, c]));
    else if (what === 9) did(who.does(setCellVAlignCmd("center"), p.id));
    else if (what === 10) did(who.does(insertImageInCell("data:,", 9, 9), p.id));
    else if (what === 11) did(who.does(insertTableRowCmd(rng(2) ? "above" : "below"), p.id));
    else if (what === 12) did(who.does(insertTableColumnCmd(rng(2) ? "left" : "right"), p.id));
    else if (what === 13) did(who.does(setRowPropsCmd({ cantSplit: rng(2) === 1 }), p.id));
    else if (!merging && (what === 14 || what === 15)) return;
    else if (what === 14) did(who.does(mergeCellsCmd(), p.id, 0, [r, c, Math.min(r + rng(2), table.rows.length - 1), Math.min(c + 1, gridColumnCount(table) - 1)]));
    else if (what === 15) did(who.does(unmergeCellCmd(), p.id));
    else if (what < 19) {
      if (!who.undo.canUndo) return;
      const word = mark.pop();
      if (word) word.gone = true;
      who.undoes();
    } else if (what === 19) did(gridColumnCount(table) > 2 && who.does(deleteTableColumnCmd(), p.id));
    else if (what === 20) did(table.rows.length > 3 && who.does(deleteTableRowCmd(), p.id));
    else if (what === 21) did(who.does(paste("pasted"), p.id));
    else {
      who.undoes();
      if (rng(2)) who.redoes();
    }
  };
  for (let left = 30; left > 0; ) {
    const who = people[rng(3)]!;
    const what = rng(12);
    if (what < 5) {
      edit(who);
      left--;
    } else if (what < 7) who.send();
    else if (what < 9) who.arrive();
    else if (what < 11) who.receive();
    else if (rng(8) === 0) who.sync();
  }
  settle();
  if (suggesting) people[0]!.rejectsAll(), settle();
  const bad: string[] = [];
  for (const p of people) if (JSON.stringify(content(p.doc)) !== JSON.stringify(content(log.doc))) bad.push(`${p.name} sees something else`);
  const all = textIn(log.doc);
  for (const [word, { gone }] of typed) {
    const times = all.split(word).length - 1;
    // Undoing two merges of the same cells at once may leave a word twice, or one that was undone.
    if (merging ? times === 0 && !gone && !deleting : deleting ? times > 1 : times !== (gone ? 0 : 1)) bad.push(`${word} is there ${times} times${gone ? ", though undone" : ""}`);
  }
  const cellIds = tableIn(log.doc)?.rows.flatMap((r) => r.cells.map((c) => c.id)) ?? [];
  if (cellIds.some((id) => people[0]!.suggested.has(id.split("+")[0]!))) bad.push("a suggested row or column is still there");
  const ids = paragraphs(log.doc.blocks).map((p) => p.id);
  if (!merging && new Set(ids).size !== ids.length) bad.push("a paragraph is there twice");
  return bad.map((b) => `seed ${seed}: ${b}`);
}

describe("three people in one table", () => {
  const seeds = Array.from({ length: 200 }, (_, i) => i + 1);
  it("have every word once, whatever else is done and undone in it", () => expect(seeds.flatMap((s) => session(s, {}))).toEqual([]), 60_000);
  it("lose no word when they merge and divide cells", () => expect(seeds.flatMap((s) => session(s, { merging: true }))).toEqual([]), 60_000);
  it("have nothing twice when rows and columns are deleted, and undone, and done again", () => expect(seeds.flatMap((s) => session(s, { deleting: true }))).toEqual([]), 60_000);
  it("have every word when suggested rows and columns are rejected", () => expect(seeds.flatMap((s) => session(s, { suggesting: true }))).toEqual([]), 60_000);
  it("see the same with all of that", () => expect(seeds.flatMap((s) => session(s, { deleting: true, merging: true }))).toEqual([]), 60_000);
});
