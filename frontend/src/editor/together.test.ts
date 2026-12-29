// Three people in one table, or moving pages, with the editor's own commands and undo, in every
// order in which their edits can meet (as shared/src/transform.orders.test.ts, which has no undo).
import {
  acceptSuggestion, applyOps, applyReviewOp, bakeReview, buildTableGrid, byParagraph, cellsInRect, completeOp, emptyReview, gridColumnCount, mapReviewAnchors, mergeRows, placeBlocks, rejectAllSuggestions, rejectSuggestion, restoreBookmarks, shownSuggestions, textOfRuns, transformBoth, transformOps, tryApplyEdit, untangled, wireOps,
  type Block, type Document, type Op, type Paragraph, type ReviewLayer, type ReviewOp, type Suggestion, type TableBlock, type TableCell,
} from "@cw/shared";
import { afterEach, describe, expect, it } from "vitest";
import { intercept } from "../review/intercept";
import { computePageGroups } from "../layout/pageGroups";
import {
  deleteBackward, deleteTableColumnCmd, deleteTableRowCmd, insertImageInCell, insertTableColumnCmd, insertTableRowCmd, insertText, mergeCellsCmd, setCellsBordersCmd, setCellsShadingCmd, setCellVAlignCmd,
  reorderPageGroupCmd, setRowPropsCmd, splitParagraph, toggleCharStyle, unmergeCellCmd,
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
/** With a cell over three rows, one over two rows and columns, and one over two columns. */
const startMerged = (): Document => {
  const doc = start();
  const table = doc.blocks[1] as TableBlock;
  let { rows } = table;
  for (const [r0, c0, r1, c1] of [[0, 0, 2, 0], [1, 2, 2, 3], [4, 1, 4, 2]] as const) {
    const grid = buildTableGrid({ ...table, rows });
    const all = cellsInRect(grid, { r0, c0, r1, c1 }).map((s) => s.cell);
    const { colSpan: _c, rowSpan: _r, ...first } = all[0]!;
    rows = mergeRows(grid, { r0, c0, r1, c1 }, { ...first, blocks: all.flatMap((c) => c.blocks), ...(c1 > c0 ? { colSpan: c1 - c0 + 1 } : {}), ...(r1 > r0 ? { rowSpan: r1 - r0 + 1 } : {}) });
  }
  return { ...doc, blocks: [doc.blocks[0]!, { ...table, rows }, doc.blocks[2]!] };
};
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
    const ops = placeBlocks(this.doc, transformOps(b.ops, this.changes.slice(b.base).flatMap((c) => c.ops), "right"));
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
  loads(review: ReviewLayer): void {
    this.review = untangled(byParagraph(this.doc, review));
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
    this.confirmed = applyOps(this.confirmed, change.ops);
    if (this.inflight?.id === change.id) this.inflight = null;
    else {
      const [inflight, past] = transformBoth(this.inflight?.ops ?? [], change.ops, "right");
      const [buffer, via] = transformBoth(this.buffer, past, "right");
      const placed = placeBlocks(this.confirmed, [...inflight, ...buffer]);
      if (this.inflight) this.inflight.ops = placed.slice(0, inflight.length);
      this.buffer = placed.slice(inflight.length);
      this.undo.rebase(via);
    }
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
const meet = (names: string[], doc = start()): { log: Log; people: Person[]; settle: () => void } => {
  const log = new Log(doc);
  const people = names.map((n) => new Person(n, doc, log));
  return { log, people, settle: () => { do people.forEach((p) => p.sync()); while (!people.every((p) => p.upToDate)); } };
};

/** Two cells of another table, into the ones from the caret on. */
const paste = (text: string): Command => {
  const cell = { blocks: [{ kind: "text" as const, runs: [{ text, style: {} }], para: {} }] };
  return insertPasted({ blocks: [{ kind: "table", rows: [[cell], [cell]] }], lists: [], inline: false, missingImages: 0 });
};

/** Without `deleting`, every word has to be there in the end. */
function session(seed: number, { deleting = false, merging = false, suggesting = false, suggestsDeleting = false, from = start }): string[] {
  const rng = random(seed);
  const { log, people, settle } = meet(["x", "y", "z"], from());
  suggesting ||= suggestsDeleting;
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
      // Only adds rows and columns, or deletes some too, and takes all of it back now and then.
      if (suggestsDeleting && what > 6 && what < 14) did((what % 2 ? table.rows.length > 3 : gridColumnCount(table) > 2) && who.does(what % 2 ? deleteTableRowCmd() : deleteTableColumnCmd(), p.id));
      else if (what < 14) did(who.does(what % 2 ? insertTableRowCmd("below") : insertTableColumnCmd("right"), p.id));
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
  // What somebody writes in a row while another deletes it is gone.
  for (const [word, { gone }] of suggestsDeleting ? [] : typed) {
    const times = all.split(word).length - 1;
    // Undoing two merges of the same cells at once may leave a word twice, or one that was undone.
    if (merging ? times === 0 && !gone && !deleting : deleting ? times > 1 : times !== (gone ? 0 : 1)) bad.push(`${word} is there ${times} times${gone ? ", though undone" : ""}`);
  }
  const cellIds = tableIn(log.doc)?.rows.flatMap((r) => r.cells.map((c) => c.id)) ?? [];
  // Undoing one's own deletion of a suggested column brings that back, also after it was rejected.
  if (!deleting && cellIds.some((id) => people[0]!.suggested.has(suggestsDeleting ? id : id.split("+")[0]!))) bad.push("a suggested row or column is still there");
  const end = tableIn(log.doc);
  const grid = end && buildTableGrid(end);
  if (grid && (grid.slots.some((r) => r.some((c) => !c)) || end.rows.flatMap((r) => r.cells).reduce((n, c) => n + (c.colSpan ?? 1) * (c.rowSpan ?? 1), 0) !== grid.rows * grid.cols)) bad.push("a cell is missing, or too large");
  const ids = paragraphs(log.doc.blocks).map((p) => p.id);
  if (!merging && new Set(ids).size !== ids.length) bad.push("a paragraph is there twice");
  return bad.map((b) => `seed ${seed}: ${b}`);
}

// Each test keeps the thread busy for seconds, and between two of them the runner wants to hear from it.
afterEach(() => new Promise((done) => setTimeout(done)));

describe("three people in one table", () => {
  const seeds = Array.from({ length: 200 }, (_, i) => i + 1);
  it("have every word once, whatever else is done and undone in it", () => expect(seeds.flatMap((s) => session(s, {}))).toEqual([]), 60_000);
  it("lose no word when they merge and divide cells", () => expect(seeds.flatMap((s) => session(s, { merging: true }))).toEqual([]), 60_000);
  it("have nothing twice when rows and columns are deleted, and undone, and done again", () => expect(seeds.flatMap((s) => session(s, { deleting: true }))).toEqual([]), 60_000);
  it("have every word when suggested rows and columns are rejected", () => expect(seeds.flatMap((s) => session(s, { suggesting: true }))).toEqual([]), 60_000);
  it.each([{}, { merging: true }, { deleting: true }, { suggesting: true }, { suggestsDeleting: true }, { suggestsDeleting: true, deleting: true }, { deleting: true, merging: true }])("are as well off where cells are merged from the start (%o)", (how) => expect(seeds.slice(0, 60).flatMap((s) => session(s, { ...how, from: startMerged }))).toEqual([]), 60_000);
  it.each([{}, { deleting: true }])("have no cell twice or missing when suggested deletions are rejected (%o)", (how) => expect(seeds.slice(0, 60).flatMap((s) => session(s, { ...how, suggestsDeleting: true }))).toEqual([]), 60_000);
  it("see the same with all of that", () => expect(seeds.flatMap((s) => session(s, { deleting: true, merging: true }))).toEqual([]), 60_000);
});

const pages = (): Document => ({
  ...start(),
  blocks: [0, 1, 2, 3].flatMap((n): Block[] => {
    const first = para(`a${n}`, `page ${n} begins`);
    return [n > 0 ? { ...first, style: { ...P, pageBreakBefore: true } } : first, ...(n === 1 ? start().blocks.slice(1, 2) : [para(`b${n}`, `middle of ${n}`)]), para(`c${n}`, `end of ${n}`)];
  }),
});
const moves = (from: number, before: number | null): Command => (state) => {
  const groups = computePageGroups(state.doc);
  const page = groups[from];
  return page ? reorderPageGroupCmd(page.blockIds[0]!, page.blockIds.at(-1)!, before === null ? null : (groups[before]?.blockIds[0] ?? null))(state) : null;
};

/** People type on pages, divide and join paragraphs, move pages, and undo any of it. */
function movingSession(seed: number, suggesting: boolean): string[] {
  const rng = random(seed);
  const { log, people, settle } = meet(["x", "y", "z"], pages());
  if (suggesting) people[0]!.suggesting = true;
  const typed = new Map<string, { gone: boolean }>();
  const words = new Map<Person, ({ gone: boolean } | null)[]>(people.map((p) => [p, []]));
  const edit = (who: Person): void => {
    const mark = words.get(who)!;
    const did = (ok: boolean, word: { gone: boolean } | null = null): void => void (ok && mark.push(word));
    const ps = paragraphs(who.doc.blocks);
    const p = ps[rng(ps.length)]!;
    const text = textOfRuns(p.runs);
    const spots = [0, ...[...text.matchAll(/ /g)].map((m) => m.index + 1), text.length];
    const what = rng(12);
    const move = (): void => did(who.does(moves(rng(4), rng(5) || null), p.id));
    if (suggesting && who === people[0]) return what < 9 ? move() : who.rejectsAll();
    if (what < 5) {
      const word = { gone: false };
      typed.set(`w${typed.size}x`, word);
      did(who.does(insertText(`${[...typed.keys()].at(-1)} `), p.id, spots[rng(spots.length)]), word);
    } else if (what === 5) did(who.does(splitParagraph(), p.id, spots[rng(spots.length)]));
    else if (what === 6) did(who.does(deleteBackward(), p.id, 0));
    else if (what < 10) move();
    else if (who.undo.canUndo) {
      const word = mark.pop();
      if (word) word.gone = true;
      who.undoes();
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
    if (times !== (gone ? 0 : 1)) bad.push(`${word} is there ${times} times${gone ? ", though undone" : ""}`);
  }
  const ids = [...log.doc.blocks.filter((b) => b.kind === "table"), ...paragraphs(log.doc.blocks)].map((b) => b.id);
  if (new Set(ids).size !== ids.length) bad.push("a block is there twice");
  return bad.map((b) => `seed ${seed}: ${b}`);
}

describe("a suggested move", () => {
  /** As an editor of version 1 stored it. */
  const old = (r: ReviewLayer): ReviewLayer => JSON.parse(JSON.stringify(r, (k, v: unknown) => (k === "moved" ? undefined : v))) as ReviewLayer;
  const range = (first: string, last: string, before: string | null): Command => reorderPageGroupCmd(first, last, before);
  const cases: [string, Command[], string][] = [
    ["a paragraph to the front", [range("b0", "b0", "a0")], "b0"],
    ["a paragraph to the end", [range("b0", "b0", null)], "b0"],
    ["a table to the front", [range("t", "t", "a0")], "p11"],
    ["a table to the end", [range("t", "t", null)], "p11"],
    ["a section over another one", [range("a1", "c1", "a3")], "p11"],
    ["a section up, and what it went over down", [range("a2", "c2", "a1"), range("a1", "c1", null)], "p11"],
    ["the same table twice", [range("t", "t", "a0"), range("t", "t", null)], "p11"],
  ];
  for (const [name, commands, typedIn] of cases) {
    it(`of ${name} is rejected with the text as it is now, whoever typed it`, () => {
      for (const own of [true, false]) for (const stored of [false, true]) {
        const { people: [x], settle } = meet(["x"], pages());
        const before = textIn(x!.doc);
        x!.suggesting = true;
        for (const c of commands) expect(x!.does(c, "a0")).toBe(true);
        x!.suggesting = own;
        expect(x!.does(insertText("XX "), typedIn, 2)).toBe(true);
        settle();
        const review = stored ? old(x!.review) : x!.review;
        const now = own ? before : before.replace(textOfRuns(paragraphs(pages().blocks).find((p) => p.id === typedIn)!.runs), (t) => `${t.slice(0, 2)}XX ${t.slice(2)}`);
        const baked = bakeReview(x!.doc, review);
        expect(baked.blocks.map((b) => b.id), `${own} ${stored}`).toEqual(pages().blocks.map((b) => b.id));
        expect(textIn(baked), `${own} ${stored}`).toBe(now);
      }
    });
  }
});

describe("a suggestion in a paragraph that is divided, one half of which is then moved", () => {
  const run = (text: string, bold: boolean): Paragraph["runs"][number] => ({ text, style: { ...S, bold } });
  const suggestion = (kind: Suggestion["kind"]): Suggestion => ({
    id: "s", kind, anchor: { start: { blockId: "b0", offset: 1 }, end: { blockId: "b0", offset: 9 } }, author: { id: "ann", firstName: "Ann", lastName: "" }, createdAt: 1,
    ...(kind === "format" ? { patch: { bold: true }, inverse: { bold: false } } : kind === "insert" ? { exact: true } : {}),
  });
  /** Each paragraph, with what isn't bold in brackets. */
  const looks = (d: Document): string[] => paragraphs(d.blocks).map((p) => p.runs.filter((r) => r.text).map((r) => (r.style.bold ? r.text : `[${r.text}]`)).join("").replaceAll("][", ""));
  const halves = { front: ["middle", " of 0"], reject: { insert: ["m", " 0"], delete: ["middle", " of 0"], format: ["m[iddle]", "[ of] 0"] }, accept: { insert: ["middle", " of 0"], delete: ["m", " 0"], format: ["middle", " of 0"] } };
  for (const kind of ["insert", "delete", "format"] as const) for (const older of [false, true]) {
    it(`is about its own words only: ${kind}${older ? ", as an older editor stored it" : ""}`, () => {
      for (const which of [0, 1]) for (const where of ["a0", null]) for (const [name, decide] of [["reject", rejectSuggestion], ["accept", acceptSuggestion]] as const) {
        const { people: [x] } = meet(["x"], { ...pages(), blocks: pages().blocks.map((b) => (b.kind === "paragraph" ? { ...b, runs: b.runs.map((r) => run(r.text, true)) } : b)) });
        x!.reviewed([{ type: "addSuggestion", s: suggestion(kind) }]);
        expect(x!.does(splitParagraph(), "b0", 6)).toBe(true);
        const ids = ["b0", x!.doc.blocks[2]!.id] as const;
        if (older) x!.loads({ ...x!.review, suggestions: [{ ...suggestion(kind), anchor: { start: { blockId: ids[0], offset: 1 }, end: { blockId: ids[1], offset: 3 } } }] });
        expect(x!.does(reorderPageGroupCmd(ids[which]!, ids[which]!, where), "a0")).toBe(true);
        const expected = looks(x!.doc).map((t) => (halves.front.includes(t) ? halves[name][kind][halves.front.indexOf(t)]! : t));
        expect(looks(applyOps(x!.doc, decide(x!.doc, x!.review, "s")!.ops)), `${name} ${which} ${where}`).toEqual(expected);
      }
    });
  }
});

describe("three people who move pages", () => {
  const seeds = Array.from({ length: 200 }, (_, i) => i + 1);
  const order = (d: Document): string => d.blocks.map((b) => b.id).join(" ");

  it("have every page in one piece when two move different ones, or divide a paragraph on it", () => {
    const bad: string[] = [];
    for (const [from, to, from2, to2] of [0, 1, 2, 3].flatMap((a) => [0, 1, 2, 3, null].flatMap((b) => [0, 1, 2, 3].flatMap((c) => [0, 1, 2, 3, null].map((d) => [a, b, c, d] as const))))) {
      const { log, people: [x, y], settle } = meet(["x", "y"], pages());
      if (!x!.does(moves(from, to), "a0")) continue;
      if (from === from2 ? !y!.does(splitParagraph(), `a${from}`, 5) : !y!.does(moves(from2, to2), "a0")) continue;
      settle();
      const is = order(log.doc);
      for (const n of [0, 1, 2, 3]) if (!new RegExp(`a${n} (\\S+ )?${n === 1 ? "t" : `b${n}`} c${n}`).test(is)) bad.push(`${from} before ${to}, ${from2} before ${to2}: ${is}`);
    }
    expect(bad).toEqual([]);
  });

  it("have it in one piece when one divides a paragraph on it and moves another page, while somebody moves this one", () => {
    const bad: string[] = [];
    const all = [0, 1, 2, 3].flatMap((a) => [0, 1, 2, 3, null].flatMap((b) => [0, 1, 2, 3].flatMap((c) => [0, 1, 2, 3, null].map((d) => [a, b, c, d] as const))));
    for (const divided of ["a", "c"]) for (const names of [["x", "y"], ["y", "x"]]) for (const [from, to, from2, to2] of all) {
      const { log, people, settle } = meet(names, pages());
      const [x, y] = ["x", "y"].map((n) => people.find((p) => p.name === n)!);
      if (from === from2 || !y!.does(moves(from, to), "a0")) continue;
      x!.does(splitParagraph(), `${divided}${from}`, 5);
      if (!x!.does(moves(from2, to2), "a0")) continue;
      settle();
      const is = order(log.doc);
      for (const n of [0, 1, 2, 3]) if (!new RegExp(`a${n} (\\S+ )?${n === 1 ? "t" : `b${n}`} c${n}`).test(is)) bad.push(`${divided}${from}, ${from} before ${to}, ${from2} before ${to2}, ${names[0]} first: ${is}`);
    }
    expect(bad).toEqual([]);
  });

  it("keep the comments and bookmarks on it, and undoing the move leaves what was typed since", () => {
    const { log, people: [x, y], settle } = meet(["x", "y"], { ...pages(), bookmarks: { mine: { start: { blockId: "a2", offset: 0 }, end: { blockId: "a2", offset: 4 } } } });
    const anchor = { start: { blockId: "b2", offset: 0 }, end: { blockId: "b2", offset: 6 } };
    for (const p of [x!, y!]) p.review = { ...p.review, threads: [{ id: "th", anchor, status: "open", comments: [] }] };
    x!.does(moves(2, 0), "a0");
    y!.does(insertText("so "), "b2", 0);
    settle();
    expect(order(log.doc)).toMatch(/^a2 b2 c2 a0 /);
    expect(log.doc.bookmarks!.mine!.start).toEqual({ blockId: "a2", offset: 0 });
    expect(x!.review.threads[0]!.anchor.end.blockId).toBe("b2");
    y!.does(insertText("then "), "c2", 0);
    settle();
    x!.undoes();
    settle();
    expect(order(log.doc)).toBe(order(pages()));
    expect(textIn(log.doc)).toMatch(/page 2 begins\nso middle of 2\nthen end of 2/);
  });

  it("reject a suggested move as a whole, with what was typed since", () => {
    const { log, people: [x, y], settle } = meet(["x", "y"], pages());
    x!.suggesting = true;
    x!.does(moves(2, 0), "a0");
    settle();
    y!.does(insertText("so "), "b2", 0);
    settle();
    expect(shownSuggestions(x!.doc, x!.review)).toHaveLength(1);
    const { ops, reviewOps } = rejectSuggestion(x!.doc, x!.review, x!.review.suggestions[1]!.id)!;
    x!.run(ops);
    x!.reviewed(reviewOps);
    settle();
    expect(x!.review.suggestions).toEqual([]);
    expect(order(log.doc)).toBe(order(pages()));
    expect(textIn(log.doc)).toContain("so middle of 2");
  });

  it("have every word once, whoever moves the page that it is typed on", () => expect(seeds.flatMap((s) => movingSession(s, false))).toEqual([]), 60_000);
  it("have every word when the moves were suggested and are rejected", () => expect(seeds.flatMap((s) => movingSession(s, true))).toEqual([]), 60_000);
});

describe("two people who format words of one paragraph at the same moment", () => {
  const on = (from: number, to: number, cmd: Command): Command => (state) => cmd({ ...state, selection: { anchor: { blockId: "a", offset: from }, focus: { blockId: "a", offset: to } } });
  const doc = (): Document => ({ ...start(), blocks: [para("a", "one two three"), para("z", "After.")] });
  const looks = (d: Document): string => (d.blocks[0] as Paragraph).runs.map((r) => `${r.style.bold ? "b" : ""}${r.style.italic ? "i" : ""}[${r.text}]`).join("");

  it("both keep what they did, and undo takes back only one's own", () => {
    for (const names of [["x", "y"], ["y", "x"]]) for (const [from, to, both, left] of [[8, 13, "b[one][ two ]i[three]", "[one two ]i[three]"], [3, 7, "b[one]i[ two][ three]", "[one]i[ two][ three]"]] as const) {
      const { log, people, settle } = meet(names, doc());
      const [x, y] = ["x", "y"].map((n) => people.find((p) => p.name === n)!);
      x!.does(on(0, 3, toggleCharStyle("bold")), "a");
      y!.does(on(from, to, toggleCharStyle("italic")), "a");
      settle();
      expect(looks(log.doc)).toBe(both);
      x!.undoes();
      settle();
      expect(looks(log.doc)).toBe(left);
      x!.redoes();
      settle();
      expect(looks(log.doc)).toBe(both);
    }
  });
});
