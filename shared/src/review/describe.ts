// What the list of suggestions says about each: a name, what it inserts, and what it deletes, since
// a deleted paragraph, table or row isn't in the document any more.

import { textOfBlocks, textOfRow } from "../compare/align";
import { everyBlock } from "../compare/compareDocuments";
import type { Block, Document, Run, TableRow } from "../model/document";
import { blockExists, textOfRuns } from "../model/text";
import { sliceRuns } from "../model/ops";
import { TOKEN, tokenName, withTokenNames } from "../tokens";
import { linesOf, type Axis } from "../model/tableLines";
import { rangesOf, type ReviewLayer, type Suggestion } from "./model";
import { isPageLayout } from "./pageLayout";
import { shownSuggestions, stretches, wholes } from "./resolve";

export interface SuggestionCard {
  /** The one to accept, reject or go to: it stands for all that are settled with it. */
  suggestion: Suggestion;
  title: string;
  /** The deleted text, a paragraph or a table row on each line. */
  deleted: string;
  /** The text that was typed or pasted. */
  inserted: string;
}

/** Puts what a card says itself, such as "New row" and "picture", into the language of who reads it. */
type Call = (name: string) => string;

const OBJECTS: Record<Block["kind"], string> = { paragraph: "paragraph", table: "table", image: "picture", shape: "shape", equation: "formula", custom: "object" };
const nameOf = (b: Block): string => (b.kind === "shape" && b.text ? "text box" : OBJECTS[b.kind]);

const runsOf = (doc: Document, s: Suggestion): Run[] => rangesOf(s).flatMap((r) => stretches(doc, r)).flatMap(({ p, from, to }) => sliceRuns(p.runs, from, to));
const isNote = ({ style }: Run): boolean => !!(style.footnoteRef || style.endnoteRef);

function titleOf(doc: Document, s: Suggestion): string {
  if (s.kind === "insert" || s.kind === "delete") {
    const runs = runsOf(doc, s);
    if (runs.length > 0 && runs.every(isNote)) return `${s.kind === "insert" ? "New" : "Deleted"} ${runs[0]!.style.footnoteRef ? "footnote" : "endnote"}`;
    return s.kind === "insert" ? "Insertion" : "Deletion";
  }
  if (isPageLayout(s)) return "Page layout";
  const { op, inverse } = s.structural ?? {};
  switch (op?.type) {
    case "splitParagraph": return "New paragraph";
    case "mergeParagraphs": return "Joined paragraphs";
    case "insertBlock": return `New ${nameOf(op.block)}`;
    case "removeBlock": {
      const b = inverse?.type === "insertBlock" ? inverse.block : undefined;
      return `Deleted ${b?.kind === "paragraph" && !textOfRuns(b.runs).trim() ? "empty paragraph" : b ? nameOf(b) : "object"}`;
    }
    case "insertTableRow": return "New row";
    case "removeTableRow": return "Deleted row";
    case "insertTableColumn": return "New column";
    case "removeTableColumn": return "Deleted column";
    case "setTableStructure": return op.change?.row ? (op.change.row.back ? "New row" : "Deleted row") : op.change?.column ? (op.change.column.back ? "New column" : "Deleted column") : "Formatting";
    default: return "Formatting";
  }
}

const DELETES = /^(Delet|Joined)/;
const INSERTS = /^(Insertion|New )/;
function titleOfAll(doc: Document, all: readonly Suggestion[]): string {
  const titles = [...new Set(all.map((s) => titleOf(doc, s)))];
  if (titles.length === 1) return titles[0]!;
  if (titles.includes("Page layout")) return "Page layout";
  // The look that an empty paragraph takes over from the one joined to it says nothing of its own.
  const rest = titles.filter((t) => t !== "Formatting");
  if (rest.length === 1 && DELETES.test(rest[0]!)) return rest[0]!;
  return rest.length > 0 && rest.every((t) => DELETES.test(t)) ? "Deletion" : titles.every((t) => INSERTS.test(t)) ? "Insertion" : "Change";
}

/** Without the numbers of notes, and what stands for a formula. */
const textIn = (call: Call) => (runs: readonly Run[]): string =>
  runs.map((r) => (isNote(r) ? "" : r.style.fieldId !== undefined ? r.text.replace(TOKEN, (token) => call(tokenName(token))) : r.text)).join("").replaceAll("\uFFFC", "");

/** What is in one paragraph of a suggestion. If that is only a note, it is what the note says. */
const wordsOf = (doc: Document, runs: readonly Run[], textOf: ReturnType<typeof textIn>): string =>
  runs.every(isNote) ? runs.map(({ style: s }) => textOfBlocks((s.footnoteRef ? doc.footnotes?.[s.footnoteRef] : doc.endnotes?.[s.endnoteRef!]) ?? [], textOf)).join("\n") : textOf(runs);

const textsOf = (doc: Document, all: readonly Suggestion[], kind: "insert" | "delete", call: Call): { id: string; at: number; text: string }[] =>
  all.filter((s) => s.kind === kind).flatMap((s) => rangesOf(s).flatMap((r) => stretches(doc, r))).map(({ p, from, to }) => ({ id: p.id, at: from, text: wordsOf(doc, withTokenNames(doc, p, sliceRuns(p.runs, from, to), (token) => call(tokenName(token))), textIn(call)) }));

/** What a row or column has of its own: a merged cell that goes on beside it stays. */
function textOfLine(rows: readonly TableRow[], axis: Axis, index: number, textOf: ReturnType<typeof textIn>): string {
  const lines = linesOf(rows, axis);
  const own = new Set((lines[index] ?? []).filter((c) => c && !lines[index - 1]?.includes(c) && !lines[index + 1]?.includes(c)));
  return [...own].map((c) => textOfBlocks(c!.blocks, textOf)).join(axis === "row" ? "\t" : "\n");
}

/** What a record took out of the document. */
function removed({ structural }: Suggestion, alone: boolean, call: Call): string {
  const { op, inverse } = structural ?? {};
  const textOf = textIn(call);
  if (op?.type === "removeBlock" && inverse?.type === "insertBlock") {
    const { block } = inverse;
    return textOfBlocks([block], textOf) || (alone || block.kind === "paragraph" ? "" : `(${call(nameOf(block))})`);
  }
  if (op?.type === "removeTableRow" && inverse?.type === "insertTableRow") return textOfRow(inverse.row, textOf);
  if (op?.type === "removeTableColumn" && inverse?.type === "setTableStructure") {
    return textOfLine(inverse.rows, "column", op.colIndex, textOf);
  }
  if (op?.type === "setTableStructure" && inverse?.type === "setTableStructure") {
    const { row, column } = op.change ?? {};
    return row && !row.back ? textOfLine(inverse.rows, "row", row.index, textOf) : column && !column.back ? textOfLine(inverse.rows, "column", column.index, textOf) : "";
  }
  return "";
}

/** What the suggestions delete, in the order in which it is or was in the document. */
function deletedBy(doc: Document, all: readonly Suggestion[], call: Call): string {
  // What is put in again is only moved.
  const back = new Set(all.flatMap(({ structural }) => (structural?.op.type === "insertBlock" ? [structural.op.block.id] : [])));
  const gone = all.filter(({ structural }) => structural?.op.type !== "removeBlock" || !back.has(structural.op.blockId)).map((s) => ({ s, text: removed(s, all.length === 1, call) })).filter((x) => x.text.trim());
  const texts = textsOf(doc, all, "delete", call);
  if (texts.length > 0 && gone.length > 0) {
    // Whole paragraphs were between the end of one and the start of another, which are joined now.
    const order = new Map([...everyBlock(doc.blocks)].map((b, i) => [b.id, i]));
    const place = (id: string): number => order.get(id) ?? 0;
    const { anchor, structural } = gone[0]!.s;
    const own = blockExists(doc, structural!.blockId) && anchor.start.offset === 0;
    const id = own ? structural!.blockId : anchor.start.blockId;
    const at = own && structural!.was === "after" ? Infinity : anchor.start.offset;
    texts.sort((a, b) => place(a.id) - place(b.id) || a.at - b.at);
    const n = texts.filter((t) => place(t.id) < place(id) || (t.id === id && t.at < at)).length;
    texts.splice(n, 0, ...gone.map((x) => ({ id, at, text: x.text })));
    return texts.map((t) => t.text).join("\n").trim();
  }
  return [...texts, ...gone].map((t) => t.text).join("\n").trim();
}

/** What is settled together, as one card. */
export const describeSuggestions = (doc: Document, all: readonly Suggestion[], call: Call = (name) => name): Omit<SuggestionCard, "suggestion"> =>
  ({ title: call(titleOfAll(doc, all)), deleted: deletedBy(doc, all, call), inserted: textsOf(doc, all, "insert", call).map((t) => t.text).join("\n").trim() });

/** Where each block and cell of the text begins and ends, counted in blocks. */
function placesIn(blocks: readonly Block[], places = new Map<string, [first: number, last: number]>()): Map<string, [first: number, last: number]> {
  for (const b of blocks) {
    const place: [number, number] = [places.size, places.size];
    places.set(b.id, place);
    if (b.kind === "table") for (const c of b.rows.flatMap((r) => r.cells)) {
      const first = places.size;
      placesIn(c.blocks, places);
      if (c.id) places.set(c.id, [first, places.size - 1]);
    }
    if (b.kind === "shape") placesIn(b.text?.blocks ?? [], places);
    place[1] = places.size - 1;
  }
  return places;
}

/** The place of a suggestion in the text: a block, and how far into it. */
function placeOf(places: ReturnType<typeof placesIn>, { anchor, structural }: Suggestion): [number, number] {
  const { op, was, beside } = structural ?? {};
  const known = (ids: string[] | undefined): [number, number] | undefined => ids?.flatMap((id) => (places.has(id) ? [places.get(id)!] : [])).at(-1);
  // A row, new or deleted, is within its table.
  const row = op?.type === "insertTableRow" ? known(op.row.cells[0]?.blocks.slice(0, 1).map((b) => b.id)) : undefined;
  if (row) return [row[0], -1];
  if (op?.type === "removeTableRow") {
    const [above, below] = [known(beside?.above), known(beside?.below?.slice(0, 1))];
    if (above) return [above[1], Infinity];
    if (below) return [below[0], -1 / (op.rowIndex + 1)]; // before what is there, the first of them first
  }
  const at = places.get(anchor.start.blockId);
  if (!at) return [Infinity, 0]; // in a header or footer
  return was === "after" ? [at[1], Infinity] : [at[0], anchor.start.offset];
}

/** The suggestions to show somebody in the order of the text, one for what is settled together. */
export function suggestionCards(doc: Document, review: ReviewLayer, call?: Call): SuggestionCard[] {
  const whole = wholes(review);
  const together = new Map<string, Suggestion[]>();
  for (const s of review.suggestions) {
    const all = together.get(whole(s));
    if (all) all.push(s);
    else together.set(whole(s), [s]);
  }
  const places = placesIn(doc.blocks);
  return shownSuggestions(doc, review)
    .map((suggestion) => ({ suggestion, place: placeOf(places, suggestion) }))
    .sort((a, b) => a.place[0] - b.place[0] || a.place[1] - b.place[1] || 0)
    .map(({ suggestion }) => ({ suggestion, ...describeSuggestions(doc, together.get(whole(suggestion))!, call) }));
}
