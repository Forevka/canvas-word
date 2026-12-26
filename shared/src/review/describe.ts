// What the list of suggestions says about each: a name, and what it deletes, since a deleted
// paragraph, table or row isn't in the document any more.

import { textOfBlocks, textOfRow } from "../compare/align";
import { everyBlock } from "../compare/compareDocuments";
import type { Block, Document, Run, TableRow } from "../model/document";
import { blockExists, textOfRuns } from "../model/text";
import { sliceRuns } from "../model/ops";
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
}

const OBJECTS: Record<Block["kind"], string> = { paragraph: "paragraph", table: "table", image: "picture", shape: "shape", equation: "formula", custom: "object" };
const nameOf = (b: Block): string => (b.kind === "shape" && b.text ? "text box" : OBJECTS[b.kind]);

function titleOf(s: Suggestion): string {
  if (s.kind === "insert") return "Insertion";
  if (s.kind === "delete") return "Deletion";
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
function titleOfAll(all: readonly Suggestion[]): string {
  const titles = [...new Set(all.map(titleOf))];
  if (titles.length === 1) return titles[0]!;
  if (titles.includes("Page layout")) return "Page layout";
  return titles.every((t) => DELETES.test(t)) ? "Deletion" : titles.every((t) => INSERTS.test(t)) ? "Insertion" : "Change";
}

/** Without the numbers of notes, and what stands for a formula. */
const textOf = (runs: readonly Run[]): string =>
  runs.map((r) => (r.style.footnoteRef || r.style.endnoteRef ? "" : r.text)).join("").replaceAll("\uFFFC", "");

/** What a row or column has of its own: a merged cell that goes on beside it stays. */
function textOfLine(rows: readonly TableRow[], axis: Axis, index: number): string {
  const lines = linesOf(rows, axis);
  const own = new Set((lines[index] ?? []).filter((c) => c && !lines[index - 1]?.includes(c) && !lines[index + 1]?.includes(c)));
  return [...own].map((c) => textOfBlocks(c!.blocks, textOf)).join(axis === "row" ? "\t" : "\n");
}

/** What a record took out of the document. */
function removed({ structural }: Suggestion, alone: boolean): string {
  const { op, inverse } = structural ?? {};
  if (op?.type === "removeBlock" && inverse?.type === "insertBlock") {
    const { block } = inverse;
    return textOfBlocks([block], textOf) || (alone || block.kind === "paragraph" ? "" : `(${nameOf(block)})`);
  }
  if (op?.type === "removeTableRow" && inverse?.type === "insertTableRow") return textOfRow(inverse.row, textOf);
  if (op?.type === "removeTableColumn" && inverse?.type === "setTableStructure") {
    return textOfLine(inverse.rows, "column", op.colIndex);
  }
  if (op?.type === "setTableStructure" && inverse?.type === "setTableStructure") {
    const { row, column } = op.change ?? {};
    return row && !row.back ? textOfLine(inverse.rows, "row", row.index) : column && !column.back ? textOfLine(inverse.rows, "column", column.index) : "";
  }
  return "";
}

/** What the suggestions delete, in the order in which it is or was in the document. */
function deletedBy(doc: Document, all: readonly Suggestion[]): string {
  const parts = all.filter((s) => s.kind === "delete").flatMap((s) => rangesOf(s).flatMap((r) => stretches(doc, r)));
  // What is put in again is only moved.
  const back = new Set(all.flatMap(({ structural }) => (structural?.op.type === "insertBlock" ? [structural.op.block.id] : [])));
  const gone = all.filter(({ structural }) => structural?.op.type !== "removeBlock" || !back.has(structural.op.blockId)).map((s) => ({ s, text: removed(s, all.length === 1) })).filter((x) => x.text.trim());
  const texts = parts.map(({ p, from, to }) => ({ id: p.id, at: from, text: textOf(sliceRuns(p.runs, from, to)) }));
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
export const describeSuggestions = (doc: Document, all: readonly Suggestion[]): Omit<SuggestionCard, "suggestion"> => ({ title: titleOfAll(all), deleted: deletedBy(doc, all) });

/** The suggestions to show somebody, one for what is settled together. */
export function suggestionCards(doc: Document, review: ReviewLayer): SuggestionCard[] {
  const whole = wholes(review);
  const together = new Map<string, Suggestion[]>();
  for (const s of review.suggestions) {
    const all = together.get(whole(s));
    if (all) all.push(s);
    else together.set(whole(s), [s]);
  }
  return shownSuggestions(doc, review).map((suggestion) => ({ suggestion, ...describeSuggestions(doc, together.get(whole(suggestion))!) }));
}
