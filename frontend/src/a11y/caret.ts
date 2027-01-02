// What a screen reader should say when the caret has moved. The text is painted on a canvas,
// so a screen reader can't follow the caret by itself as it does in an ordinary text field.
// This works out what it would have said there: the character after a step of one, the word
// after a jump within the line, else the line, and what kind of place one has come to.
//
// Pure: the mirror speaks it, and index.ts supplies the line and the page from the layout.

import { fieldName } from "../texts/inShared";
import type { Document, DocSelection, Paragraph, TableBlock } from "@cw/shared";
import { blockById, buildTableGrid, containerListOf, gridOriginOfCell, isCollapsed, locateParagraph, own, sliceRuns, textOfRuns, tokensIn, withTokenNames } from "@cw/shared";
import { headingLevelOf } from "./mirror";
import { say } from "../texts/en/spoken";

export interface CaretPlace {
  doc: Document;
  selection: DocSelection | null;
  /** The part of the paragraph on the caret's line. */
  line: { start: number; end: number } | null;
  /** The number on the page the caret is on. */
  page: string | null;
  /** The bullet or number in front of the paragraph. */
  marker?: string | undefined;
}

const graphemes = new Intl.Segmenter(undefined, { granularity: "grapheme" });
const wordParts = new Intl.Segmenter(undefined, { granularity: "word" });

const NAMES = { " ": "spoken.space", "\u00a0": "spoken.space", "\t": "spoken.tab", "\v": "spoken.lineBreak", "\ufffc": "spoken.object" } as const;
const spoken = (text: string): string => {
  const name = own(NAMES, text);
  return name ? say(name) : text;
};

const characterAt = (text: string, offset: number): string => {
  if (offset >= text.length) return say("spoken.endOfParagraph");
  const first = graphemes.segment(text.slice(offset))[Symbol.iterator]().next();
  return spoken(first.value!.segment);
};

/** The word a jump came to, or, where it stops behind words, the one it passed. */
const wordAt = (text: string, offset: number): string => {
  const words = wordParts.segment(text);
  const here = words.containing(offset);
  if (here?.isWordLike) return here.segment;
  const passed = words.containing(offset - 1);
  return passed?.isWordLike ? passed.segment : here ? spoken(here.segment) : say("spoken.endOfParagraph");
};

const isOneStep = (text: string, a: number, b: number): boolean => {
  const [from, to] = a < b ? [a, b] : [b, a];
  return graphemes.segment(text.slice(from))[Symbol.iterator]().next().value?.segment.length === to - from;
};

interface Cell {
  table: TableBlock;
  row: number;
  column: number;
}

function cellOf(doc: Document, blockId: string): Cell | null {
  const loc = locateParagraph(doc, blockId);
  if (loc?.kind !== "cell") return null;
  const table = containerListOf(doc, loc.where)[loc.bi];
  if (table?.kind !== "table") return null;
  // Cells that reach down from the rows above take up columns too.
  const column = (gridOriginOfCell(buildTableGrid(table), loc.ri, loc.ci)?.col ?? loc.ci) + 1;
  return { table, row: loc.ri + 1, column };
}

const columnsOf = (table: TableBlock): number => Math.max(0, ...table.rows.map((r) => r.cells.reduce((n, c) => n + (c.colSpan ?? 1), 0)));

const REGIONS = { header: "spoken.header", headerFirst: "spoken.header", headerEven: "spoken.header", footer: "spoken.footer", footerFirst: "spoken.footer", footerEven: "spoken.footer" } as const;
function regionOf(doc: Document, blockId: string): string {
  const loc = locateParagraph(doc, blockId);
  if (!loc) return "";
  if (loc.kind === "band") return say(REGIONS[loc.band]);
  return loc.kind === "footnote" ? say("spoken.footnote") : loc.kind === "endnote" ? say("spoken.endnote") : loc.kind === "shape" ? say("spoken.textBox") : "";
}

/** The line, after what is new about where it is. */
function arrival(from: CaretPlace | null, to: CaretPlace, para: Paragraph, text: string): string {
  const said: string[] = [];
  const oldId = from?.selection?.focus.blockId;
  if (from && to.page !== null && from.page !== null && from.page !== to.page) said.push(say("spoken.page", { page: to.page }));
  if (oldId !== para.id) {
    const region = regionOf(to.doc, para.id);
    const oldRegion = from && oldId ? regionOf(from.doc, oldId) : "";
    if (region !== oldRegion) said.push(region || say("spoken.document"));
    const cell = cellOf(to.doc, para.id);
    const oldCell = from && oldId ? cellOf(from.doc, oldId) : null;
    if (cell) {
      if (oldCell?.table.id !== cell.table.id) {
        const about = cell.table.description ?? cell.table.caption;
        said.push(say("spoken.table", { rows: say("spoken.tableRows", { n: cell.table.rows.length }), columns: say("spoken.tableColumns", { n: columnsOf(cell.table) }) }), ...(about ? [about] : []));
      }
      if (oldCell?.table.id !== cell.table.id || oldCell.row !== cell.row || oldCell.column !== cell.column) said.push(say("spoken.cell", { row: cell.row, column: cell.column }));
    } else if (oldCell) said.push(say("spoken.outOfTable"));
    const level = headingLevelOf(to.doc, para.style.namedStyle);
    if (level !== null) said.push(level === 0 ? say("spoken.title") : say("spoken.heading", { level }));
    if (para.style.list) said.push(to.marker && /[\p{L}\p{N}]/u.test(to.marker) ? to.marker : say("spoken.bullet"));
  }
  const line = textOfRuns(withTokenNames(to.doc, para, to.line ? sliceRuns(para.runs, to.line.start, to.line.end) : para.runs, fieldName));
  const readable = line.replaceAll("\ufffc", ` ${say("spoken.object")} `).replace(/\s+/g, " ").trim();
  said.push(readable || say("spoken.blank"));
  return said.join(", ");
}

/** What to say about the caret going from one place to another, or null for nothing. Typed
 *  text isn't said: screen readers echo the keys themselves. */
export function describeCaretMove(from: CaretPlace | null, to: CaretPlace): string | null {
  const sel = to.selection;
  if (!sel || !isCollapsed(sel)) return null;
  const { blockId, offset } = sel.focus;
  const para = blockById(to.doc, blockId);
  if (!para) return null;
  const text = textOfRuns(para.runs);
  const old = from?.selection?.focus;
  if (!from || !old) return arrival(null, to, para, text);

  if (old.blockId !== blockId) return arrival(from, to, para, text);

  const before = from.doc === to.doc ? para : blockById(from.doc, blockId);
  if (before && before !== para) {
    const was = textOfRuns(before.runs);
    const gone = was.length - text.length;
    // Something deleted at the caret: say what went, as for a key that was pressed.
    if (gone > 0 && was.slice(0, offset) + was.slice(offset + gone) === text) {
      const removed = textOfRuns(withTokenNames(from.doc, before, sliceRuns(before.runs, offset, offset + gone), fieldName));
      return removed.length > 60 ? say("spoken.deletedWords", { n: removed.trim().split(/\s+/).length }) : say("spoken.deleted", { what: spoken(removed) });
    }
    return null;
  }

  if (old.offset === offset) return null;
  const token = tokensIn(to.doc, para).find((t) => t.start === offset);
  if (token) return fieldName(token.text);
  // By the lines, not the offset: where a line wraps, one offset ends it and starts the next.
  const sameLine = !!to.line && from.line?.start === to.line.start;
  if (isOneStep(text, old.offset, offset)) return characterAt(text, offset);
  if (!sameLine) return arrival(from, to, para, text);
  // At the end of the line it was the End key, unless only its last word was passed.
  const last = offset === to.line!.end ? wordParts.segment(text).containing(offset - 1) : undefined;
  const end = last !== undefined && old.offset < last.index - 1;
  return offset === to.line!.start || end ? characterAt(text, offset) : wordAt(text, offset);
}
