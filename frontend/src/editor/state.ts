// Layer 5: editor core. One-way data flow:
// input -> command -> transaction -> applyOp* -> new EditorState -> layout -> paint (rAF).

import { bakeReview, type CharStyle, type Document, type ReviewLayer, type ReviewOp } from "@cw/shared";
import type { DocSelection } from "@cw/shared";
import type { Op } from "@cw/shared";

/** A rectangular block of table cells selected by dragging across them, in GRID
 *  coordinates (span-aware; see shared/tableGrid). Drives merge and the Borders &
 *  Shading editor. Distinct from the text `selection` — only one is active at a
 *  time. Body tables only for now. */
export interface CellSelection {
  tableId: string;
  anchor: { row: number; col: number };
  focus: { row: number; col: number };
}

/** Editing mode: full editing, suggestion/track-changes, or read-only view. */
export type EditMode = "edit" | "suggest" | "view";

export interface EditorState {
  doc: Document;
  selection: DocSelection | null;
  /** Active rectangular table-cell selection, if any (suppresses text selection). */
  cellSelection?: CellSelection | null;
  /** Style toggled at a collapsed caret — applied to the NEXT typed text and
   *  dropped when the caret moves (Word behavior). */
  pendingStyle?: Partial<CharStyle> | null;
  /** Others write in the document too, and it can have sources that aren't in `doc`. */
  shared?: boolean;
  /** While suggesting: then text that is deleted stays, struck through. */
  review?: ReviewLayer;
  /** What is suggested in the document, whoever writes and in whatever mode. */
  suggested?: ReviewLayer;
}

/** The document as it will read once all suggestions are accepted. A table of contents and the
 *  like are made from this one, as in Word. */
export const agreedDocument = ({ doc, suggested }: EditorState): Document => (suggested && suggested.suggestions.length > 0 ? bakeReview(doc, suggested, "accept") : doc);

export type TransactionOrigin =
  | "typing" // coalesces into one undo step
  | "command"
  | "paste"
  | "transient" // IME composition preview — bypasses the undo stack
  | "undo"
  | "redo";

export interface Transaction {
  ops: Op[];
  selectionAfter: DocSelection | null;
  /** The same if the text it deletes stays, because that is only suggested. */
  selectionIfKept?: DocSelection;
  origin: TransactionOrigin;
  /** Comments and suggestions that come with it, placed in the document as it is then. */
  reviewOps?: ReviewOp[];
}

/** What a header or footer can't have: a key of its message in texts/en/menus.ts. */
export type OnlyInText = "typingInBox" | "textBox" | "sources" | "caption" | "captions" | "sectionBreak" | "contents" | "footnote" | "endnote" | "pageBreak" | "columnBreak";

/** Commands are pure (state) -> Transaction | null. Keymap entries and toolbar
 *  buttons share this single code path, so editing is testable headless. */
export interface Command {
  (state: EditorState): Transaction | null;
  /** What it puts in, if a header or footer can't have that. */
  textOnly?: OnlyInText;
}
