// What a version that people already have makes of what this one writes. Somebody may have
// a tab open for days, and a server may be older than the editor. Both keep on applying the
// operations of a document, and an older server stores what comes out.
import { describe, expect, it } from "vitest";
import type { BookmarkRange, Document, Paragraph } from "./model/document";
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE } from "./model/defaults";
import { applyOp, type Op } from "./model/ops";
import { applyOps } from "./replay";
import { MISSING_REFERENCE, resolveReferences } from "./references";
import { textOfRuns } from "./model/text";
import { MIN_PROTOCOL_VERSION, PROTOCOL_VERSION } from "./protocol";

/** The operations of protocol version 1, and all that they said. It is what was released:
 *  this list never changes. */
const VERSION_1 = {
  insertText: ["at", "text", "style"], insertRuns: ["at", "runs"], deleteRange: ["blockId", "start", "end"], setRuns: ["blockId", "runs", "range"],
  setParaStyle: ["blockId", "patch", "unset"], splitParagraph: ["at", "newBlockId", "newStyle", "newSdtPath", "tailAfter"],
  mergeParagraphs: ["firstBlockId", "second"], insertBlock: ["index", "block", "where"], removeBlock: ["blockId"],
  setImageProps: ["blockId", "patch"], setShapeProps: ["blockId", "patch"], setEquation: ["blockId", "equation"], setEquationAlign: ["blockId", "align"],
  setEquationScale: ["blockId", "scale"], setCustomBlockData: ["blockId", "data"], setTableRow: ["tableId", "rowIndex", "row"],
  setTableStructure: ["tableId", "rows", "colFractions"], setTableStyleRef: ["tableId", "styleId", "condOverrides"],
  setTableColFractions: ["blockId", "fractions"], setTableWidthMode: ["blockId", "mode"], setTablePreferredWidth: ["blockId", "width"],
  setTableAlign: ["blockId", "align"], setTableProps: ["blockId", "patch"], insertTableRow: ["tableId", "rowIndex", "row"], removeTableRow: ["tableId", "rowIndex"],
  setRowHeight: ["tableId", "rowIndex", "height"], insertTableColumn: ["tableId", "colIndex", "cells", "fractions"], removeTableColumn: ["tableId", "colIndex"],
  setStylesheet: ["stylesheet"], setTableStyleSheet: ["tableStyles"], setListDefinition: ["listId", "def"], setSectionProps: ["geometry"],
  setSectionBand: ["band", "blocks"], setFootnote: ["noteId", "paras"], setEndnote: ["noteId", "paras"], setSdtProps: ["id", "props"], setField: ["id", "def"],
  setTocInstruction: ["instruction"], setBookmark: ["name", "range"], setDocument: ["doc"],
} as const;
type Version1 = typeof VERSION_1;

/** The operations that came later, and with which version of the protocol. The editor asks
 *  for that version (`serverProtocol`) before it sends one, and docs/PROTOCOL.md lists it. */
const LATER: Record<Exclude<Op["type"], keyof Version1>, number> = { setWordGoal: 2, setTocList: 2, setWatermark: 2 };

/** Fields that an operation of version 1 has got since. There may be none: a version that
 *  doesn't know the field carries the operation out without it, and gets something else. */
type NewFields = { [T in keyof Version1]: Exclude<keyof Extract<Op, { type: T }>, "type" | Version1[T][number]> }[keyof Version1];
const noNewFields: [NewFields] extends [never] ? true : NewFields = true;

/** Applies operations as version 1 does. */
function released(doc: Document, ops: readonly Op[]): Document {
  let d = doc;
  for (const op of ops) {
    const known = (VERSION_1 as Record<string, readonly string[]>)[op.type];
    if (!known) continue; // applyOp has no case for it, and what doesn't apply is left out
    const res = applyOp(d, Object.fromEntries(Object.entries(op).filter(([k]) => k === "type" || known.includes(k))) as Op);
    d = res.doc;
    if (!d.bookmarks) continue;
    const moved = Object.entries(d.bookmarks).map(([name, r]): [string, BookmarkRange] => [name, { start: res.mapPosition(r.start), end: res.mapPosition(r.end) }]);
    if (moved.some(([name, r]) => JSON.stringify([r.start, r.end]) !== JSON.stringify([d.bookmarks![name]!.start, d.bookmarks![name]!.end]))) d = { ...d, bookmarks: Object.fromEntries(moved) };
  }
  return d;
}

const para = (id: string, text: string, fieldId?: string): Paragraph => ({
  kind: "paragraph", id, revision: 0, runs: [{ text, style: { ...DEFAULT_CHAR_STYLE, ...(fieldId ? { fieldId } : {}) } }], style: { ...DEFAULT_PARA_STYLE },
});
const document = (): Document => ({
  section: { pageWidthPx: 800, pageHeightPx: 1000, marginPx: { top: 90, right: 90, bottom: 90, left: 90 } },
  blocks: [para("a", "Introduction"), para("b", "?", "f")], tocInstruction: ' TOC \\o "1-3" ',
});

describe("a version that has been released", () => {
  it("knows every field of the operations it knows", () => {
    expect(noNewFields).toBe(true);
    for (const version of Object.values(LATER)) {
      expect(version).toBeGreaterThan(MIN_PROTOCOL_VERSION);
      expect(version).toBeLessThanOrEqual(PROTOCOL_VERSION);
    }
  });

  it("leaves the operations it doesn't know, and all else as it is", () => {
    const later: Record<keyof typeof LATER, Op[]> = {
      setWordGoal: [{ type: "setWordGoal", words: 500 }, { type: "setWordGoal", words: null }],
      setWatermark: [{ type: "setWatermark", watermark: { kind: "text", text: "DRAFT", fontFamily: "Arial", color: "#c0c0c0" } }, { type: "setWatermark", watermark: null }],
      setTocList: [{ type: "setTocList", tocId: "l", instruction: ' TOC \\c "Figure" ' }, { type: "setTocList", tocId: "l", instruction: null }],
    };
    for (const ops of Object.values(later)) {
      expect(released(document(), ops.slice(0, 1))).toEqual(document());
      expect(applyOps(document(), ops.slice(0, 1))).not.toEqual(document());
      expect(applyOps(document(), ops)).toEqual(document());
    }
  });

  const setup: Op[] = [
    { type: "setField", id: "f", def: { id: "f", name: "REF", kind: "builtin", instruction: " REF _Ref1 \\h ", spec: { type: "REF", bookmark: "_Ref1" } } },
    { type: "setBookmark", name: "_Ref1", range: { start: { blockId: "a", offset: 0 }, end: { blockId: "a", offset: 12 }, whole: true } },
  ];
  const reads = (doc: Document): string => textOfRuns((resolveReferences(doc).doc.blocks.find((b) => b.id === "b") as Paragraph).runs);

  it("keeps cross-references whole when it stores the document", () => {
    for (const edits of [
      [], [{ type: "insertText", at: { blockId: "b", offset: 0 }, text: "x" }], [{ type: "insertText", at: { blockId: "a", offset: 5 }, text: "xyz" }],
      [{ type: "deleteRange", blockId: "a", start: 2, end: 5 }], [{ type: "insertText", at: { blockId: "a", offset: 12 }, text: " to it" }],
    ] as Op[][]) {
      const stored = released(document(), [...setup, ...edits]);
      expect(reads(stored), JSON.stringify(edits)).toBe(reads(applyOps(document(), [...setup, ...edits])));
      // And as anybody edits it later.
      const later: Op = { type: "insertText", at: { blockId: "a", offset: 3 }, text: "-" };
      expect(reads(applyOps(stored, [later])), JSON.stringify(edits)).toBe(reads(applyOps(document(), [...setup, ...edits, later])));
    }
    // One that this version has moved first. Moving its start, the older one forgets that it is whole.
    const moved = applyOps(document(), [...setup, { type: "insertText", at: { blockId: "a", offset: 5 }, text: "xyz" }]);
    expect(reads(released(moved, [{ type: "insertText", at: { blockId: "a", offset: 0 }, text: "-" }]))).toBe("Introxyzduction");
  });

  it("moves them with the text, as any bookmark, once it has forgotten that they are whole", () => {
    const insert = (offset: number, text: string): Op => ({ type: "insertText", at: { blockId: "a", offset }, text });
    const remove = (start: number, end: number): Op => ({ type: "deleteRange", blockId: "a", start, end });
    for (const [ops, text] of [
      [[insert(0, "An "), insert(15, " to it")], "Introduction to it"], [[insert(0, "An "), remove(8, 15)], "Intro"],
      [[insert(0, "An "), remove(0, 5)], "troduction"], [[insert(0, "An "), insert(8, "-")], "Intro-duction"],
      // A paragraph without text has nothing to refer to.
      [[remove(0, 12)], MISSING_REFERENCE],
    ] as [Op[], string][]) {
      expect(reads(released(document(), [...setup, ...ops])), JSON.stringify(ops)).toBe(text);
    }
    // For this version it is all of the paragraph, also when that was empty for a while.
    expect(reads(applyOps(document(), [...setup, remove(0, 12), insert(0, "Preface")]))).toBe("Preface");
  });
});
