// What a version that people already have makes of what this one writes. Somebody may have
// a tab open for days, and a server may be older than the editor. Both keep on applying the
// operations of a document, and an older server stores what comes out.
import { describe, expect, it } from "vitest";
import type { BookmarkRange, CharStyle, CustomBlock, Document, EquationBlock, FieldDef, FieldSpec, ImageBlock, Paragraph, SectionBreakType, SectionPatch, SectionProps, ShapeBlock, TocEntryRef } from "./model/document";
import type { MathMatrix, MathNary } from "./model/math";
import { evaluateField } from "./fieldEval";
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE } from "./model/defaults";
import { applyOp, type Op, type SectionGeometry } from "./model/ops";
import { applyOps } from "./replay";
import { MISSING_REFERENCE, resolveReferences } from "./references";
import { defaultStylesheet, type NamedStyle } from "./model/stylesheet";
import { textOfRuns } from "./model/text";
import { isKnownTo } from "./older";
import { completeOp } from "./shareOps";
import { transformOps } from "./transform";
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
const LATER: Record<Exclude<Op["type"], keyof Version1>, number> = { setWordGoal: 2, setTocList: 2, setWatermark: 2, setSource: 2, setCitationSettings: 2, setStyle: 2, setDefaultStyle: 2 };

/** Fields that an operation of version 1 has got since. There may be none that says
 *  anything about the document: a version that doesn't know the field carries the operation out
 *  without it, and gets something else. */
type NewFields = { [T in keyof Version1]: Exclude<keyof Extract<Op, { type: T }>, "type" | Version1[T][number] | NotForTheDocument> }[keyof Version1];
/** Carrying the operation out doesn't need these. `suggestion` and `back` are for the review layer, the others
 *  tell the server how to fit it to others. (With `moved`, comments and bookmarks stay on the block,
 *  too. In a version that doesn't know it, they go to the next one until it loads the document again.) */
type NotForTheDocument = "breakChanges" | "change" | "changes" | "after" | "before" | "moved" | "index" | "suggestion" | "back" | "replaced" | "kept" | "continues";
const noNewFields: [NewFields] extends [never] ? true : NewFields = true;

/** What a document can hold since version 1, by where it is, and what an older version makes
 *  of it. It keeps what it doesn't know, so what counts is whether it carries on rightly. Each
 *  has been looked at: add here only after doing the same (docs/PROTOCOL.md). */
interface Released {
  text: "fontFamily" | "fontFamilyComplexScript" | "fontFamilyEastAsia" | "lang" | "fontSizePx" | "bold" | "italic" | "underline" | "underlineStyle" | "underlineColor" | "strikethrough" | "color" | "hidden" | "letterSpacingPx" | "highlightColor" | "highlightCleared" | "verticalAlign" | "link" | "footnoteRef" | "endnoteRef" | "sdtPath" | "fieldId" | "charStyleId" | "equation" | "rtl" | "doubleStrikethrough" | "positionPx" | "kerningMinPx" | "widthScalePct" | "emphasisMark" | "outline" | "shadow" | "emboss" | "imprint" | "runBorder" | "fitTextPx" | "caps" | "smallCaps" | "snapToGrid" | "symbol";
  tocEntry: "targetId" | "level";
  object: "kind" | "id" | "revision" | "src" | "mediaId" | "externalSrc" | "widthPx" | "heightPx" | "crop" | "alt" | "align" | "rotation" | "wrap" | "anchor" | "fieldId" | "sdtPath" | "drawingId" | "geometry" | "group" | "fill" | "stroke" | "text" | "equation" | "scale" | "customType" | "data";
  document: "section" | "blocks" | "stylesheet" | "lists" | "tableStyles" | "footnotes" | "endnotes" | "sdts" | "bookmarks" | "tocInstruction" | "tocAnchorBlockId" | "fields" | "defaultTabStopPx" | "compatSettings" | "docId" | "parts" | "carried";
  section: "carried" | "pageWidthPx" | "pageHeightPx" | "marginPx" | "columns" | "pageNumberStart" | "pageColorHex" | "pageBorders" | "headerDistancePx" | "footerDistancePx" | "lineNumbering" | "breakType" | "header" | "footer" | "headerFirst" | "headerEven" | "footerFirst" | "footerEven";
  bookmark: "start" | "end";
  breakType: "nextPage" | "evenPage" | "oddPage";
  field: "PAGE" | "NUMPAGES" | "DATE" | "TIME" | "IF" | "REF" | "PAGEREF";
  pages: "type" | "numFmt";
  reference: "type" | "bookmark";
  definition: "id" | "instruction" | "name" | "kind" | "spec";
  matrix: "type" | "rows" | "colAlign";
  sum: "type" | "op" | "sub" | "sup" | "body" | "hideOp";
}
type ObjectField = keyof ImageBlock | keyof ShapeBlock | keyof EquationBlock | keyof CustomBlock;
type Field<T extends FieldSpec["type"]> = keyof Extract<FieldSpec, { type: T }>;
const HOLDS_MORE: {
  text: Record<Exclude<keyof CharStyle, Released["text"]>, string>;
  tocEntry: Record<Exclude<keyof TocEntryRef, Released["tocEntry"]>, string>;
  object: Record<Exclude<ObjectField, Released["object"]>, string>;
  document: Record<Exclude<keyof Document, Released["document"]>, string>;
  section: Record<Exclude<keyof SectionProps | keyof SectionPatch | keyof SectionGeometry, Released["section"]>, string>;
  bookmark: Record<Exclude<keyof BookmarkRange, Released["bookmark"]>, string>;
  breakType: Record<Exclude<SectionBreakType, Released["breakType"]>, string>;
  field: Record<Exclude<FieldSpec["type"], Released["field"]>, string>;
  pages: Record<Exclude<Field<"PAGE"> | Field<"NUMPAGES">, Released["pages"]>, string>;
  reference: Record<Exclude<Field<"REF"> | Field<"PAGEREF">, Released["reference"]>, string>;
  definition: Record<Exclude<keyof FieldDef, Released["definition"]>, string>;
  matrix: Record<Exclude<keyof MathMatrix, Released["matrix"]>, string>;
  sum: Record<Exclude<keyof MathNary, Released["sum"]>, string>;
} = {
  text: { noProof: "checks the spelling there", noteMark: "shows the mark, and a number in its place once a note comes or goes there", carried: "kept, and a .docx saved there names the fonts" },
  tocEntry: { tocId: "shows it with its page; updating the contents there takes the list away (undo brings it back)", number: "shows the stored text" },
  object: { carried: "kept, and a .docx saved there lacks it", spacing: "kept; the object has 9 pt above and below there, as all have, and a .docx saved there says none" },
  document: { watermark: "not shown, and kept", tocs: "kept", wordGoal: "kept", sumParagraphSpacing: "kept; the spaces are added up there in every document", sources: "kept, and a .docx saved there lacks them", citationSettings: "kept" },
  // setSectionProps names it: an older server would leave it out, so the editor doesn't offer it there.
  section: { pageNumberFormat: "shows 1, 2, 3; its page setup sends no format, which keeps it" },
  bookmark: { lost: "leaves the bookmark where its text was when that comes back", whole: "lost once it moves the start: see below" },
  breakType: { continuous: "starts a new page, and is kept" },
  field: { SEQ: "shows the stored text", STYLEREF: "shows the stored text", NOTEREF: "shows the stored text", MERGEFIELD: "shows the stored text", CITATION: "shows the stored text; what is typed at its end goes into it there, and is taken out again here" },
  pages: { ofSection: "shows the pages of the document" },
  reference: { show: "shows the stored text" },
  definition: { data: "kept, and a .docx saved there lacks it", startsBefore: "a .docx saved there has the field around whole paragraphs, as before", endsAfter: "as startsBefore", locked: "kept, and a .docx saved there has the field open" },
  matrix: { equations: "shows the parts of the equations in columns, and a .docx saved there has a matrix of them" },
  sum: { around: "shows the limits of a sum around it and those of an integral beside it, and a .docx saved there says nothing" },
};

/** The page numbers in text that version 1 fills in. It shows any other as it is. */
const PAGE_TOKENS = /^\{(page(:(roman|Roman|alpha|Alpha))?|pages)\}$/;

/** Applies operations as version 1 does. */
function released(doc: Document, ops: readonly Op[]): Document {
  let d = doc;
  for (const op of ops) {
    const known = (VERSION_1 as Record<string, readonly string[]>)[op.type];
    if (!known) continue; // applyOp has no case for it, and what doesn't apply is left out
    const heard = Object.fromEntries(Object.entries(op).filter(([k]) => k === "type" || known.includes(k)));
    if (op.type === "setSectionProps") heard.geometry = Object.fromEntries(Object.entries(op.geometry).filter(([k]) => !(k in HOLDS_MORE.section)));
    const res = applyOp(d, heard as Op);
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
const mine: NamedStyle = { id: "Mine", name: "Mine", type: "paragraph", char: {}, para: { align: "center" } };
const document = (): Document => ({
  section: { pageWidthPx: 800, pageHeightPx: 1000, marginPx: { top: 90, right: 90, bottom: 90, left: 90 } },
  blocks: [para("a", "Introduction"), para("b", "?", "f")], tocInstruction: ' TOC \\o "1-3" ', stylesheet: defaultStylesheet(),
});

describe("a version that has been released", () => {
  it("knows every field of the operations it knows", () => {
    expect(noNewFields).toBe(true);
    for (const [place, holds] of Object.entries(HOLDS_MORE)) for (const [name, why] of Object.entries(holds)) expect(why, `${place}.${name}`).not.toBe("");
    for (const version of Object.values(LATER)) {
      expect(version).toBeGreaterThan(MIN_PROTOCOL_VERSION);
      expect(version).toBeLessThanOrEqual(PROTOCOL_VERSION);
    }
  });

  it("makes the same document of text that is part of a suggestion", () => {
    const at = { blockId: "a", offset: 5 };
    for (const op of [{ type: "insertText", at, text: "xyz" }, { type: "insertRuns", at, runs: [{ text: "xyz", style: { ...DEFAULT_CHAR_STYLE, bold: true } }] }] as Op[]) {
      expect(released(document(), [op])).toEqual(applyOps(document(), [{ ...op, suggestion: "s" } as Op]));
    }
  });

  it("can fill in every page number that is stored", () => {
    const formats = [undefined, "arabic", "roman", "Roman", "alpha", "Alpha"] as const;
    const specs: FieldSpec[] = [...formats.flatMap((numFmt) => (["PAGE", "NUMPAGES"] as const).map((type) => ({ type, ...(numFmt ? { numFmt } : {}) }))), { type: "NUMPAGES", ofSection: true }];
    for (const spec of specs) {
      const shown = evaluateField(spec, DEFAULT_CHAR_STYLE, { now: new Date(0) });
      expect(shown.kind === "token" && shown.token, JSON.stringify(spec)).toMatch(PAGE_TOKENS);
    }
  });

  it("may type into a citation of another program, or delete a part of it, and it is the same field", () => {
    const def: FieldDef = { id: "f", instruction: " ADDIN ZOTERO_ITEM CSL_CITATION {} ", name: "ADDIN", kind: "builtin", data: ["AA=="] };
    const doc: Document = { ...document(), blocks: [para("b", "(Ray, 2020)", "f")], fields: { f: def } };
    const now = released(doc, [{ type: "insertText", at: { blockId: "b", offset: 4 }, text: "x" }, { type: "deleteRange", blockId: "b", start: 6, end: 12 }]);
    expect((now.blocks[0] as Paragraph).runs.map((r) => [r.text, r.style.fieldId])).toEqual([["(Rayx,", "f"]]);
    expect(now.fields).toEqual({ f: def });
  });

  it("gives text typed beside such a citation to it, and that is taken out again here", () => {
    const def: FieldDef = { id: "f", instruction: " ADDIN ZOTERO_ITEM CSL_CITATION {} ", name: "ADDIN", kind: "builtin" };
    const doc: Document = { ...document(), blocks: [para("b", "(Ray, 2020)", "f")], fields: { f: def } };
    const [cited] = (doc.blocks[0] as Paragraph).runs;
    const { fieldId: _, ...plain } = cited!.style;
    const typed = applyOp(doc, { type: "insertText", at: { blockId: "b", offset: 11 }, text: " says", style: plain }).doc;
    const restyled = released(typed, [{ type: "setRuns", blockId: "b", runs: [{ text: "(Ray, 2020) says", style: { ...cited!.style, bold: true } }] }]);
    expect((restyled.blocks[0] as Paragraph).runs.map((r) => [r.text, r.style.fieldId])).toEqual([["(Ray, 2020)", "f"], [" says", undefined]]);
  });

  it("keeps what a section holds since, whatever it changes there itself", () => {
    const doc: Document = { ...document(), watermark: { kind: "text", text: "DRAFT", fontFamily: "Arial", color: "#c0c0c0" } };
    doc.section = { ...doc.section, pageNumberFormat: "roman", breakType: "continuous" };
    const { pageWidthPx, pageHeightPx, marginPx } = doc.section;
    const none = { pageNumberStart: null, headerDistancePx: null, footerDistancePx: null, pageColorHex: null, pageBorders: null, lineNumbering: null };
    const columns = { count: 2, gapPx: 20 };
    const geometry: SectionGeometry = { ...none, pageWidthPx, pageHeightPx, marginPx, columns, breakType: "continuous" };
    expect(released(doc, [{ type: "setSectionProps", geometry }])).toEqual({ ...doc, section: { ...doc.section, columns } });
  });

  it("leaves the operations it doesn't know, and all else as it is", () => {
    const later: Record<keyof typeof LATER, Op[]> = {
      setWordGoal: [{ type: "setWordGoal", words: 500 }, { type: "setWordGoal", words: null }],
      setWatermark: [{ type: "setWatermark", watermark: { kind: "text", text: "DRAFT", fontFamily: "Arial", color: "#c0c0c0" } }, { type: "setWatermark", watermark: null }],
      setTocList: [{ type: "setTocList", tocId: "l", instruction: ' TOC \\c "Figure" ' }, { type: "setTocList", tocId: "l", instruction: null }],
      setSource: [{ type: "setSource", tag: "Ada20", source: { tag: "Ada20", type: "book", title: "On engines" } }, { type: "setSource", tag: "Ada20", source: null }],
      setStyle: [{ type: "setStyle", id: "Mine", style: mine }, { type: "setStyle", id: "Mine", style: null, unused: true }],
      setDefaultStyle: [{ type: "setDefaultStyle", id: "Heading1" }, { type: "setDefaultStyle", id: "Normal" }],
      setCitationSettings: [{ type: "setCitationSettings", settings: { style: "ieee" } }, { type: "setCitationSettings", settings: null }],
    };
    for (const ops of Object.values(later)) {
      expect(released(document(), ops.slice(0, 1))).toEqual(document());
      expect(applyOps(document(), ops.slice(0, 1))).not.toEqual(document());
      expect(applyOps(document(), ops)).toEqual(document());
    }
  });

  it("changes a style and takes away those made since, but text keeps its look and what the style was called", () => {
    const { namedStyle: _, ...plain } = (document().blocks[0] as Paragraph).style;
    const make: Op[] = [{ type: "setStyle", id: "Mine", style: mine }, { type: "setParaStyle", blockId: "a", patch: { ...plain, align: "center", namedStyle: "Mine" } }];
    const old = released(document(), make);
    const redefined = { ...old.stylesheet!, styles: old.stylesheet!.styles.map((s) => (s.id === "Heading1" ? { ...s, name: "Changed" } : s)) };
    const theirs: Op = { type: "setStylesheet", stylesheet: redefined };
    const now = applyOps(document(), [...make, theirs]);
    expect(now.stylesheet!.styles.map((s) => s.name)).toEqual(redefined.styles.map((s) => s.name));
    expect((now.blocks[0] as Paragraph).style).toMatchObject({ align: "center", namedStyle: "Mine" });
    // Made at the same time, it stays.
    expect(applyOps(document(), [theirs, ...transformOps(make, [theirs], "right")]).stylesheet!.styles.map((s) => s.name)).toEqual([...redefined.styles.map((s) => s.name), "Mine"]);
  });

  it("knows a restyle of only a part of the paragraph", () => {
    const op = completeOp(document(), { type: "setRuns", blockId: "a", runs: [{ text: "Intro", style: { ...DEFAULT_CHAR_STYLE, bold: true } }, { text: "duction", style: DEFAULT_CHAR_STYLE }] });
    expect(op).toMatchObject({ range: { start: 0, end: 5 }, runs: [{ text: "Intro" }] });
    expect(released(document(), [op])).toEqual(applyOps(document(), [op]));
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

it("is told to load the document anew for every operation that came later, and for no other", () => {
  const known = (type: string): boolean => isKnownTo(1, { ops: [{ type } as Op] });
  expect(Object.keys(LATER).filter(known)).toEqual([]);
  expect(Object.keys(VERSION_1).filter((type) => !known(type))).toEqual([]);
  expect(isKnownTo(2, { ops: Object.keys(LATER).map((type) => ({ type }) as Op) })).toBe(true);
});
