// What headers and footers say goes by their page: a chapter's name in them (STYLEREF).
import "./test-canvas-setup";

import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import {
  applyOps, bakeReview, buildInstruction, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, makeDefaultStylesheet, MISSING_REFERENCE,
  type Block, type Document, type FieldSpec, type Paragraph, type ReviewLayer, type Run, type SectionPatch, type Suggestion, type TableBlock,
} from "@cw/shared";
import { runImport } from "../import/docx/pipeline";
import { runExport } from "../export/pipeline";
import { createLayoutEngine } from "./engine";
import type { LayoutTree, PlacedBlock } from "./layoutTree";

const textOf = (blocks: PlacedBlock[] | undefined): string[] =>
  (blocks ?? []).map((b) => b.lines.map((l) => l.fragments.map((f) => f.text).join("")).join(" ").replace(/\s+/g, "")).filter((s) => s !== "");
const headers = (tree: LayoutTree): string[] => tree.pages.map((p) => textOf(p.header).join(" "));

type Piece = string | [id: string, spec: FieldSpec];
const chapter = (level = 1, more: object = {}): FieldSpec => ({ type: "STYLEREF", level, ...more });

/** A document whose text is given as "# heading", "## heading", "---" for a page break, or a line. */
class Doc {
  fields: NonNullable<Document["fields"]> = {};
  private n = 0;
  para(pieces: Piece[], style: Partial<Paragraph["style"]> = {}, id = `p${this.n++}`): Paragraph {
    const runs = pieces.map((piece): Run => {
      if (typeof piece === "string") return { text: piece, style: { ...DEFAULT_CHAR_STYLE } };
      this.fields[piece[0]] = { id: piece[0], name: piece[1].type, kind: "builtin", instruction: buildInstruction(piece[1]), spec: piece[1] };
      return { text: "stored", style: { ...DEFAULT_CHAR_STYLE, fieldId: piece[0] } };
    });
    return { kind: "paragraph", id, revision: 0, runs, style: { ...DEFAULT_PARA_STYLE, ...style } };
  }
  blocks(text: string): Block[] {
    let pageBreakBefore = false;
    return text.split("\n").map((s) => s.trim()).filter(Boolean).flatMap((s) => {
      if (s === "---") {
        pageBreakBefore = true;
        return [];
      }
      const [, marks, rest] = s.match(/^(#*)\s*(.*)$/)!;
      const p = this.para([rest!], { ...(marks ? { namedStyle: `Heading${marks!.length}` } : {}), ...(pageBreakBefore ? { pageBreakBefore } : {}) }, rest);
      pageBreakBefore = false;
      return [p];
    });
  }
  make(text: string, header: Piece[], more: Partial<Document["section"]> = {}): Document {
    const blocks = this.blocks(text);
    return {
      section: { pageWidthPx: 500, pageHeightPx: 400, marginPx: { top: 60, right: 50, bottom: 60, left: 50 }, headerDistancePx: 20, header: [this.para(header, {}, "head")], ...more },
      blocks, fields: this.fields, stylesheet: makeDefaultStylesheet(),
    };
  }
}
const make = (text: string, header: Piece[], more: Partial<Document["section"]> = {}): Document => new Doc().make(text, header, more);

describe("a file of Word's with chapter names in its headers", () => {
  const bytes = new Uint8Array(readFileSync(new URL("../import/docx/__fixtures__/real-word-chapter-headers.docx", import.meta.url)));
  // As Word printed it, but for the spaces.
  const PRINTED = [
    "first=Rivers / ;",
    "even=Chapter 1.a) Sources; from=Rivers; to=Rivers;",
    "chapter=Rivers; number=Chapter 1; last=Rivers; part=A Study of Rivers;",
    "even=Chapter 1.a) Sources; from=Rivers; to=Rivers;",
    "chapter=Rivers; number=Chapter 1; last=Rivers; part=A Study of Rivers;",
    "even=Chapter 3.a) Tides; from=Lakes; to=Seas;",
    "chapter=Seas; number=Chapter 3; last=Seas; part=A Study of Rivers;",
    "even=Chapter 3.a) Tides; from=Seas; to=Seas;",
    "chapter=Glossary; number=Chapter 4; last=Glossary; part=A Study of Rivers;",
  ];

  it("has on each page what Word has there, also once it is saved", async () => {
    const printed = PRINTED.map((s) => s.replace(/ /g, ""));
    const all = (doc: Document): string[] => headers(createLayoutEngine().layout(doc)).map((s) => s.replace(/ /g, ""));
    const { doc } = runImport(bytes);
    expect(all(doc)).toEqual(printed);
    expect(all(runImport((await runExport(doc, "docx", {})).bytes).doc)).toEqual(printed);
  });
});


describe("a chapter's name in a header", () => {
  const TEXT = `
    front
    ---
    # One
    ---
    more
    ---
    # Two
    # Three
    ---
    end`;
  const laid = (doc: Document): string[] => headers(createLayoutEngine().layout(doc));

  it("is the first on the page, else the last before it, and before all of them the first", () => {
    expect(laid(make(TEXT, [["f", chapter()], " to ", ["l", chapter(1, { last: true })]]))).toEqual(["OnetoOne", "OnetoOne", "OnetoOne", "TwotoThree", "ThreetoThree"]);
  });

  it("follows the text, with no edit to the header", () => {
    const engine = createLayoutEngine();
    const doc = make(TEXT, [["f", chapter()]]);
    engine.layout(doc);
    const renamed = applyOps(doc, [{ type: "insertText", at: { blockId: "Two", offset: 3 }, text: "B" }]);
    expect(headers(engine.layout(renamed))).toEqual(["One", "One", "One", "TwoB", "Three"]);
    const fewer = applyOps(renamed, [{ type: "removeBlock", blockId: "Two" }]);
    expect(fewer.section).toBe(doc.section);
    expect(headers(engine.layout(fewer))).toEqual(["One", "One", "Three", "Three"]); // "Two" had the page break
  });

  it("goes with a heading that is pushed to the next page", () => {
    const doc = make(`# One\n${"line\n".repeat(4)}# Two`, [["f", chapter(1, { last: true })]]);
    const engine = createLayoutEngine();
    expect(headers(engine.layout(doc))).toEqual(["Two"]);
    const more = new Doc().blocks("a\nb\nc\nd\ne\nf");
    const longer = applyOps(doc, more.map((block, i) => ({ type: "insertBlock" as const, index: 1 + i, block: { ...block, id: `new${i}` } })));
    expect(headers(engine.layout(longer))).toEqual(["One", "Two"]);
  });

  it("is that of a heading in a table or a text box too", () => {
    const d = new Doc();
    const doc = d.make("# One\n---\ntext", [["f", chapter()]]);
    const cell = d.para(["In a cell"], { namedStyle: "Heading1" });
    const table = { kind: "table", id: "t", revision: 0, rows: [{ cells: [{ id: "c", blocks: [cell] }] }] } as unknown as TableBlock;
    expect(laid({ ...doc, blocks: [...doc.blocks, table] })).toEqual(["One", "Inacell"]);
  });

  it("can be its number, or be found by a style of one's own, of a paragraph or of a word", () => {
    const d = new Doc();
    const doc = d.make("## Sub\nalpha beta", [["n", chapter(1, { number: true })], "|", ["s", { type: "STYLEREF", level: 0, style: "part title" }], "|", ["t", { type: "STYLEREF", level: 0, style: "Term", last: true }]]);
    doc.stylesheet!.styles.push({ id: "PartX", name: "Part Title", char: {}, para: {} }, { id: "TermX", name: "Term", type: "character", char: {}, para: {} });
    const term = (text: string): Run => ({ text, style: { ...DEFAULT_CHAR_STYLE, charStyleId: "TermX" } });
    const words: Paragraph = { ...d.para([]), runs: [term("al"), term("pha"), { text: " and ", style: DEFAULT_CHAR_STYLE }, term("beta")] };
    expect(laid({ ...doc, blocks: [...doc.blocks, d.para(["The Part"], { namedStyle: "PartX" }), words] })).toEqual(["0|ThePart|beta"]);
  });

  it("is found by the name that another language has for the heading", () => {
    const of = (style: string): string[] => laid(make("# One\n## Sub", [["f", { type: "STYLEREF", level: 0, style }]]));
    for (const name of ["Überschrift 1", "Titre 1", "Título 1", "Заголовок 1", "标题 1", "見出し 1"]) expect(of(name), name).toEqual(["One"]);
    expect(of("Überschrift 2")).toEqual(["Sub"]);
    expect(of("No such style"), "keeps what it said").toEqual(["stored"]);
  });

  it("is missed where there is none, and empty where the heading is", () => {
    expect(laid(make("text", [["f", chapter()]]))).toEqual([MISSING_REFERENCE.replace(/ /g, "")]);
    const doc = make("# One\n---\n# Two", ["Chapter: ", ["f", chapter()]]);
    const empty = applyOps(doc, [{ type: "deleteRange", blockId: "Two", start: 0, end: 3 }]);
    expect(laid(empty)).toEqual(["Chapter:One", "Chapter:"]);
  });

  it("counts a heading that is suggested, and one suggested to go, until that is decided", () => {
    const doc = make("# One\n---\n# Two\n---\n# Three", [["f", chapter()]]);
    const mark = (blockId: string, kind: Suggestion["kind"]): Suggestion =>
      ({ id: blockId, kind, anchor: { start: { blockId, offset: 0 }, end: { blockId, offset: blockId.length } }, author: { id: "ada", firstName: "Ada", lastName: "" }, createdAt: 1 });
    const review: ReviewLayer = { docId: "", baseVersion: 0, suggestions: [mark("Two", "insert"), mark("Three", "delete")], threads: [] };
    expect(laid(doc)).toEqual(["One", "Two", "Three"]);
    expect(laid(bakeReview(doc, review, "accept")).slice(0, 2)).toEqual(["One", "Two"]);
    expect(laid(bakeReview(doc, review, "accept"))).not.toContain("Three");
    expect(laid(bakeReview(doc, review, "reject"))).not.toContain("Two");
    expect(laid(bakeReview(doc, review, "reject"))).toContain("Three");
  });

  it("goes on through sections, each with its own header or that of the document", () => {
    const d = new Doc();
    const own: SectionPatch = { header: [d.para(["own: ", ["o", chapter()]])], headerFirst: [d.para(["first: ", ["p", chapter()]])] };
    const doc = d.make("front\n---\n# One\n---\nend\n---\nnext\n---\n# Two", [["f", chapter()]]);
    const blocks = doc.blocks.map((b) => (b.id === "end" ? { ...b, style: { ...(b as Paragraph).style, sectionBreak: { type: "nextPage" as const, props: own } } } : b) as Block);
    expect(laid({ ...doc, blocks })).toEqual(["first:One", "own:One", "own:One", "One", "Two"]);
  });

  describe("on two lines", () => {
    const LONG = "A chapter whose name is so very long that it takes two lines or even three of them in the header";
    const doc = (at: number): Document => {
      const lines = Array.from({ length: 40 }, (_, i) => (i === 0 ? "# One" : i === at ? `# ${LONG}` : `line ${i}`));
      return make(lines.join("\n"), [["f", chapter(1, { last: true })]], { marginPx: { top: 40, right: 50, bottom: 40, left: 50 } });
    };

    it("leaves room for it on every page, wherever the page ends", () => {
      const engine = createLayoutEngine();
      for (let at = 5; at < 30; at++) {
        const tree = engine.layout(doc(at));
        const on = tree.pages.findIndex((p) => p.blocks.some((b) => b.blockId === LONG));
        expect(headers(tree), `heading ${at}`).toEqual(tree.pages.map((_, i) => (i < on ? "One" : LONG.replace(/ /g, ""))));
        expect(tree.pages[on]!.header![0]!.lines.length).toBeGreaterThan(1);
        expect(new Set(tree.pages.map((p) => p.contentTopPx)).size).toBe(1);
        for (const p of tree.pages) for (const b of p.header!) for (const l of b.lines) expect(b.y + l.y + l.height).toBeLessThanOrEqual(p.contentTopPx);
        // The same whatever was laid out before.
        expect(JSON.stringify(createLayoutEngine().layout(doc(at)).pages)).toBe(JSON.stringify(tree.pages));
      }
    });
  });

  it("gives a place in the header as one of the model, while that is edited", () => {
    const doc = make(TEXT, ["In ", ["f", chapter()], " now"]);
    const tree = createLayoutEngine().layout(doc, undefined, { rawBand: "header" });
    expect(headers(tree)).toEqual(["InOnenow", "InOnenow", "InOnenow", "InTwonow", "InThreenow"]);
    for (const page of tree.pages) {
      const [b] = page.header!;
      expect(b!.blockId).toBe("head");
      expect(b!.lines[0]!.fragments.at(-1)!.endOffset).toBe("In stored now".length);
    }
  });
});
