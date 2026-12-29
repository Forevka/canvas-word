import { applyEdit, applyOp, applyReviewOp, bakeReview, blankDocument, configureIds, DEFAULT_PARA_STYLE, emptyReview, rebaseReview, rejectSuggestion, shownSuggestions, textOfRuns, type Block, type DocSelection, type Document, type Op, type Paragraph, type ReviewLayer, type TableBlock } from "@cw/shared";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { writeFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { CONTENT_TYPES_XML, documentXml, headerPartXml, makeDocx, REL_TYPES, relsXml } from "../../import/docx/fixture";
import { adjustIndentCmd, applyHeading, deleteBackward, deleteTableRowCmd, insertColumnBreak, insertEquation, insertFragment, insertImage, insertInlineEquation, insertPageBreak, insertSectionBreak, insertTable, insertTableRowCmd, insertTextBox, reorderPageGroupCmd, setAlignment, setCharStyle, splitParagraph, toggleList } from "../../editor/commands";
import type { Command } from "../../editor/state";
import { sampleDoc } from "../../model/sampleDoc";
import { intercept } from "../intercept";
import { runExport } from "./exportReview";
import { runImport } from "./importReview";
import { by, CASES, del, ins, p, r, row, settle, table, wordText } from "./word";

type Reviewed = { doc: Document; review: ReviewLayer };
const open = (bytes: Uint8Array): Reviewed & { warnings: string[] } => {
  const res = runImport(bytes, undefined, { tracked: true, collectMediaBytes: true });
  return { doc: res.doc, review: res.review!, warnings: res.warnings.map((w) => w.code) };
};
const texts = (blocks: Block[]): string[] => blocks.flatMap((b) => (b.kind === "paragraph" ? [textOfRuns(b.runs)] : b.kind === "table" ? b.rows.flatMap((x) => x.cells.flatMap((c) => texts(c.blocks))) : []));
const save = async ({ doc, review }: Reviewed): Promise<{ bytes: Uint8Array; xml: string; warnings: string[] }> => {
  const { bytes, warnings } = await runExport(doc, "docx", {}, undefined, undefined, review);
  return { bytes, xml: strFromU8(unzipSync(bytes)["word/document.xml"]!), warnings: warnings.map((w) => w.code) };
};
/** What there is to decide, whatever ids things have. */
const summary = ({ doc, review }: Reviewed): string[] =>
  review.suggestions.map((s) => {
    const all = (function* list(blocks: Block[]): Generator<Block> { for (const b of blocks) { yield b; if (b.kind === "table") for (const x of b.rows) for (const c of x.cells) yield* list(c.blocks); } })(doc.blocks);
    const b = [...all].find((x): x is Paragraph => x.id === s.anchor.start.blockId && x.kind === "paragraph");
    return `${s.kind} ${s.kind === "structural" ? s.structural!.op.type : JSON.stringify(b && textOfRuns(b.runs).slice(s.anchor.start.offset, s.anchor.end.offset))} ${s.author.firstName} ${s.createdAt}`;
  }).sort();
const both = ({ doc, review }: Reviewed): [string[], string[]] => [texts(bakeReview(doc, review, "accept").blocks), texts(bakeReview(doc, review, "reject").blocks)];

describe("tracked changes for Word", () => {
  it.each(Object.entries(CASES))("%s: survives the way back, and Word gives the same result", async (_name, body) => {
    const first = open(makeDocx({ "[Content_Types].xml": CONTENT_TYPES_XML, "word/document.xml": documentXml(body) }));
    const { bytes, xml } = await save(first);
    expect([wordText(xml, "accept"), wordText(xml, "reject")]).toEqual(both(first));
    const again = open(bytes);
    expect(summary(again)).toEqual(summary(first));
    expect(both(again)).toEqual(both(first));
    expect(xml).not.toContain("_cwrev_");
  });

  // Those of one step used to be stored with the same time and nothing else to tell their order.
  describe.each(["as they are made now", "as they were stored before"])("over several paragraphs, %s", (when) => {
    const texted = ["Before.", "One text.", "Two text.", "Three text.", "After."];
    const file = documentXml(texted.map((t) => p(r(t))).join("") + table(...["a", "b", "c", "d"].map((t) => row([r(t), r(`${t}2`)]))) + p(r("End.")));
    const at = (d: Document, i: number, a: number, j: number, b: number): DocSelection => ({ anchor: { blockId: d.blocks[i]!.id, offset: a }, focus: { blockId: d.blocks[j]!.id, offset: b } });
    const command = (c: Command, ...where: [number, number, number, number]) => (d: Document): Op[] => c({ doc: d, selection: at(d, ...where) } as Parameters<Command>[0])!.ops;
    const lines = ["Three text.", "One text.", ""].map((text) => ({ kind: "paragraph", runs: [{ text, style: {} }], style: {} }));
    const paste = (i: number, offset: number) => (d: Document): Op[] => {
      const like = d.blocks[0] as Paragraph;
      const blocks = lines.map((b) => ({ ...b, runs: b.runs.map((x) => ({ ...x, style: like.runs[0]!.style })), style: like.style }));
      return command(insertFragment({ blocks, inline: false } as never), i, offset, i, offset)(d);
    };
    const tableId = (d: Document): string => d.blocks.find((b) => b.kind === "table")!.id;
    const steps: Record<string, ((d: Document) => Op[])[]> = {
      "whole paragraphs deleted": [command(deleteBackward(), 1, 0, 4, 0)],
      "deleted from the middle to the middle": [command(deleteBackward(), 0, 3, 3, 2)],
      "two deletions": [command(deleteBackward(), 1, 3, 2, 2), command(deleteBackward(), 1, 9, 2, 2)],
      "deleted within a paragraph that is then deleted": [command(deleteBackward(), 2, 4, 3, 2), command(deleteBackward(), 1, 2, 3, 2)],
      pasted: [paste(1, 4)],
      moved: [command(deleteBackward(), 1, 0, 3, 0), paste(2, 0)],
      "rows deleted": [(d) => [1, 1].map((rowIndex) => ({ type: "removeTableRow", tableId: tableId(d), rowIndex }))],
      "a table deleted with what is around it": [(d) => [5, 4, 3].map((i) => ({ type: "removeBlock", blockId: d.blocks[i]!.id }))],
      "a section divided and deleted across": [command(insertSectionBreak("nextPage"), 2, 4, 2, 4), command(deleteBackward(), 1, 2, 4, 3)],
    };
    it.each(Object.entries(steps))("%s", async (_name, edits) => {
      const first = open(makeDocx({ "[Content_Types].xml": CONTENT_TYPES_XML, "word/document.xml": file })).doc;
      let [doc, review] = [first, emptyReview("d")];
      for (const [i, edit] of edits.entries()) {
        const res = intercept({ ops: edit(doc), origin: "command" } as never, review, doc, { id: "ada", firstName: "Ada", lastName: "Lovelace" }, Date.UTC(2026, 5, 1) + i * 1000);
        for (const op of res.core.ops) {
          const next = applyEdit(doc, op);
          doc = next.doc;
          review = rebaseReview(review, next.mapPosition);
        }
        for (const op of res.reviewOps) review = applyReviewOp(review, op).layer;
      }
      if (when.endsWith("before")) for (const s of review.suggestions) if (s.structural) { delete s.structural.order; delete s.structural.was; }
      const { xml } = await save({ doc, review });
      expect(both({ doc, review })[1]).toEqual(texts(first.blocks));
      expect([wordText(xml, "accept"), wordText(xml, "reject")]).toEqual(both({ doc, review }));
    });
  });

  const start = (body: string): Document => open(makeDocx({ "[Content_Types].xml": CONTENT_TYPES_XML, "word/document.xml": documentXml(body) })).doc;
  const five = ["One.", "Two.", "Three.", "Four.", "Five."].map((t) => p(r(t))).join("");
  type Step = (d: Document) => Op[];
  const move = (from: number, to: number, before: number | null): Step => (d) =>
    reorderPageGroupCmd(d.blocks[from]!.id, d.blocks[to]!.id, before === null ? null : d.blocks[before]!.id)({ doc: d, selection: null } as never)!.ops;
  const type = (i: number, text: string): Step => (d) => [{ type: "insertText", at: { blockId: d.blocks[i]!.id, offset: 1 }, text }];
  const suggest = (doc: Document, ...steps: Step[]): Reviewed => suggestBy(doc, ...steps.map((step) => ["Ada", step] as const));
  const suggestBy = (doc: Document, ...steps: (readonly [who: string, Step])[]): Reviewed => {
    let review = emptyReview("d");
    for (const [i, [who, step]] of steps.entries()) {
      const res = intercept({ ops: step(doc), origin: "command" } as never, review, doc, { id: who, firstName: who, lastName: "Lovelace" }, Date.UTC(2026, 5, 1) + i * 1000);
      for (const op of res.core.ops) {
        const next = applyEdit(doc, op);
        doc = next.doc;
        review = rebaseReview(review, next.mapPosition);
      }
      for (const op of res.reviewOps) review = applyReviewOp(review, op).layer;
    }
    return { doc, review };
  };

  describe("a move rejected in the editor goes back between the same two paragraphs", () => {
    const back = ({ doc, review }: Reviewed, id: string): string[] => texts(rejectSuggestion(doc, review, id)!.ops.reduce((d, op) => applyEdit(d, op).doc, doc).blocks);
    const id = (now: Reviewed): string => now.review.suggestions.find((s) => s.author.id === "Ann")!.id;
    it.each<[string, Step, Step, string[]]>([
      ["after an Enter in one before it", move(3, 3, 1), (d) => splitParagraph()({ doc: d, selection: { anchor: { blockId: d.blocks[0]!.id, offset: 2 }, focus: { blockId: d.blocks[0]!.id, offset: 2 } } } as never)!.ops, ["On", "e.", "Two.", "Three.", "Four.", "Five."]],
      ["after an Enter in the one just before it", move(1, 1, 5), (d) => splitParagraph()({ doc: d, selection: { anchor: { blockId: d.blocks[0]!.id, offset: 2 }, focus: { blockId: d.blocks[0]!.id, offset: 2 } } } as never)!.ops, ["On", "e.", "Two.", "Three.", "Four.", "Five."]],
      ["after one before it was deleted", move(3, 3, 1), (d) => [{ type: "removeBlock", blockId: d.blocks[0]!.id }], ["Two.", "Three.", "Four.", "Five."]],
      ["after the next was moved away, too", move(1, 1, 5), (d) => move(1, 1, 0)(d), ["Three.", "One.", "Two.", "Four.", "Five."]],
      ["several", move(3, 4, 0), (d) => [{ type: "removeBlock", blockId: d.blocks[2]!.id }], ["Two.", "Three.", "Four.", "Five."]],
    ])("%s", (_name, moved, then, want) => {
      const doc = start(five + p(r("Six.")));
      const now = suggestBy(doc, ["Ann", moved], ["Ben", then]);
      expect(back(now, id(now))).toEqual([...want, "Six."]);
      expect(both(now)[1]).toEqual(texts(doc.blocks));
    });
  });

  describe("moved while suggesting", () => {
    const cases: Record<string, [string, Step[], moved: boolean]> = {
      "a paragraph": [five, [move(0, 0, 3)], true],
      "several": [five, [move(1, 2, 0)], true],
      "with a table": [p(r("One.")) + p(r("Two.")) + table(row([r("a"), r("b")])) + p(r("Four.")), [move(1, 2, 0)], true],
      "in front of a table": [p(r("One.")) + p(r("Two.")) + table(row([r("a"), r("b")])) + p(r("Four.")) + p(r("Five.")), [move(1, 1, 4)], true],
      "twice": [five, [move(0, 0, 2), move(1, 1, 4)], true],
      "and written in": [five, [move(0, 0, 3), type(2, "new")], false],
      "and divided": [five, [move(0, 0, 3), (d) => [{ type: "splitParagraph", at: { blockId: d.blocks[2]!.id, offset: 2 }, newBlockId: "half" }]], false],
    };
    it.each(Object.entries(cases))("%s", async (_name, [body, steps, moved]) => {
      const doc = start(body);
      const now = suggest(doc, ...steps);
      const { xml, warnings } = await save(now);
      expect(both(now)[1]).toEqual(texts(doc.blocks));
      expect([wordText(xml, "accept"), wordText(xml, "reject")]).toEqual(both(now));
      expect(xml.includes("<w:moveFrom ")).toBe(moved);
      expect(warnings).toEqual([]);
      // In front of a table, Word takes what follows the end of a range for a part of it.
      expect(xml).not.toMatch(/<w:move(?:From|To)RangeEnd [^>]*\/><w:(?:p|tbl)\b/);
      expect(xml).not.toContain("_cwrev_copy");
    });

    it("with a note: each place has its own, or Word can't open the file", async () => {
      const doc = start(five);
      const note = { ...(doc.blocks[0] as Paragraph), id: "text", runs: [{ ...(doc.blocks[0] as Paragraph).runs[0]!, text: "A note." }] };
      const first = doc.blocks[0] as Paragraph;
      doc.footnotes = { n: [note] };
      doc.blocks = [{ ...first, runs: [...first.runs, { text: "1", style: { ...first.runs[0]!.style, footnoteRef: "n" } }] }, ...doc.blocks.slice(1)];
      const { bytes, xml } = await save(suggest(doc, move(0, 0, 3)));
      const refs = [...xml.matchAll(/<w:footnoteReference [^>]*w:id="(\d+)"/g)].map((m) => m[1]);
      expect(new Set(refs).size).toBe(2);
      expect(strFromU8(unzipSync(bytes)["word/footnotes.xml"]!).match(/A note\./g)).toHaveLength(2);
    });

    it("begins a page as it did, when it is refused", async () => {
      const { xml } = await save(suggest(start(five), move(0, 0, 3)));
      expect(xml).toMatch(/<w:pageBreakBefore\/>(?:(?!<\/w:pPr>).)*<w:pPrChange [^>]*><w:pPr>(?:(?!pageBreakBefore|<\/w:pPr>).)*<\/w:pPr><\/w:pPrChange>/s);
    });
  });
  describe("paragraphs that got another style", () => {
    const heading = (i: number, level = 1): Step => (d) => applyHeading(level)({ doc: d, selection: { anchor: { blockId: d.blocks[i]!.id, offset: 0 }, focus: { blockId: d.blocks[i]!.id, offset: 0 } } } as never)!.ops;
    const looks = (doc: Document): unknown[] => doc.blocks.map((b) => b.kind === "paragraph" && [b.style.namedStyle ?? "Normal", b.runs.map((x) => [x.text, x.style.bold, x.style.color, Math.round(x.style.fontSizePx)])]);
    const paragraphWith = (xml: string, text: string): string => xml.match(/<w:p>.*?<\/w:p>/gs)!.find((x) => x.includes(text))!;
    /** Ours: the text looks as its style says, but for what is given. */
    const plain = (...runs: [text: string, look?: object][]): Document => {
      const blank = blankDocument();
      const own = (blank.blocks[0] as Paragraph).runs[0]!.style;
      const line = (id: string, of: [string, object?][]): Paragraph => ({ id, kind: "paragraph", revision: 0, style: { ...DEFAULT_PARA_STYLE }, runs: of.map(([text, look]) => ({ text, style: { ...own, ...look } })) });
      return { ...blank, blocks: [line("p0", runs), ...["One.", "Two.", "Three.", "Four."].map((text, i) => line(`p${i + 1}`, [[text]]))] };
    };
    const look = (style: object, i: number, a: number, b: number): Step => (d) => setCharStyle(style)({ doc: d, selection: { anchor: { blockId: d.blocks[i]!.id, offset: a }, focus: { blockId: d.blocks[i]!.id, offset: b } } } as never)!.ops;
    const [gone, came] = ["<w:del [^>]*><w:r><w:rPr>", "</w:rPr><w:delText[^>]*>and</w:delText></w:r></w:del><w:ins [^>]*><w:r>(?:<w:rPr/>)?<w:t[^>]*>and</w:t></w:r></w:ins>"];
    const survives = async (doc: Document, ...steps: Step[]): Promise<string> => {
      const now = suggest(doc, ...steps);
      expect(looks(bakeReview(now.doc, now.review, "reject"))).toEqual(looks(doc));
      const { bytes, xml, warnings } = await save(now);
      expect(warnings).toEqual([]);
      const again = open(bytes);
      for (const how of ["accept", "reject"] as const) expect(looks(bakeReview(again.doc, again.review, how)), how).toEqual(looks(bakeReview(now.doc, now.review, how)));
      return xml;
    };
    it("the text says nothing that the style says, or it keeps the new look in Word when that is rejected", async () => {
      const xml = paragraphWith(await survives(plain(["Terms and more"]), heading(0)), "Terms");
      expect(xml).toContain("<w:pPrChange ");
      expect(xml).toMatch(/<w:r>(?:<w:rPr\/>)?<w:t[^>]*>Terms and more<\/w:t><\/w:r>/);
    });
    it("words with a look of their own are deleted and added if only one style is bold, since Word would go back to the wrong look", async () => {
      for (const [own, xmlOf] of [[{ bold: true }, '<w:b w:val="1"/><w:bCs w:val="1"/>'], [{ color: "#ff0000" }, '<w:color w:val="ff0000"/>']] as const) {
        const xml = paragraphWith(await survives(plain(["Terms "], ["and", own], [" more"]), heading(0)), "Terms");
        expect(xml).toMatch(new RegExp(gone + xmlOf + came));
        expect(xml).not.toContain("<w:rPrChange ");
        expect(xml.match(/<w:delText/g)).toHaveLength(1);
      }
    });
    it("between two bold styles that is an ordinary change", async () => {
      const heads = suggest(plain(["Terms "], ["and"], [" more"]), heading(0));
      const doc = bakeReview(heads.doc, heads.review, "accept");
      const red = suggest(doc, look({ color: "#ff0000" }, 0, 6, 9));
      const xml = paragraphWith(await survives(bakeReview(red.doc, red.review, "accept"), heading(0, 3)), "Terms");
      expect(xml).toMatch(/<w:rPrChange [^>]*><w:rPr><w:color w:val="ff0000"\/><\/w:rPr><\/w:rPrChange>/);
      expect(xml).not.toContain("<w:delText");
    });
    it("text that isn't kerned, where only one style is, isn't changed for that", async () => {
      const doc = plain(["Terms and more", { kerningMinPx: undefined }]);
      doc.stylesheet = { ...doc.stylesheet!, styles: doc.stylesheet!.styles.map((s) => ({ ...s, char: { ...s.char, kerningMinPx: s.id === "Heading1" ? 0 : 1 } })) };
      const xml = paragraphWith((await save(suggest(doc, heading(0)))).xml, "Terms");
      expect(xml).not.toMatch(/<w:del |<w:rPrChange /);
      expect(xml).toMatch(/<w:kern w:val="0"\/>/);
    });
    it("text that changed its look twice goes back to the first", async () => {
      const doc = plain(["Terms and more"]);
      const { xml, warnings } = await save(suggest(doc, look({ color: "#ff0000" }, 0, 0, 5), look({ color: "#00ff00" }, 0, 0, 5)));
      expect(warnings).toEqual(["review-format-overlap"]);
      const was = paragraphWith(xml, "Terms").match(/<w:rPrChange [^>]*>(.*?)<\/w:rPrChange>/s)![1]!;
      expect(was).not.toMatch(/ff0000/);
      // and a heading of which a part is then written red, to the plain text
      const mixed = paragraphWith((await save(suggest(doc, heading(0), look({ color: "#ff0000" }, 0, 6, 9)))).xml, "Terms");
      expect(mixed).toMatch(/<w:del [^>]*><w:r>(?:<w:rPr\/>)?<w:delText[^>]*>and<\/w:delText><\/w:r><\/w:del><w:ins [^>]*><w:r><w:rPr><w:color w:val="ff0000"\/><\/w:rPr>/);
    });
    it("moved as well, before or after", async () => {
      for (const steps of [[heading(1), move(1, 1, 4)], [move(1, 1, 4), heading(3)]]) {
        const xml = await survives(plain(["Terms"]), ...steps);
        // Word takes back what is at the new place, which would still look like a heading.
        expect(xml).not.toContain("<w:moveFrom ");
      }
    });
  });
  it("moved after somebody wrote in it is no move of Word's, which would keep that when rejected", async () => {
    const now = suggest(start(five), type(0, "new"), move(0, 0, 3));
    const { xml } = await save(now);
    expect(xml).not.toContain("<w:moveFrom ");
    expect([wordText(xml, "accept"), wordText(xml, "reject")]).toEqual(both(now));
  });
  it("the last paragraph, which Word can't remove, begins no page once it went", async () => {
    const end = `<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr>${r("ends")}</w:p>`;
    const { xml } = await save(suggest(start(five + end + p(r("last"), "", "<w:pageBreakBefore/>")), move(6, 6, 0)));
    const last = xml.slice(xml.lastIndexOf("<w:p>"));
    expect(last).toMatch(/<w:pPrChange [^>]*><w:pPr>(?:(?!<\/w:pPr>).)*<w:pageBreakBefore\/>/s);
    expect(last.slice(0, last.indexOf("<w:pPrChange "))).not.toContain("pageBreakBefore");
  });

  describe("moved, divided and joined by several people", () => {
    const six = ["One one.", "Two two.", "Three three."].map((x) => p(r(x))).join("") + table(row([r("a"), r("b")])) + ["Four four.", "Five five.", "Six six."].map((x) => p(r(x))).join("");
    const enter = (i: number, offset: number): Step => (d) => splitParagraph()({ doc: d, selection: caret(d, i, offset) } as never)!.ops;
    const join = (i: number): Step => (d) => deleteBackward()({ doc: d, selection: caret(d, i, 0) } as never)!.ops;
    const caret = (d: Document, i: number, offset: number): DocSelection => ({ anchor: { blockId: d.blocks[i]!.id, offset }, focus: { blockId: d.blocks[i]!.id, offset } });
    const [ann, ben] = [(step: Step) => ["Ann", step] as const, (step: Step) => ["Ben", step] as const];
    const m = (from: number, before: number): Step => (d) => move(from, from, before === d.blocks.length ? null : before)(d);
    const cases: Record<string, (readonly [string, Step])[]> = {
      "a paragraph, moved on by another": [ann(m(0, 3)), ben(m(2, 6))],
      "a paragraph, moved back a little": [ann(m(1, 4)), ben(m(3, 2))],
      "a table, moved on by another": [ben(m(3, 1)), ann(m(1, 4))],
      "a table to the end, and on by another": [ann(m(3, 7)), ben(m(6, 4))],
      "one after the other": [ann(m(0, 3)), ben(m(2, 6)), ann(m(5, 1))],
      "a table to between two halves": [ann(enter(1, 1)), ben(m(4, 2))],
      "a table that stood between what is joined then": [ben(m(3, 7)), ann(join(3))],
      "the second half, from the end": [ben(enter(6, 1)), ben(join(2)), ben(m(6, 2))],
      "divided twice at the new place": [ann(m(1, 4)), ben(enter(3, 5)), ben(enter(3, 3))],
      "joined twice before": [ben(join(5)), ann(join(5)), ben(m(4, 2))],
      "past two halves, by one person": [ben(enter(4, 2)), ann(m(3, 5)), ann(m(4, 0))],
      "joined on the way": [ann(m(2, 1)), ben(join(2)), ann(m(1, 4))],
      "joined, and divided behind that": [ben(m(0, 5)), ann(join(5)), ben(enter(4, 11))],
      "the last two joined, then moved away": [ann(join(6)), ben(m(5, 0)), ben(enter(0, 3))],
    };
    it.each(Object.entries(cases))("%s", async (_name, steps) => {
      const doc = start(six);
      const now = suggestBy(doc, ...steps);
      expect(both(now)[1]).toEqual(texts(doc.blocks));
      for (const stored of ["as now", "as before"]) {
        // Earlier versions didn't store the order, nor what a block stood next to.
        if (stored === "as before") for (const s of now.review.suggestions) if (s.structural) { delete s.structural.order; delete s.structural.was; }
        const { bytes, xml, warnings } = await save(now);
        expect(warnings).toEqual([]);
        const full = (all: string[]): string[] => (all.at(-1) === "" && all.at(-2) === "b" ? all.slice(0, -1) : all); // Word has an empty paragraph after a table at the end
        expect([wordText(xml, "accept"), wordText(xml, "reject")].map(full), stored).toEqual(both(now));
        expect(both(open(bytes)).map(full), stored).toEqual(both(now));
        // Moved to and from a place, it would stay there in Word when all is refused.
        expect(xml).not.toMatch(/<w:moveTo [^>]*\/><w:moveFrom /);
      }
    });

    it("text that others wrote in it, before and after", async () => {
      const doc = start(six);
      const now = suggestBy(doc, ann(type(0, "old ")), ben(m(0, 3)), ann(type(2, "new ")), ben((d) => [{ type: "deleteRange", blockId: d.blocks[2]!.id, start: 10, end: 13 }]));
      const { bytes, xml } = await save(now);
      expect(both(now)[1]).toEqual(texts(doc.blocks));
      expect([wordText(xml, "accept"), wordText(xml, "reject")]).toEqual(both(now));
      expect(both(open(bytes))).toEqual(both(now));
    });

    it("a row, a table and a picture that one added and another deleted are in neither", async () => {
      const doc = start(six);
      const at = (command: Command, i: number): Step => (d) => command({ doc: d, selection: caret(d, i, 2) } as never)!.ops;
      const gone = (kind: string): Step => (d) => [{ type: "removeBlock", blockId: d.blocks.find((b) => b.kind === kind)!.id }];
      const addRow: Step = (d) => {
        const has = d.blocks.find((b) => b.kind === "table")!;
        const like = has.rows[0]!;
        return [{ type: "insertTableRow", tableId: has.id, rowIndex: 1, row: { ...like, id: "added", cells: like.cells.map((c, i) => ({ ...c, id: `added ${i}`, blocks: c.blocks.map((b) => ({ ...b, id: `added in ${i}` })) })) } as never }];
      };
      const rowGone: Step = (d) => [{ type: "removeTableRow", tableId: d.blocks.find((b) => b.kind === "table")!.id, rowIndex: 1 }];
      for (const [first, then] of [[addRow, rowGone], [at(insertTable(2, 2), 1), gone("table")], [at(insertTextBox("box", "in-box"), 1), gone("shape")]] as const) {
        const now = suggestBy(doc, ann(first), ben(then));
        const { bytes, xml, warnings } = await save(now);
        expect(warnings).toEqual([]);
        expect([wordText(xml, "accept"), wordText(xml, "reject")]).toEqual(both(now));
        const again = open(bytes);
        expect(both(again)).toEqual(both(now));
        for (const how of ["accept", "reject"] as const) expect(bakeReview(again.doc, again.review, how).blocks.map((b) => b.kind)).toEqual(bakeReview(now.doc, now.review, how).blocks.map((b) => b.kind));
      }
    });
  });
  describe("what is a paragraph of its own in Word", () => {
    const PNG = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";
    const images = { [PNG]: Uint8Array.from(atob(PNG.split(",")[1]!), (c) => c.charCodeAt(0)) };
    const row = { type: "row", children: [{ type: "ident", text: "x" }] };
    const equation = { root: row, body: row, display: true } as never;
    const at = (command: Command, i: number, offset: number): Step => (d) => {
      const point = { blockId: d.blocks[i]!.id, offset };
      return command({ doc: d, selection: { anchor: point, focus: point } } as never)!.ops;
    };
    const plainly = (doc: Document, ...steps: Step[]): Document => steps.reduce((d, step) => step(d).reduce((x, op) => applyEdit(x, op).doc, d), doc);
    /** The kinds of blocks, and the text of paragraphs. */
    const shape = (doc: Document): string[] => doc.blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : `(${b.kind})`));
    const picture = insertImage(PNG, 10, 10);
    const objects: Record<string, Command> = { image: picture, shape: insertTextBox("box", "in-box"), equation: insertEquation(equation) };
    const written = async ({ doc, review }: Reviewed): Promise<{ bytes: Uint8Array; xml: string; warnings: string[] }> => {
      const { bytes, warnings } = await runExport(doc, "docx", images, undefined, undefined, review);
      return { bytes, xml: strFromU8(unzipSync(bytes)["word/document.xml"]!), warnings: warnings.map((w) => w.code) };
    };
    const survives = async (now: Reviewed, was: Document): Promise<string> => {
      expect(shape(bakeReview(now.doc, now.review, "reject"))).toEqual(shape(was));
      const { bytes, xml, warnings } = await written(now);
      expect(warnings).toEqual([]);
      const again = open(bytes);
      expect(again.warnings.filter((w) => w === "review-images" || w === "review-paragraph-marks")).toEqual([]);
      for (const how of ["accept", "reject"] as const) expect(shape(bakeReview(again.doc, again.review, how))).toEqual(shape(bakeReview(now.doc, now.review, how)));
      return xml;
    };

    it.each(Object.entries(objects))("%s: comes and goes", async (kind, insert) => {
      const doc = start(five);
      const came = await survives(suggest(doc, at(insert, 1, 2)), doc);
      expect(came).toMatch(/<w:p>(?:<w:pPr>(?:(?!<\/w:pPr>).)*<w:ins [^>]*\/>(?:(?!<\/w:pPr>).)*<\/w:pPr>)<w:ins [^>]*>(?:<w:r>(?:(?!<\/w:r>).)*<w:drawing>|<m:oMathPara>)/s);
      const has = plainly(doc, at(insert, 1, 2));
      const block = has.blocks.find((b) => b.kind === kind)!;
      const went = await survives(suggest(has, () => [{ type: "removeBlock", blockId: block.id }]), has);
      expect(went).toMatch(/<w:del [^>]*>(?:<w:r>(?:(?!<\/w:r>).)*<w:drawing>|<m:oMathPara>)/s);
    });

    it.each<[string, Step[]]>([
      ["two of them at one place", [at(picture, 1, 2), at(picture, 1, 2)]],
      ["at the start", [at(picture, 0, 0)]],
      ["at the end", [at(picture, 4, 5)]],
      ["a table", [at(insertTable(2, 2), 1, 2)]],
      ["text around it", [type(1, "new"), at(picture, 1, 3), type(1, "more")]],
    ])("%s", async (_name, steps) => {
      const doc = start(five);
      await survives(suggest(doc, ...steps), doc);
    });

    it("a formula in a line comes and goes like text", async () => {
      const doc = start(five);
      const insert = at(insertInlineEquation(equation), 1, 2);
      expect(await survives(suggest(doc, insert), doc)).toMatch(/<w:ins [^>]*><m:oMath>/);
      const has = plainly(doc, insert);
      expect(await survives(suggest(has, (d) => [{ type: "deleteRange", blockId: d.blocks[1]!.id, start: 1, end: 4 }]), has)).toMatch(/<\/w:r><m:oMath>.*<\/m:oMath>.*<\/w:del>/s);
    });
    it("what Word can't track stays accepted, as the warning says", async () => {
      const doc = start(five);
      const custom = { kind: "custom", id: "own", revision: 0, customType: "nobody-knows", data: {} } as unknown as Block;
      const has = { ...doc, blocks: [doc.blocks[0]!, custom, ...doc.blocks.slice(1)] };
      const { bytes, warnings } = await written(suggest(has, () => [{ type: "removeBlock", blockId: "own" }]));
      expect(warnings).toEqual(["review-structure"]); // and not that a block was dropped: it isn't there
      expect(shape(open(bytes).doc)).toEqual(shape(doc));
    });
  });
  describe("where paragraphs are joined and divided", () => {
    const HEADING = '<w:pStyle w:val="Heading1"/><w:jc w:val="center"/>';
    const body = p(r("Title"), "", HEADING) + ["One.", "Two.", "Three."].map((t) => p(r(t))).join("");
    /** Each paragraph with how it looks. */
    const looks = (doc: Document): string[] =>
      doc.blocks.map((b) => (b.kind !== "paragraph" ? b.kind : `${textOfRuns(b.runs)} ${b.style.align ?? "left"}${b.style.pageBreakBefore ? " page" : ""}${b.style.columnBreakBefore ? " column" : ""}`));
    const from = (command: Command, i: number, offset: number, j = i, to = offset): Step => (d) =>
      command({ doc: d, selection: { anchor: { blockId: d.blocks[i]!.id, offset }, focus: { blockId: d.blocks[j]!.id, offset: to } } } as never)!.ops;
    const cases: Record<string, Step[]> = {
      "Enter at the end of a heading": [from(splitParagraph(), 0, 5)],
      "Enter within one": [from(splitParagraph(), 0, 2)],
      "a heading joined with the next": [from(deleteBackward(), 1, 0)],
      "deleted from a heading into the text": [from(deleteBackward(), 0, 2, 2, 2)],
      "a page break": [from(insertPageBreak(), 1, 2)],
      "a page break in a heading": [from(insertPageBreak(), 0, 2)],
      "a column break": [from(insertColumnBreak(), 1, 2)],
      "joined, then moved": [from(deleteBackward(), 2, 0), move(1, 1, null)],
      "moved, then deleted with others": [move(2, 2, 1), from(deleteBackward(), 0, 2, 3, 2)],
      "moved to the end": [move(0, 0, null)],
      "the last one moved": [move(3, 3, 0)],
    };
    // Reading takes the format of the last of what becomes one, as Word does.
    it.each(Object.entries(cases))("%s", async (_name, steps) => {
      const doc = start(body);
      const now = suggest(doc, ...steps);
      const { bytes, xml, warnings } = await save(now);
      expect(warnings).toEqual([]);
      expect(looks(bakeReview(now.doc, now.review, "reject"))).toEqual(looks(doc));
      const again = open(bytes);
      for (const how of ["accept", "reject"] as const) expect(looks(bakeReview(again.doc, again.review, how))).toEqual(looks(bakeReview(now.doc, now.review, how)));
      // Word can't remove the end of the last paragraph.
      expect(xml.slice(xml.lastIndexOf("<w:p>"))).not.toMatch(/<w:rPr><w:(?:ins|del|moveFrom|moveTo) [^>]*\/>/);
    });

    it("a column break is a character that came or went", async () => {
      const doc = start(body);
      expect((await save(suggest(doc, from(insertColumnBreak(), 1, 2)))).xml).toMatch(/<w:ins [^>]*><w:r><w:br w:type="column"\/><\/w:r><\/w:ins>/);
      const has: Document = { ...doc, blocks: doc.blocks.map((b, i) => (i === 2 ? { ...b, style: { ...(b as Paragraph).style, columnBreakBefore: true } } as Paragraph : b)) };
      const gone = suggest(has, () => [{ type: "setParaStyle", blockId: has.blocks[2]!.id, patch: { columnBreakBefore: false } }]);
      const { bytes, xml } = await save(gone);
      expect(xml).toMatch(/<w:del [^>]*><w:r><w:br w:type="column"\/><\/w:r><\/w:del>/);
      const again = open(bytes);
      expect(looks(bakeReview(again.doc, again.review, "reject"))).toEqual(looks(has));
      expect(looks(bakeReview(again.doc, again.review, "accept"))).toEqual(looks(doc));
    });
  });
  describe("links that were added, changed and removed", () => {
    /** The text, with what it leads to. */
    const links = (doc: Document): string[] => doc.blocks.map((b) => (b as Paragraph).runs.reduce((s, x) => s + (x.style.link ? `[${x.text}](${x.style.link})` : x.text), "").replace(/\]\(([^)]*)\)\[([^\]]*)\](?=\(\1\))/g, "$2]"));
    const link = (i: number, from: number, to: number, url: string | undefined): Step => (d) =>
      setCharStyle({ link: url } as never)({ doc: d, selection: { anchor: { blockId: d.blocks[i]!.id, offset: from }, focus: { blockId: d.blocks[i]!.id, offset: to } } } as never)!.ops;
    const plain = (doc: Document, step: Step): Document => step(doc).reduce((d, op) => applyEdit(d, op).doc, doc);
    const A = "https://a.example/", B = "https://b.example/";
    const cases: Record<string, [had: boolean, Step[]]> = {
      "added": [false, [link(1, 1, 3, A)]],
      "changed": [true, [link(1, 0, 4, B)]],
      "removed": [true, [link(1, 0, 4, undefined)]],
      "changed in part": [true, [link(1, 1, 2, B)]],
      "over text that was added": [false, [type(1, "new"), link(1, 0, 6, A)]],
      "with text added in it": [false, [link(1, 0, 4, A), type(1, "new")]],
      "with text deleted in it": [false, [link(1, 0, 4, A), (d) => [{ type: "deleteRange", blockId: d.blocks[1]!.id, start: 1, end: 3 }]]],
      "in a paragraph that was divided since": [false, [link(1, 0, 4, A), (d) => [{ type: "splitParagraph", at: { blockId: d.blocks[1]!.id, offset: 2 }, newBlockId: "half" }]]],
      "two in one paragraph": [false, [link(1, 0, 1, A), link(1, 2, 4, B)]],
    };
    it.each(Object.entries(cases))("%s", async (_name, [had, steps]) => {
      const doc = had ? plain(start(five), link(1, 0, 4, A)) : start(five);
      const now = suggest(doc, ...steps);
      const { bytes, xml, warnings } = await save(now);
      expect(warnings).toEqual([]);
      expect([wordText(xml, "accept"), wordText(xml, "reject")]).toEqual(both(now));
      const again = open(bytes);
      expect(links(bakeReview(again.doc, again.review, "reject"))).toEqual(links(doc));
      expect(links(bakeReview(again.doc, again.review, "accept"))).toEqual(links(bakeReview(now.doc, now.review, "accept")));
      // Refuse only the field around some text in Word, and the text goes too.
      for (const change of xml.match(/<w:(ins|del) [^>]*[^/]>.*?<\/w:\1>/gs) ?? []) expect(change).not.toContain("w:fldChar");
    });

    it("over a footnote stay, as the warning says", async () => {
      const doc = start(five);
      const first = doc.blocks[0] as Paragraph;
      doc.footnotes = { n: [{ ...first, id: "text" }] };
      doc.blocks = [{ ...first, runs: [...first.runs, { text: "1", style: { ...first.runs[0]!.style, footnoteRef: "n" } }, { ...first.runs[0]!, text: " on" }] }, ...doc.blocks.slice(1)];
      const review = emptyReview("d");
      review.suggestions.push({ id: "s", kind: "format", anchor: { start: { blockId: first.id, offset: 0 }, end: { blockId: first.id, offset: 8 } }, author: { id: "ada", firstName: "Ada", lastName: "" }, createdAt: 1, patch: { link: A }, inverse: {}, inverseUnset: ["link"] });
      const { xml, warnings } = await save({ doc: { ...doc, blocks: doc.blocks.map((b, i) => (i > 0 ? b : { ...first, runs: (b as Paragraph).runs.map((x) => ({ ...x, style: { ...x.style, link: A } })) })) }, review });
      expect(warnings).toEqual(["review-links"]);
      expect(xml.match(/<w:footnoteReference /g)).toHaveLength(1);
      expect(xml).not.toMatch(/<w:(?:ins|del) /);
    });
  });
  describe("of rows where a cell is merged over several", () => {
    const tc = (text: string, tcPr = ""): string => `<w:tc>${tcPr ? `<w:tcPr>${tcPr}</w:tcPr>` : ""}${p(text ? r(text) : "")}</w:tc>`;
    const tr = (...cells: string[]): string => `<w:tr>${cells.join("")}</w:tr>`;
    const [begins, goesOn] = ['<w:vMerge w:val="restart"/>', "<w:vMerge/>"];
    // "tall" is over the first three rows, "wide" over two columns of the last.
    const file = documentXml(p(r("Before.")) + `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${
      tr(tc("tall", begins), tc("b1"), tc("c1")) + tr(tc("", goesOn), tc("b2"), tc("c2")) + tr(tc("", goesOn), tc("b3"), tc("c3")) + tr(tc("a4"), tc("wide", '<w:gridSpan w:val="2"/>'))
    }</w:tbl>` + p(r("End.")));
    const edits: [string, string, Command, string[]][] = [
      ["the row in the middle deleted", "b2", deleteTableRowCmd(), ["tall", "b1", "c1", "b3", "c3", "a4", "wide"]],
      ["the row where it begins deleted", "b1", deleteTableRowCmd(), ["tall", "b2", "c2", "b3", "c3", "a4", "wide"]],
      ["a row added within it", "b2", insertTableRowCmd("below"), ["tall", "b1", "c1", "b2", "c2", "", "", "b3", "c3", "a4", "wide"]],
      ["a row added below the wide one", "wide", insertTableRowCmd("below"), ["tall", "b1", "c1", "b2", "c2", "b3", "c3", "a4", "wide", "", ""]],
    ];
    it.each(edits)("%s", async (name, at, command, accepted) => {
      const first = open(makeDocx({ "[Content_Types].xml": CONTENT_TYPES_XML, "word/document.xml": file })).doc;
      const all = (first.blocks[1] as TableBlock).rows.flatMap((x) => x.cells.flatMap((c) => c.blocks)) as Paragraph[];
      const caret = { blockId: all.find((x) => textOfRuns(x.runs) === at)!.id, offset: 0 };
      const res = intercept(command({ doc: first, selection: { anchor: caret, focus: caret } } as Parameters<Command>[0])!, emptyReview("d"), first, { id: "ada", firstName: "Ada", lastName: "Lovelace" }, 1);
      const doc = res.core.ops.reduce((d, op) => applyEdit(d, op).doc, first);
      const review = res.reviewOps.reduce((l, op) => applyReviewOp(l, op).layer, emptyReview("d"));
      expect(both({ doc, review })).toEqual([["Before.", ...accepted, "End."], texts(first.blocks)]);
      const { bytes, xml, warnings } = await save({ doc, review });
      expect(warnings.filter((w) => w.startsWith("review"))).toEqual(name.includes("begins") ? ["review-merged-cells"] : []);
      const again = open(bytes);
      expect(both(again)).toEqual(both({ doc, review }));
      expect(again.review.suggestions).toHaveLength(1);
      expect(wordText(xml, "reject").filter(Boolean)).toEqual(texts(first.blocks));
      if (!name.includes("begins")) expect(wordText(xml, "accept").filter(Boolean)).toEqual(["Before.", ...accepted.filter(Boolean), "End."]);
    });
    it("two rows deleted by two people, from the one where it begins on", async () => {
      const doc = start(file.slice(file.indexOf("<w:body>") + 8, file.indexOf("</w:body>")));
      const rowOf = (text: string): Step => (d) => {
        const all = (d.blocks[1] as TableBlock).rows.flatMap((x) => x.cells.flatMap((c) => c.blocks)) as Paragraph[];
        const caret = { blockId: all.find((x) => textOfRuns(x.runs) === text)!.id, offset: 0 };
        return deleteTableRowCmd()({ doc: d, selection: { anchor: caret, focus: caret } } as never)!.ops;
      };
      const now = suggestBy(doc, ["Ann", rowOf("b1")], ["Ben", rowOf("b2")]);
      expect(both(now)).toEqual([["Before.", "tall", "b3", "c3", "a4", "wide", "End."], texts(doc.blocks)]);
      const { bytes, xml } = await save(now);
      expect(xml.match(/<w:trPr>(?:(?!<\/w:trPr>).)*<w:del [^>]*w:author="[^"]*"/gs)).toHaveLength(2);
      expect(both(open(bytes))).toEqual(both(now));
    });
  });

  describe("of rows that leave out their first columns", () => {
    const gap = '<w:gridBefore w:val="1"/>';
    const [came, went] = [`${gap}<w:ins ${by()}/>`, `${gap}<w:del ${by()}/>`];
    const plain = row([r("a"), r("b")]);
    const rowMarks = (xml: string): string[] => [...xml.matchAll(/<w:trPr>(?:(?!<\/w:trPr>).)*?<w:(ins|del) /gs)].map((m) => m[1]!);
    it.each([
      ["rows", table(plain, row([ins("c")], came), row([del("d")], went), plain), ["ins", "del"]],
      ["a new table that begins with one", table(row([ins("c")], came), row([ins("d"), ins("e")], `<w:ins ${by()}/>`)), ["ins", "ins"]],
      ["a removed table that begins with one", table(row([del("c")], went), row([del("d"), del("e")], `<w:del ${by()}/>`)), ["del", "del"]],
    ])("%s", async (_name, body, marks) => {
      const first = open(makeDocx({ "[Content_Types].xml": CONTENT_TYPES_XML, "word/document.xml": documentXml(p(r("before")) + body + p(r("after"))) }));
      const { bytes, xml, warnings } = await save(first);
      expect(rowMarks(xml)).toEqual(marks);
      expect(warnings).toEqual([]);
      expect(summary(open(bytes))).toEqual(summary(first));
      expect(both(open(bytes))).toEqual(both(first));
    });
    it.each([["added above", insertTableRowCmd("above"), "ins"], ["added below", insertTableRowCmd("below"), "ins"], ["deleted", deleteTableRowCmd(), "del"]] as const)("one %s in the editor", async (_name, command, mark) => {
      const doc = start(p(r("before")) + table(plain, row([r("c")], gap), plain) + p(r("after")));
      const caret = { blockId: (doc.blocks[1] as TableBlock).rows[1]!.cells[1]!.blocks[0]!.id, offset: 0 };
      const now = suggest(doc, (d) => command({ doc: d, selection: { anchor: caret, focus: caret } } as never)!.ops);
      const { bytes, xml } = await save(now);
      expect(rowMarks(xml)).toEqual([mark]);
      expect(both(open(bytes))).toEqual(both(now));
      expect(both(now)[1]).toEqual(texts(doc.blocks));
    });
  });

  it("can be written for what was changed in the editor", async () => {
    let n = 0;
    configureIds({ freshId: () => `x${n++}` } as never);
    let doc = sampleDoc();
    let review = emptyReview("d");
    const ada = { id: "ada", firstName: "Ada", lastName: "Lovelace" };
    const [a, b, c] = doc.blocks.filter((x): x is Paragraph => x.kind === "paragraph" && textOfRuns(x.runs).length > 40 && !x.style.tocEntry && !x.runs.some((run) => run.style.sdtPath));
    const change = (...ops: Op[]): void => {
      const res = intercept({ ops, origin: "command" } as never, review, doc, ada, Date.UTC(2026, 5, 1) + n * 1000);
      for (const op of res.core.ops) {
        const next = applyOp(doc, op);
        doc = next.doc;
        review = rebaseReview(review, next.mapPosition);
      }
      for (const op of res.reviewOps) review = applyReviewOp(review, op).layer;
    };
    change({ type: "insertText", at: { blockId: a!.id, offset: 3 }, text: "NEW" });
    change({ type: "deleteRange", blockId: a!.id, start: 10, end: 20 });
    change({ type: "splitParagraph", at: { blockId: b!.id, offset: 5 }, newBlockId: "half" });
    change({ type: "setRuns", blockId: c!.id, runs: c!.runs.map((x) => ({ ...x, style: { ...x.style, bold: !x.style.bold, highlightColor: "#ffff00" } })) });
    const i = doc.blocks.findIndex((x) => x.id === c!.id);
    if (doc.blocks[i + 1]?.kind === "paragraph") change({ type: "mergeParagraphs", firstBlockId: c!.id });
    review.threads.push({ id: "t", status: "open", anchor: { start: { blockId: a!.id, offset: 0 }, end: { blockId: b!.id, offset: 2 } }, comments: [{ id: "c", author: ada, createdAt: 1, body: [{ text: "Line one\nand <two> & more", style: a!.runs[0]!.style }] }, { id: "d", author: ada, createdAt: 2, body: [{ text: "reply", style: { ...a!.runs[0]!.style, bold: true } }] }] });
    review.threads.push({ id: "u", status: "resolved", anchor: { start: { blockId: a!.id, offset: 4 }, end: { blockId: a!.id, offset: 4 } }, comments: [{ id: "e", author: { id: "x", firstName: "", lastName: "" }, createdAt: 0, body: [] }] });

    const { bytes, xml, warnings } = await save({ doc, review });
    if (process.env.REVIEWED_OUT) writeFileSync(process.env.REVIEWED_OUT, bytes);
    expect(warnings.filter((w) => w.startsWith("review") || w.startsWith("comments"))).toEqual([]);
    expect(xml).toContain('<w:ins w:id="1000000" w:author="Ada Lovelace" w:date="2026-06-01T');
    const again = open(bytes);
    // The showcase has things that a file changes by itself, such as numbers in fields. Those of
    // pages depend on whether the suggestions take room or are done with.
    const pageless = (list: string[]): string[] => list.map((t) => t.replace(/\bpage \d+/g, "page #"));
    const saved = async (how: "accept" | "reject"): Promise<string[]> => texts(open((await runExport(bakeReview(doc, review, how), "docx")).bytes).doc.blocks);
    expect(both(again).map(pageless)).toEqual([pageless(await saved("accept")), pageless(await saved("reject"))]);
    expect(again.review.threads.map((t) => [t.status, t.comments.map((x) => textOfRuns(x.body)), t.anchor.start.offset])).toEqual([["open", ["Line one\nand <two> & more", "reply"], 0], ["resolved", [""], 4]]);

    // Formatting goes back to exactly what it was.
    const reject = (d: Reviewed): Paragraph => bakeReview(d.doc, d.review, "reject").blocks.find((x): x is Paragraph => x.kind === "paragraph" && textOfRuns(x.runs) === textOfRuns(c!.runs))!;
    expect(reject(again).runs.map((x) => [x.text, x.style.bold, x.style.highlightColor])).toEqual(reject({ doc, review }).runs.map((x) => [x.text, x.style.bold, x.style.highlightColor]));
  });

  it("keep the time they were made, also after Word has written its own time of day", async () => {
    const at = Date.UTC(2026, 2, 1, 10, 0, 7);
    const first = open(makeDocx({ "[Content_Types].xml": CONTENT_TYPES_XML, "word/document.xml": documentXml(p(r("One ") + ins("two")) + p(r("three"), `<w:del ${by()}/>`) + p(r("four"))) }));
    const [a] = first.doc.blocks;
    const ann = { id: "ann", firstName: "Ann", lastName: "" };
    const suggestions = first.review.suggestions.map((s) => ({ ...s, createdAt: at }));
    const threads: ReviewLayer["threads"] = [{ id: "t", status: "open", anchor: { start: { blockId: a!.id, offset: 0 }, end: { blockId: a!.id, offset: 3 } }, comments: [0, 60_000].map((later, i) => ({ id: `${i}`, author: ann, createdAt: at + later, body: [{ text: "Why?", style: (a as Paragraph).runs[0]!.style }] })) }];
    const { bytes, xml } = await save({ doc: first.doc, review: { ...first.review, suggestions, threads } });
    const [root] = /<w:document [^>]*>/.exec(xml)!;
    expect(root).toContain(' xmlns:w16du="http://schemas.microsoft.com/office/word/2023/wordml/word16du"');
    expect(root).toMatch(/ mc:Ignorable="[^"]* w16du"/);
    const files = unzipSync(bytes);
    for (const name of ["word/document.xml", "word/comments.xml"]) files[name] = strToU8(strFromU8(files[name]!).replace(/w:date="2026-03-01T10:/g, 'w:date="2026-03-01T12:'));
    const { review } = open(zipSync(files));
    expect(review.suggestions.map((x) => x.createdAt)).toEqual([at, at]);
    expect(review.threads.map((t) => t.comments.map((c) => c.createdAt))).toEqual([[at, at + 60_000]]);
  });

  it("of how paragraphs look are Word's own, and one change with their text", async () => {
    const first = open(makeDocx({ "[Content_Types].xml": CONTENT_TYPES_XML, "word/document.xml": documentXml(p(r("Terms ") + r("and", "<w:b/>")) + p(r("second"), "", '<w:jc w:val="right"/>') + p(r("third")) + p(r("end"))) })).doc;
    let [doc, review] = [first, emptyReview("d")];
    const on = (i: number): DocSelection => ({ anchor: { blockId: first.blocks[i]!.id, offset: 0 }, focus: { blockId: first.blocks[i]!.id, offset: 0 } });
    for (const [i, [command, block]] of ([[applyHeading(1), 0], [setAlignment("center"), 1], [adjustIndentCmd(48), 1], [toggleList("bullet"), 2]] as const).entries()) {
      const res = intercept(command({ doc, selection: on(block), review } as Parameters<Command>[0])!, review, doc, { id: "ada", firstName: "Ada", lastName: "" }, i + 1);
      for (const op of res.core.ops) doc = applyEdit(doc, op).doc;
      for (const op of res.reviewOps) review = applyReviewOp(review, op).layer;
    }
    const { bytes, xml, warnings } = await save({ doc, review });
    expect(warnings).toEqual([]);
    expect(xml.match(/<w:pPrChange /g)).toHaveLength(3); // what one paragraph went through is one change there
    const again = open(bytes);
    const looks = (d: Document): unknown[] => d.blocks.map((b) => b.kind === "paragraph" && [b.style.namedStyle ?? "Normal", b.style.align, b.style.indentLeftPx, !!b.style.list, b.style.outlineLevel, b.runs.map((x) => [x.text, x.style.bold, Math.round(x.style.fontSizePx)])]);
    for (const how of ["accept", "reject"] as const) expect(looks(bakeReview(again.doc, again.review, how)), how).toEqual(looks(bakeReview(doc, review, how)));
    expect(looks(bakeReview(again.doc, again.review, "reject"))).toEqual(looks(first));
    expect(shownSuggestions(again.doc, again.review)).toHaveLength(3);
  });

  it("can be in a paragraph that was divided since", async () => {
    const o = open(makeDocx({ "[Content_Types].xml": CONTENT_TYPES_XML, "word/document.xml": documentXml(p(r("one ") + del("two three") + r(" four"))) }));
    const split = applyOp(o.doc, { type: "splitParagraph", at: { blockId: o.doc.blocks[0]!.id, offset: 7 }, newBlockId: "half" });
    const { xml, warnings } = await save({ doc: split.doc, review: rebaseReview(o.review, split.mapPosition) });
    expect([wordText(xml, "accept"), wordText(xml, "reject")]).toEqual([["one ", " four"], ["one two", " three four"]]);
    expect(warnings).toEqual([]);
  });

  it("say when Word can't show all that was changed about the formatting, and leave the document's bookmarks alone", async () => {
    const o = open(makeDocx({ "[Content_Types].xml": CONTENT_TYPES_XML, "word/document.xml": documentXml(p(r("some words"))) }));
    const blockId = o.doc.blocks[0]!.id;
    const range = { start: { blockId, offset: 0 }, end: { blockId, offset: 4 } };
    for (const [i, key] of (["bold", "italic"] as const).entries()) o.review.suggestions.push({ id: key, kind: "format", anchor: range, author: { id: key, firstName: key, lastName: "" }, createdAt: i + 1, patch: { [key]: true }, inverse: { [key]: false } });
    o.doc.bookmarks = { _cwrev_0: range, _cwrev_99: range };
    const { bytes, xml, warnings } = await save(o);
    expect(warnings).toContain("review-format-overlap");
    expect(xml.match(/w:name="_cwrev[^"]*"/g)).toEqual(['w:name="_cwrev_0"', 'w:name="_cwrev_99"']);
    expect(Object.keys(open(bytes).doc.bookmarks!)).toEqual(["_cwrev_0", "_cwrev_99"]);
  });

  it("say so when they can't be written", async () => {
    const doc = sampleDoc();
    const entry = doc.blocks.find((x): x is Paragraph => x.kind === "paragraph" && !!x.style.tocEntry)!;
    const control = doc.blocks.find((x): x is Paragraph => x.kind === "paragraph" && x.runs.some((run) => run.style.sdtPath))!;
    const inNote = { ...entry, id: "in a note" };
    doc.footnotes = { ...doc.footnotes, n: [inNote] };
    const review = emptyReview("d");
    for (const [i, blockId] of [entry.id, control.id, inNote.id].entries()) review.suggestions.push({ id: `s${i}`, kind: "insert", author: { id: "a", firstName: "A", lastName: "" }, createdAt: 1, anchor: { start: { blockId, offset: 0 }, end: { blockId, offset: 2 } } });
    expect((await save({ doc, review })).warnings).toEqual(expect.arrayContaining(["review-generated", "review-in-controls"]));
  });

  describe("in a part of what a field says", () => {
    const char = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
    const field = (instruction: string, result: string): string => `${char("begin")}<w:r><w:instrText xml:space="preserve"> ${instruction} </w:instrText></w:r>${char("separate")}${result}${char("end")}`;
    const caption = (text: string): string => p(`<w:bookmarkStart w:id="90" w:name="_Ref1"/>${r(text)}<w:bookmarkEnd w:id="90"/>`);
    const file = (body: string): Uint8Array => makeDocx({ "[Content_Types].xml": CONTENT_TYPES_XML, "word/document.xml": documentXml(body) });
    const updated = del("Figure 1") + ins("Figure 2");
    const line = ({ doc }: Pick<Reviewed, "doc">): string => texts(doc.blocks).at(-1)!;

    it.each([["REF _Ref1 \\h", updated], ["REF _Ref1 \\h", r("Figure ") + del("1") + ins("2")], ["DATE", del("1 May") + ins("2 May")], ["IF 1 = 1 a b", r("Figure ") + del("1") + ins("2")]])("%s: are written there, and the field stays: %#", async (instruction, result) => {
      const first = open(file(caption("Figure 2") + p(r("see ") + field(instruction, result) + r(" here"))));
      const { bytes, warnings } = await save(first);
      expect(warnings).toEqual([]);
      const again = open(bytes);
      for (const o of [first, again]) {
        expect(o.review.suggestions.map((s) => s.kind)).toEqual(["delete", "insert"]);
        expect(Object.values(o.doc.fields ?? {}).map((f) => f.spec?.type)).toEqual([instruction.split(" ")[0]]);
      }
      expect(line(again)).toBe(line(first));
      const [now, was] = (["accept", "reject"] as const).map((how) => open(settle(bytes, how)));
      expect([line(now!), line(was!)]).toEqual([line({ doc: bakeReview(first.doc, first.review, "accept") }), line({ doc: bakeReview(first.doc, first.review, "reject") })]);
      expect(Object.keys(was!.doc.fields!)).toHaveLength(1);
    });
    it("are not about all of it once it says something else", async () => {
      const first = open(file(caption("Figure 7") + p(del("see ") + field("REF _Ref1 \\h", updated) + r(" here"))));
      const again = open((await save(first)).bytes);
      expect(line(again)).toBe("see Figure 7 here");
      expect(again.review.suggestions.map((s) => [s.kind, s.anchor.start.offset, s.anchor.end.offset])).toEqual([["delete", 0, 4]]);
    });
    /** `line` as it is after all changes in the file were accepted, and rejected. */
    const settled = (bytes: Uint8Array): string[] => (["accept", "reject"] as const).map((how) => line(open(settle(bytes, how))));
    const bob = { id: "bob", firstName: "Bob", lastName: "" };
    const change = (first: Reviewed, kind: "insert" | "delete", from: number, to: number, createdAt: number, author = bob): void => {
      const id = first.doc.blocks.at(-1)!.id;
      first.review.suggestions.push({ id: `${kind}${from}`, kind, anchor: { start: { blockId: id, offset: from }, end: { blockId: id, offset: to } }, author, createdAt });
    };
    // "keep. " is 6 long, "see " 4, both figures 16 and " here" 5.
    const sentence = (instruction: string, around = r): Reviewed => open(file(caption("Figure 7") + p(r("keep. ") + around("see ") + field(instruction, updated) + around(" here"))));

    it.each(["REF _Ref1 \\h", "PAGEREF _Ref1 \\h"])("go with the field when what is around it is deleted too (%s)", async (instruction) => {
      const first = sentence(instruction);
      change(first, "delete", 6, 31, Date.UTC(2026, 6, 1));
      const { bytes, warnings } = await save(first);
      const [now, was] = settled(bytes);
      expect(now).toBe("keep. ");
      expect(was).toMatch(/^keep\. see (Figure 7|1) here$/);
      expect(warnings).toEqual(["review-in-fields"]);
    });
    it("go with the field when all around it was added", async () => {
      const first = sentence("REF _Ref1 \\h");
      change(first, "insert", 6, 31, 1);
      expect(settled((await save(first)).bytes)).toEqual(["keep. see Figure 7 here", "keep. "]);
    });
    it("go with the field when several people together deleted all of it", async () => {
      // As Word writes it: what somebody had deleted already isn't deleted once more.
      const first = sentence("REF _Ref1 \\h");
      for (const [from, to] of [[6, 10], [18, 26], [26, 31]] as const) change(first, "delete", from, to, Date.UTC(2026, 6, 1));
      const { bytes } = await save(first);
      expect(settled(bytes)).toEqual(["keep. ", "keep. see Figure 7 here"]);
      expect(open(bytes).review.suggestions.map((s) => [s.kind, s.author.firstName])).toEqual([["delete", "Bob"]]);
    });
    it("go with the field when several people together added all of it", async () => {
      const first = sentence("REF _Ref1 \\h");
      for (const [from, to] of [[6, 18], [26, 31]] as const) change(first, "insert", from, to, 1);
      expect(settled((await save(first)).bytes)).toEqual(["keep. see Figure 7 here", "keep. "]);
    });
    it("go with one field and not with another of which only a part was deleted", async () => {
      const first = open(file(caption("Figure 7") + p(r("keep. ") + field("REF _Ref1 \\h", updated) + r(" and ") + field("REF _Ref1 \\h", updated) + r(" here"))));
      change(first, "delete", 6, 30, Date.UTC(2026, 6, 1));
      const { bytes, warnings } = await save(first);
      expect(settled(bytes)).toEqual(["keep. Figure 7 here", "keep. Figure 7 and Figure 7 here"]);
      expect(warnings).toEqual(["review-in-fields"]);
    });
    it("go with a paragraph that is deleted as a whole", async () => {
      const first = open(file(caption("Figure 7") + p(r("see ") + field("REF _Ref1 \\h", updated) + r(" here")) + p(r("end"))));
      const { id } = first.doc.blocks[1]!;
      const res = intercept({ ops: [{ type: "removeBlock", blockId: id }], origin: "command" } as never, first.review, first.doc, bob, Date.UTC(2026, 6, 1));
      let { doc, review } = first;
      for (const op of res.core.ops) {
        const next = applyEdit(doc, op);
        [doc, review] = [next.doc, rebaseReview(review, next.mapPosition)];
      }
      for (const op of res.reviewOps) review = applyReviewOp(review, op).layer;
      const { bytes } = await save({ doc, review });
      expect(both(open(settle(bytes, "accept")))[0]).toEqual(["Figure 7", "end"]);
      expect(both(open(settle(bytes, "reject")))[0]).toEqual(["Figure 7", "see Figure 7 here", "end"]);
    });
    it.each(["PAGEREF _Ref1 \\h", "REF _Ref1 \\h"])("say so where they can't be written (%s)", async (instruction) => {
      expect((await save(sentence(instruction))).warnings).toEqual(["review-in-fields"]);
    });
    it("are written when the one who made them began before it", async () => {
      const first = open(file(caption("Figure 2") + p(r("see ") + field("QUOTE x", r("Figure 2")) + r(" here"))));
      const id = first.doc.blocks[1]!.id;
      first.review.suggestions = [{ id: "s", kind: "delete", anchor: { start: { blockId: id, offset: 2 }, end: { blockId: id, offset: 10 } }, author: { id: "ada", firstName: "Ada", lastName: "Lovelace" }, createdAt: 1772359200000 }];
      const { bytes } = await save(first);
      expect((["accept", "reject"] as const).map((how) => line(open(settle(bytes, how))))).toEqual(["se 2 here", "see Figure 2 here"]);
    });
  });
  it("are saved as accepted in paragraphs with content controls, as the warning says, and written in headers", async () => {
    const sdt = `<w:sdt><w:sdtPr><w:text/></w:sdtPr><w:sdtContent>${r("field")}</w:sdtContent></w:sdt>`;
    const NS = `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`;
    const { doc } = open(makeDocx({
      "[Content_Types].xml": CONTENT_TYPES_XML,
      "word/document.xml": documentXml(p(r("body")) + p(r("old words ") + sdt) + `<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>`).replace("<w:document ", `<w:document ${NS} `),
      "word/header1.xml": headerPartXml(p(r("old header")) + p(r("second line"))),
      "word/_rels/document.xml.rels": relsXml([{ id: "rId1", type: REL_TYPES.header, target: "header1.xml" }]),
    }));
    const [first, second] = doc.section.header as [Paragraph, Paragraph];
    const line = doc.blocks[1] as Paragraph;
    const author = { id: "a", firstName: "Ann", lastName: "" };
    let now = { doc, review: emptyReview("d") };
    for (const [from, to] of [[{ blockId: line.id, offset: 0 }, { blockId: line.id, offset: 4 }], [{ blockId: first.id, offset: 4 }, { blockId: second.id, offset: 7 }]] as const) {
      const edit = deleteBackward()({ doc: now.doc, selection: { anchor: from, focus: to } } as never)!;
      const { core, reviewOps } = intercept(edit, now.review, now.doc, author, 1)!;
      let { doc: d, review } = now;
      for (const op of core.ops) {
        const next = applyEdit(d, op);
        [d, review] = [next.doc, rebaseReview(review, next.mapPosition)];
      }
      now = { doc: d, review: reviewOps.reduce((l, op) => applyReviewOp(l, op).layer, review) };
    }
    const { bytes, warnings } = await save(now);
    expect(warnings).toEqual(["review-in-controls"]);
    const again = open(bytes);
    const said = (blocks: Block[]): string[] => blocks.map((b) => textOfRuns((b as Paragraph).runs));
    expect(said(again.doc.blocks)).toEqual(["body", "words field"]);
    const header = (how: "accept" | "reject"): string[] => said(bakeReview(again.doc, again.review, how).section.header!);
    expect([header("accept"), header("reject")]).toEqual([["old line"], ["old header", "second line"]]);
  });

  // Somebody deletes a word, and later the sentence around it: both suggestions stay.
  it.each<[string, [number, number][]]>([
    ["one in the other", [[3, 5], [0, 10]]], ["half over each other", [[2, 6], [4, 10], [0, 3]]], ["side by side", [[0, 4], [4, 10]]], ["three, two of them the same", [[0, 10], [5, 6], [5, 6]]], ["apart", [[0, 3], [8, 10]]],
  ])("take out what was deleted twice only once, and all of it: %s", async (_what, ranges) => {
    const sdt = `<w:sdt><w:sdtPr/><w:sdtContent>${r("field")}</w:sdtContent></w:sdt>`;
    const { doc } = open(makeDocx({
      "[Content_Types].xml": CONTENT_TYPES_XML,
      "word/document.xml": documentXml(p(r("abcdefghij tail ") + sdt) + '<w:sectPr><w:headerReference w:type="default" r:id="rId1"/></w:sectPr>').replace("<w:document ", '<w:document xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '),
      "word/header1.xml": headerPartXml(p(r("abcdefghij tail"))),
      "word/_rels/document.xml.rels": relsXml([{ id: "rId1", type: REL_TYPES.header, target: "header1.xml" }]),
    }));
    const [line, header] = [doc.blocks[0] as Paragraph, doc.section.header![0] as Paragraph];
    const review = emptyReview("d");
    review.suggestions = [line, header].flatMap((b, i) => ranges.map(([from, to], j) => ({
      id: `${i}-${j}`, kind: "delete" as const, anchor: { start: { blockId: b.id, offset: from }, end: { blockId: b.id, offset: to } }, author: { id: "a", firstName: "Ann", lastName: "" }, createdAt: j * 100_000,
    })));
    const saved = open((await save({ doc, review })).bytes);
    const again = { doc: bakeReview(saved.doc, saved.review, "accept") };
    const left = [..."abcdefghij"].filter((_, i) => !ranges.some(([from, to]) => i >= from && i < to)).join("");
    expect([again.doc.blocks[0], again.doc.section.header![0]].map((b) => textOfRuns((b as Paragraph).runs))).toEqual([`${left} tail field`, `${left} tail`]);
  });

  it("are left out as before if there are none, or for a PDF", async () => {
    const doc = sampleDoc();
    const files = Object.keys(unzipSync((await runExport(doc, "docx", {}, undefined, undefined, emptyReview("d"))).bytes));
    expect(files).not.toContain("word/comments.xml");
  });
});
