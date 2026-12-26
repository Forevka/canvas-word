import { applyEdit, applyOp, applyReviewOp, bakeReview, configureIds, emptyReview, rebaseReview, shownSuggestions, textOfRuns, type Block, type DocSelection, type Document, type Op, type Paragraph, type ReviewLayer, type TableBlock } from "@cw/shared";
import { strFromU8, unzipSync } from "fflate";
import { writeFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { CONTENT_TYPES_XML, documentXml, makeDocx } from "../../import/docx/fixture";
import { adjustIndentCmd, applyHeading, deleteBackward, deleteTableRowCmd, insertFragment, insertSectionBreak, insertTableRowCmd, setAlignment, toggleList } from "../../editor/commands";
import type { Command } from "../../editor/state";
import { sampleDoc } from "../../model/sampleDoc";
import { intercept } from "../intercept";
import { runExport } from "./exportReview";
import { runImport } from "./importReview";
import { CASES, del, p, r, row, table, wordText } from "./word";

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
      expect(warnings.filter((w) => w.startsWith("review"))).toEqual([]);
      const again = open(bytes);
      expect(both(again)).toEqual(both({ doc, review }));
      expect(again.review.suggestions).toHaveLength(1);
      expect(wordText(xml, "reject").filter(Boolean)).toEqual(texts(first.blocks));
      if (!name.includes("begins")) expect(wordText(xml, "accept").filter(Boolean)).toEqual(["Before.", ...accepted.filter(Boolean), "End."]);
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
    const at = { blockId: control.id, offset: 0 };
    review.threads.push({ id: "t", status: "open", anchor: { start: at, end: at }, comments: [{ id: "c", author: { id: "a", firstName: "A", lastName: "" }, createdAt: 1, body: [] }] });
    expect((await save({ doc, review })).warnings).toEqual(expect.arrayContaining(["review-generated", "review-in-controls", "comments-in-controls", "review-outside-body"]));
  });

  it("are left out as before if there are none, or for a PDF", async () => {
    const doc = sampleDoc();
    const files = Object.keys(unzipSync((await runExport(doc, "docx", {}, undefined, undefined, emptyReview("d"))).bytes));
    expect(files).not.toContain("word/comments.xml");
  });
});
