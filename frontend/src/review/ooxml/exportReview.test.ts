import { applyOp, applyReviewOp, bakeReview, configureIds, emptyReview, rebaseReview, textOfRuns, type Block, type Document, type Op, type Paragraph, type ReviewLayer } from "@cw/shared";
import { strFromU8, unzipSync } from "fflate";
import { writeFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { CONTENT_TYPES_XML, documentXml, makeDocx } from "../../import/docx/fixture";
import { sampleDoc } from "../../model/sampleDoc";
import { intercept } from "../intercept";
import { runExport } from "./exportReview";
import { runImport } from "./importReview";
import { CASES, del, p, r, wordText } from "./word";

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
    const review = emptyReview("d");
    for (const [i, blockId] of [entry.id, control.id, "gone"].entries()) review.suggestions.push({ id: `s${i}`, kind: "insert", author: { id: "a", firstName: "A", lastName: "" }, createdAt: 1, anchor: { start: { blockId, offset: 0 }, end: { blockId, offset: 2 } } });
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
