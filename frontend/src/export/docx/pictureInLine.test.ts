// A picture in a line of text is a block of its own here, and in the file one paragraph with that text.
import "../../layout/test-canvas-setup";
import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { applyEdit, applyOp, applyReviewOp, bakeReview, compareDocuments, emptyReview, soundDocument, textOfRuns, type Block, type Document, type ImageBlock, type Op, type Paragraph, type ReviewLayer } from "@cw/shared";
import { deleteBackward, splitParagraph } from "../../editor/commands";
import { documentXml, headerPartXml, makeDocx, PNG_1PX, REL_TYPES, relsXml } from "../../import/docx/fixture";
import { runImport } from "../../import/docx/pipeline";
import type { EditorState, Transaction } from "../../editor/state";
import { intercept } from "../../review/intercept";
import { runExport as exportReviewed } from "../../review/ooxml/exportReview";
import { runImport as importReviewed } from "../../review/ooxml/importReview";
import { settle } from "../../review/ooxml/word";
import { runExport } from "../pipeline";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const t = (s: string, rPr = ""): string => `<w:r>${rPr && `<w:rPr>${rPr}</w:rPr>`}<w:t xml:space="preserve">${s}</w:t></w:r>`;
const pic = '<w:r><w:drawing><wp:inline><wp:extent cx="952500" cy="476250"/><wp:docPr id="1" name="Logo"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="Logo"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId50"/></pic:blipFill><pic:spPr><a:xfrm><a:ext cx="952500" cy="476250"/></a:xfrm></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
const br = "<w:r><w:br/></w:r>";
const p = (inside: string, pPr = ""): string => `<w:p>${pPr && `<w:pPr>${pPr}</w:pPr>`}${inside}</w:p>`;
const image = { id: "rId50", type: REL_TYPES.image, target: "media/image1.png" };
const NUMBERING = `<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;
const file = (body: string, bands: Record<string, string> = {}): Uint8Array => makeDocx({
  "word/document.xml": documentXml(body + (Object.keys(bands).length > 0 ? `<w:sectPr>${Object.keys(bands).map((k) => `<w:${k}Reference w:type="default" r:id="${k}1"/>`).join("")}</w:sectPr>` : "")),
  "word/_rels/document.xml.rels": relsXml([image, { id: "rId60", type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering", target: "numbering.xml" }, ...Object.keys(bands).map((k) => ({ id: `${k}1`, type: k === "header" ? REL_TYPES.header : REL_TYPES.header.replace("header", "footer"), target: `${k}1.xml` }))]),
  ...Object.fromEntries(Object.entries(bands).flatMap(([k, xml]) => [[`word/${k}1.xml`, k === "header" ? headerPartXml(xml) : headerPartXml(xml).replaceAll("w:hdr", "w:ftr")], [`word/_rels/${k}1.xml.rels`, relsXml([image])]])),
  "word/numbering.xml": NUMBERING, "word/media/image1.png": PNG_1PX,
});
const open = (bytes: Uint8Array): Document => {
  const { doc, media } = runImport(bytes, undefined, { collectMediaBytes: true });
  for (const m of media) IMAGES[m.src] = m.bytes;
  return doc;
};
const IMAGES: Record<string, Uint8Array> = {};
const save = async (doc: Document): Promise<Uint8Array> => (await runExport(doc, "docx", IMAGES)).bytes;
/** What is in each paragraph of a part, with "[]" for a picture and "/" for a line break. */
const lines = (bytes: Uint8Array, part = "document"): string[] =>
  (strFromU8(unzipSync(bytes)[`word/${part}.xml`]!).match(/<w:p[ >].*?<\/w:p>|<w:p\/>/gs) ?? []).map((x) => [...x.matchAll(/<w:drawing>|<w:br\/>|<w:tab\/>|<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map(([all, text]) => text ?? (all === "<w:drawing>" ? "[]" : all === "<w:br/>" ? "/" : "")).join(""));
const pPrs = (bytes: Uint8Array): string[] => (strFromU8(unzipSync(bytes)["word/document.xml"]!).match(/<w:p[ >].*?<\/w:p>/gs) ?? []).map((x) => /<w:pPr>(.*?)<\/w:pPr>/s.exec(x)?.[1] ?? "");
const kinds = (d: Document): string[] => d.blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : b.kind));
const para = (d: Document, i: number): Paragraph => d.blocks[i] as Paragraph;
const at = (doc: Document, i: number, offset: number): EditorState => ({ doc, selection: { anchor: { blockId: doc.blocks[i]!.id, offset }, focus: { blockId: doc.blocks[i]!.id, offset } } }) as EditorState;
const run = (doc: Document, trn: Transaction | null): Document => trn!.ops.reduce((d, op) => applyOp(d, op).doc, doc);

describe("a paragraph with text and a picture in its line", () => {
  it.each<[string, string, string]>([
    ["text in front", t("Acme ") + pic, "Acme []"], ["text behind", pic + t(" Acme"), "[] Acme"], ["text on both sides", t("a ") + pic + t(" b"), "a [] b"],
    ["two pictures", pic + pic, "[][]"], ["pictures and text by turns", t("a") + pic + t("b") + pic + t("c"), "a[]b[]c"],
    ["a line break in front of it", t("a") + br + pic, "a/[]"], ["a line break behind it", pic + br + t("a"), "[]/a"], ["a line break at the end", pic + br, "[]/"],
    ["a line break between two", pic + br + pic, "[]/[]"], ["an empty line", pic + br + br + t("a"), "[]//a"], ["an empty line between two", pic + br + br + pic, "[]//[]"],
  ])("stays one paragraph, again and again: %s", async (_, inside, all) => {
    let bytes = file(p(inside) + p(t("next")));
    for (let i = 0; i < 3; i++) {
      const doc = open(bytes);
      expect(soundDocument(doc)).toBe(doc);
      bytes = await save(doc);
      expect(lines(bytes)).toEqual([all, "next"]);
    }
  });

  it("does so in a header, a footer and a cell", async () => {
    const line = p(t("Acme ") + pic + t(" Ltd"));
    let bytes = file(`<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${line}</w:tc></w:tr></w:tbl>${p(t("x"))}`, { header: line, footer: line });
    for (let i = 0; i < 3; i++) {
      bytes = await save(open(bytes));
      expect(lines(bytes)).toEqual(["Acme [] Ltd", "x"]);
      const parts = Object.keys(unzipSync(bytes)).filter((n) => /^word\/(?:header|footer)\d+\.xml$/.test(n)).map((n) => lines(bytes, n.slice(5, -4)));
      expect(parts).toEqual([["Acme [] Ltd"], ["Acme [] Ltd"]]);
    }
  });

  const PPR = '<w:pBdr><w:bottom w:val="single" w:sz="4" w:space="1" w:color="FF0000"/></w:pBdr><w:shd w:val="clear" w:color="auto" w:fill="EEEEEE"/><w:tabs><w:tab w:val="right" w:pos="9000"/></w:tabs><w:spacing w:before="240" w:after="360" w:line="276" w:lineRule="auto"/><w:ind w:left="567"/><w:jc w:val="center"/>';
  it.each([["text first", t("a ") + pic + t(" b")], ["picture first", pic + t(" b")], ["picture last", t("a ") + pic]])("looks as it did: %s", async (_, inside) => {
    const [wanted] = pPrs(await save(open(file(p(t("only text"), PPR)))));
    const [found, ...more] = pPrs(await save(open(file(p(inside, PPR)))));
    expect(found).toBe(wanted);
    expect(more).toEqual([]);
  });

  it("has one number in a list, and so do those after it", async () => {
    const LIST = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
    const bytes = await save(open(file(p(t("a ") + pic + t(" b"), LIST) + p(pic + t(" c"), LIST) + p(t("d"), LIST))));
    expect(lines(bytes)).toEqual(["a [] b", "[] c", "d"]);
    expect(pPrs(bytes).map((x) => x.includes("<w:numPr>"))).toEqual([true, true, true]);
  });

  it("ends its section, once", async () => {
    const bytes = await save(open(file(p(t("a ") + pic + t(" b"), '<w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>') + p(t("x")))));
    expect(lines(bytes)).toEqual(["a [] b", "x"]);
    expect(pPrs(bytes).map((x) => (x.match(/<w:sectPr/g) ?? []).length)).toEqual([1, 0]);
  });

  it("keeps bookmarks at their places", async () => {
    const mark = (n: number, inside: string): string => `<w:bookmarkStart w:id="${n}" w:name="m${n}"/>${inside}<w:bookmarkEnd w:id="${n}"/>`;
    const bytes = await save(open(file(p(mark(1, t("a ")) + pic + t(" b ") + mark(2, t("c"))))));
    expect(lines(bytes)).toEqual(["a [] b c"]);
    const doc = open(bytes);
    expect([doc.bookmarks!.m1, doc.bookmarks!.m2]).toEqual([
      { start: { blockId: doc.blocks[0]!.id, offset: 0 }, end: { blockId: doc.blocks[0]!.id, offset: 2 } }, { start: { blockId: doc.blocks[2]!.id, offset: 3 }, end: { blockId: doc.blocks[2]!.id, offset: 4 } }]);
  });

  it("isn't joined where a page break is between them", async () => {
    let bytes = file(p(t("a") + pic + '<w:r><w:br w:type="page"/></w:r>' + t("b")));
    const first = lines((bytes = await save(open(bytes))));
    expect(first[0]).toBe("a[]");
    expect(lines(await save(open(bytes)))).toEqual(first);
  });
});

describe("after a change beside the picture", () => {
  const start = (): Document => open(file(p(t("one ") + pic + t(" two"), '<w:jc w:val="center"/>') + p(t("next"))));
  const saved = async (doc: Document): Promise<string[]> => lines(await save(doc));

  it("typing leaves one paragraph", async () => {
    const doc = start();
    expect(await saved(applyEdit(doc, { type: "insertText", at: { blockId: doc.blocks[0]!.id, offset: 3 }, text: "!" }).doc)).toEqual(["one! [] two", "next"]);
  });
  it("Enter divides it where it was pressed, and Backspace puts it together again", async () => {
    const doc = start();
    const cut = run(doc, splitParagraph()(at(doc, 0, 2)));
    expect(await saved(cut)).toEqual(["on", "e [] two", "next"]);
    const again = run(cut, deleteBackward()(at(cut, 1, 0)));
    expect(kinds(again)).toEqual(["one ", "image", " two", "next"]);
    expect(await saved(again)).toEqual(["one [] two", "next"]);
  });
  it("Enter in the text behind it divides that", async () => {
    const doc = start();
    expect(await saved(run(doc, splitParagraph()(at(doc, 2, 2))))).toEqual(["one [] t", "wo", "next"]);
  });
  it("without the picture they are two paragraphs, as here", async () => {
    const doc = start();
    expect(await saved({ ...doc, blocks: doc.blocks.filter((b) => b.kind !== "image") })).toEqual(["one ", " two", "next"]);
  });
  it("what comes between them divides them, and what follows isn't drawn in", async () => {
    const doc = start();
    const other: Paragraph = { ...para(doc, 3), id: "new", runs: [{ ...para(doc, 3).runs[0]!, text: "new" }] };
    expect(await saved({ ...doc, blocks: [doc.blocks[0]!, other, ...doc.blocks.slice(1)] })).toEqual(["one ", "new", "[] two", "next"]);
    expect(await saved({ ...doc, blocks: doc.blocks.filter((_, i) => i !== 2) })).toEqual(["one []", "next"]);
  });
  it("a part that looks unlike the others stays apart, as one paragraph can't show that", async () => {
    const doc = start();
    const like = (i: number, change: (b: Block) => Block): Document => ({ ...doc, blocks: doc.blocks.map((b, k) => (k === i ? change(b) : b)) });
    expect(await saved(like(1, (b) => ({ ...(b as ImageBlock), align: "right" })))).toEqual(["one ", "[]", " two", "next"]);
    expect(await saved(like(2, (b) => ({ ...(b as Paragraph), style: { ...(b as Paragraph).style, align: "left" } })))).toEqual(["one []", " two", "next"]);
    expect(await saved(like(2, (b) => ({ ...(b as Paragraph), style: { ...(b as Paragraph).style, spaceBeforePx: 12 } })))).toEqual(["one []", " two", "next"]);
    expect(await saved(like(2, (b) => ({ ...(b as Paragraph), style: { ...(b as Paragraph).style, pageBreakBefore: true } })))).toEqual(["one []", " two", "next"]);
  });
});

describe("suggestions and comments in such a paragraph", () => {
  const ANN = { id: "ann", firstName: "Ann", lastName: "" };
  const BOB = { id: "bob", firstName: "Bob", lastName: "" };
  const start = (): Document => open(file(p(t("one ") + pic + t(" two")) + p(t("next"))));
  /** Suggests what the commands do, one after another. */
  const suggest = (doc: Document, ...steps: [(d: Document) => Transaction | null, typeof ANN][]) => {
    let review: ReviewLayer = emptyReview("d");
    steps.forEach(([edit, who], i) => {
      const { core, reviewOps } = intercept(edit(doc)!, review, doc, who, i + 1)!;
      doc = run(doc, core);
      review = reviewOps.reduce((r, op) => applyReviewOp(r, op).layer, review);
    });
    return { doc, review };
  };
  /** Where a change is one of a part alone, that is a paragraph of its own in Word, as here. Then only what is in them is the same. */
  const check = async ({ doc, review }: ReturnType<typeof suggest>, apart = false) => {
    const { bytes, warnings } = await exportReviewed(doc, "docx", IMAGES, undefined, undefined, review);
    const word = { accept: lines(settle(bytes, "accept")), reject: lines(settle(bytes, "reject")) };
    const said = (all: string[]): string | string[] => (apart ? all.join("") : all.filter(Boolean));
    for (const how of ["accept", "reject"] as const) expect(said(word[how]), how).toEqual(said(lines(await save(bakeReview(doc, review, how)))));
    return { ...word, bytes, warnings: warnings.map((w) => w.code) };
  };
  const by = (op: Op): Transaction => ({ ops: [op], selectionAfter: null, origin: "typing" });
  const typed = (i: number, offset: number, text: string) => (d: Document) => by({ type: "insertText", at: { blockId: d.blocks[i]!.id, offset }, text });
  const cut = (i: number, start: number, end: number) => (d: Document) => by({ type: "deleteRange", blockId: d.blocks[i]!.id, start, end });

  it("text that came and went on both sides, by two people", async () => {
    const { accept, reject, warnings, bytes } = await check(suggest(start(), [typed(0, 3, "!"), ANN], [cut(2, 1, 3), BOB]));
    expect(warnings).toEqual([]);
    expect(accept).toEqual(["one! [] o", "next"]);
    expect(reject).toEqual(["one [] two", "next"]);
    // And as suggestions again.
    const again = importReviewed(bytes, undefined, { tracked: true, collectMediaBytes: true });
    expect(kinds(again.doc)).toEqual(["one! ", "image", " two", "next"]);
    expect(again.review!.suggestions.map((s) => [s.kind, s.author.firstName])).toEqual([["insert", "Ann"], ["delete", "Bob"]]);
  });
  it("Enter as a suggestion divides it only when accepted", async () => {
    const { accept } = await check(suggest(start(), [(d) => splitParagraph()(at(d, 0, 2)), ANN]));
    expect(accept).toEqual(["on", "e [] two", "next"]);
  });
  it("Enter behind the picture, and the end of the paragraph that is to go", async () => {
    await check(suggest(start(), [(d) => splitParagraph()(at(d, 2, 2)), ANN]), true);
    expect((await check(suggest(start(), [(d) => deleteBackward()(at(d, 3, 0)), ANN]), true)).accept.at(-1)).toBe(" twonext");
    expect((await check(suggest(start(), [(d) => splitParagraph()(at(d, 0, 2)), ANN], [(d) => deleteBackward()(at(d, 4, 0)), BOB]), true)).accept[0]).toBe("on");
  });
  const all = (ops: (d: Document) => Op[]) => (d: Document): Transaction => ({ ops: ops(d), selectionAfter: null, origin: "command" });
  const look = (d: Document, i: number, patch: object): Op => ({ type: "setParaStyle", blockId: d.blocks[i]!.id, patch }) as Op;
  it.each<[string, (d: Document) => Transaction | null]>([
    ["all of it, over the picture", (d) => deleteBackward()({ doc: d, selection: { anchor: { blockId: d.blocks[0]!.id, offset: 0 }, focus: { blockId: d.blocks[2]!.id, offset: 4 } } } as EditorState)],
    ["from the text in front to the text behind", (d) => deleteBackward()({ doc: d, selection: { anchor: { blockId: d.blocks[0]!.id, offset: 2 }, focus: { blockId: d.blocks[2]!.id, offset: 2 } } } as EditorState)],
    ["into the next paragraph", (d) => deleteBackward()({ doc: d, selection: { anchor: { blockId: d.blocks[0]!.id, offset: 2 }, focus: { blockId: d.blocks[3]!.id, offset: 2 } } } as EditorState)],
    ["the picture", all((d) => [{ type: "removeBlock", blockId: d.blocks[1]!.id } as Op])],
    ["the paragraph in front", all((d) => [{ type: "removeBlock", blockId: d.blocks[0]!.id } as Op])],
    ["the paragraph behind", all((d) => [{ type: "removeBlock", blockId: d.blocks[2]!.id } as Op])],
    ["the look of the text in front", all((d) => [look(d, 0, { align: "right" })])],
    ["the look of the text behind", all((d) => [look(d, 2, { align: "right" })])],
    ["the look of both", all((d) => [look(d, 0, { lineHeight: 2 }), look(d, 2, { lineHeight: 2 })])],
    ["a page break behind the picture", all((d) => [look(d, 2, { pageBreakBefore: true })])],
  ])("suggested, accepted and rejected in Word as here: %s", async (_, edit) => {
    const { accept, reject } = await check(suggest(start(), [edit, ANN]), true);
    expect(reject.join("")).toBe("one [] twonext");
    // What follows doesn't run into it.
    if (_ !== "into the next paragraph") expect([accept.at(-1), reject.at(-1)]).toEqual(["next", "next"]);
  });

  it.each<[string, string, string]>([
    ["other text", t("one ") + pic + t(" two"), t("1 ") + pic + t(" 2")], ["without the picture", t("one ") + pic + t(" two"), t("one  two")],
    ["with a picture", t("one  two"), t("one ") + pic + t(" two")], ["the text behind is gone", t("one ") + pic + t(" two"), t("one ") + pic], ["new", "", t("one ") + pic + t(" two")],
  ])("compared with another version: %s", async (_, a, b) => {
    const [old, now] = [a, b].map((x) => open(file((x && p(x)) + p(t("next"))))) as [Document, Document];
    const { doc, changes, marks } = compareDocuments(old, now);
    const { bytes } = await exportReviewed(doc, "docx", IMAGES, undefined, undefined, undefined, { changes, marks, author: ANN, at: 0 });
    expect(lines(settle(bytes, "accept")).join("")).toBe(lines(await save(now)).join(""));
    expect(lines(settle(bytes, "reject")).join("")).toBe(lines(await save(old)).join(""));
  });

  it("a comment from one side to the other has all of it", async () => {
    const doc = start();
    const thread = { id: "t", anchor: { start: { blockId: doc.blocks[0]!.id, offset: 0 }, end: { blockId: doc.blocks[2]!.id, offset: 4 } }, comments: [{ id: "c", author: ANN, createdAt: 1, body: "All" }], quotedText: "" };
    const { bytes } = await exportReviewed(doc, "docx", IMAGES, undefined, undefined, { ...emptyReview("d"), threads: [thread] } as never);
    expect(lines(bytes)).toEqual(["one [] two", "next"]);
    expect(strFromU8(unzipSync(bytes)["word/document.xml"]!)).toMatch(/<w:commentRangeStart [^>]*\/>(?:(?!<\/w:p>).)*<w:drawing>(?:(?!<\/w:p>).)*two(?:(?!<\/w:p>).)*<w:commentRangeEnd/s);
  });
});
