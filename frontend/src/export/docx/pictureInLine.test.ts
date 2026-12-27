// A picture in a line of text is a block of its own here, and in the file one paragraph with that text.
import "../../layout/test-canvas-setup";
import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { applyEdit, applyOp, applyReviewOp, bakeReview, compareDocuments, emptyReview, soundDocument, textOfRuns, type Block, type Document, type ImageBlock, type Op, type Paragraph, type ReviewLayer } from "@cw/shared";
import { deleteBackward, splitParagraph } from "../../editor/commands";
import { documentXml, headerPartXml, makeDocx, PNG_1PX, REL_TYPES, relsXml } from "../../import/docx/fixture";
import { runImport } from "../../import/docx/pipeline";
import { createLayoutEngine } from "../../layout/engine";
import type { EditorState, Transaction } from "../../editor/state";
import { intercept } from "../../review/intercept";
import { runExport as exportReviewed } from "../../review/ooxml/exportReview";
import { runImport as importReviewed } from "../../review/ooxml/importReview";
import { settle } from "../../review/ooxml/word";
import { runExport } from "../pipeline";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const t = (s: string, rPr = ""): string => `<w:r>${rPr && `<w:rPr>${rPr}</w:rPr>`}<w:t xml:space="preserve">${s}</w:t></w:r>`;
const pic = '<w:r><w:drawing><wp:inline><wp:extent cx="952500" cy="476250"/><wp:docPr id="1" name="Logo"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="Logo"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId50"/></pic:blipFill><pic:spPr><a:xfrm><a:ext cx="952500" cy="476250"/></a:xfrm></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
const FLOATING = pic.replace("<wp:inline>", '<wp:anchor behindDoc="0"><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>').replace("</wp:inline>", "</wp:anchor>").replace("<wp:docPr", "<wp:wrapSquare wrapText=\"bothSides\"/><wp:docPr");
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

describe("a page break in a paragraph", () => {
  const fld = (kind: string): string => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`;
  const PAGE = '<w:r><w:br w:type="page"/></w:r>';

  it("doesn't cost a field that begins behind it its beginning", async () => {
    const list = p(PAGE + fld("begin") + '<w:r><w:instrText xml:space="preserve"> ADDIN EN.REFLIST </w:instrText></w:r>' + fld("separate") + t("First")) + p(t("Second") + fld("end"));
    let bytes = file(p(t("before")) + list + p(t("next")));
    for (let i = 0; i < 2; i++) {
      bytes = await save(open(bytes));
      const xml = strFromU8(unzipSync(bytes)["word/document.xml"]!);
      expect([...xml.matchAll(/fldCharType="(\w+)"|EN\.REFLIST|>(First|Second)</g)].map((m) => m[1] ?? m[2] ?? "EN")).toEqual(["begin", "EN", "separate", "First", "Second", "end"]);
    }
  });

  it("is said once where the text has it from its style too", async () => {
    const doc = open(file(p(t("before")) + p(FLOATING + t("text"), "<w:pageBreakBefore/>")));
    const i = doc.blocks.findIndex((b) => b.kind === "paragraph" && textOfRuns(b.runs) === "text");
    doc.blocks[i] = { ...para(doc, i), style: { ...para(doc, i).style, pageBreakBefore: true } };
    expect(pPrs(await save(doc)).join("").match(/<w:pageBreakBefore\/>/g)).toHaveLength(1);
  });
});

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

describe("a page break before a paragraph with a picture in its line", () => {
  const BEFORE = "<w:pageBreakBefore/>";
  const pages = (d: Document): string[][] => createLayoutEngine().layout(d).pages.map((x) => [...new Set(x.blocks.map((b) => b.blockId))].map((id) => kinds(d)[d.blocks.findIndex((b) => b.id === id)]!).filter(Boolean));
  const breaks = (bytes: Uint8Array): number => (strFromU8(unzipSync(bytes)["word/document.xml"]!).match(/<w:pageBreakBefore\/>|w:type="page"/g) ?? []).length;
  it.each<[string, string, string, string[]]>([
    ["text, picture, text", t("a ") + pic + t(" b"), "a [] b", ["a ", "image", " b"]], ["the picture first", pic + t(" b"), "[] b", ["image", " b"]],
    ["only a picture", pic, "[]", ["image"]], ["two pictures", pic + t(" b ") + pic, "[] b []", ["image", " b ", "image"]], ["two and text by turns", t("a") + pic + t("b") + pic + t("c"), "a[]b[]c", ["a", "image", "b", "image", "c"]],
  ])("is one, again and again: %s", async (_, inside, all, there) => {
    let bytes = file(p(t("x")) + p(inside, BEFORE + '<w:jc w:val="center"/>') + p(t("next")));
    for (let i = 0; i < 3; i++) {
      const doc = open(bytes);
      expect(soundDocument(doc)).toBe(doc);
      expect(pages(doc)).toEqual([["x"], [...there, "next"]]);
      bytes = await save(doc);
      expect(lines(bytes)).toEqual(["x", all, "next"]);
      expect(pPrs(bytes).map((x) => x.includes(BEFORE))).toEqual([false, true, false]);
      expect(breaks(bytes)).toBe(1);
    }
  });
  it.each<[string, string, string[]]>([
    ["in front of all of it", '<w:r><w:br w:type="page"/></w:r>' + t("a ") + pic + t(" b"), ["a ", "image", " b"]], ["behind text", t("x") + '<w:r><w:br w:type="page"/></w:r>' + t("a ") + pic + t(" b"), ["a ", "image", " b"]],
    ["in front of the picture", t("x") + '<w:r><w:br w:type="page"/></w:r>' + pic + t(" b") + pic, ["image", " b", "image"]],
  ])("is one if it is in the paragraph: %s", async (_, inside, there) => {
    let bytes = file(p(t("y")) + p(inside) + p(t("next")));
    for (let i = 0; i < 3; i++) {
      const doc = open(bytes);
      expect(pages(doc).slice(1)).toEqual([[...there, "next"]]);
      bytes = await save(doc);
      expect(breaks(bytes)).toBe(1);
    }
  });
  it("makes no empty page where one begins anyway, and has no room in front of a picture as high as the page", () => {
    const tall = pic.replaceAll('cy="476250"', 'cy="8800000"');
    expect(pages(open(file(p(pic + t(" b"), BEFORE))))).toEqual([["image", " b"]]);
    expect(pages(open(file(p(t("x")) + p(tall, BEFORE) + p(t("next")))))).toEqual([["x"], ["image"], ["next"]]);
    const y = (d: Document): number => createLayoutEngine().layout(d).pages[0]!.blocks.find((b) => b.image)!.y;
    expect(y(open(file(p(pic, BEFORE))))).toBe(y(open(file(p(pic)))));
  });
  it("set here on the text in front stays there", async () => {
    const doc = open(file(p(t("x")) + p(t("a ") + pic + t(" b"))));
    const again = open(await save(applyOp(doc, { type: "setParaStyle", blockId: doc.blocks[1]!.id, patch: { pageBreakBefore: true } }).doc));
    expect(pages(again)).toEqual([["x"], ["a ", "image", " b"]]);
  });
  it("is one beside what floats and at the end of a section", async () => {
    for (const [inside, pPr] of [[FLOATING + pic + t(" b"), ""], [FLOATING + t("a ") + pic, ""], [pic + t(" b"), '<w:sectPr><w:type w:val="nextPage"/></w:sectPr>'], [pic, '<w:sectPr><w:type w:val="nextPage"/></w:sectPr>']] as const) {
      let bytes = file(p(t("x")) + p(inside, BEFORE + pPr) + p(t("next")));
      for (let i = 0; i < 3; i++) {
        bytes = await save(open(bytes));
        expect(breaks(bytes), inside + pPr).toBe(1);
        expect((strFromU8(unzipSync(bytes)["word/document.xml"]!).match(/<w:sectPr/g) ?? []).length).toBe(pPr ? 2 : 1);
        expect(pages(open(bytes))[0]).toEqual(["x"]);
      }
    }
  });
  it("leaves a floating picture on the page before it", async () => {
    const PAGE = '<w:r><w:br w:type="page"/></w:r>';
    for (const body of [p(FLOATING + PAGE + t("b")), p(t("a") + pic + FLOATING) + p(PAGE + t("b"))]) {
      let bytes = file(p(t("x")) + body);
      for (let i = 0; i < 3; i++) {
        const there = pages(open(bytes));
        expect([there.length, there[1]]).toEqual([2, ["b"]]);
        bytes = await save(open(bytes));
        expect(breaks(bytes)).toBe(1);
      }
    }
  });
  it("goes with Backspace, and what was there for it isn't saved", async () => {
    const doc = open(file(p(t("x")) + p(pic + t(" b"), BEFORE)));
    const without = run(doc, deleteBackward()(at(doc, 1, 0)));
    expect(pages(without)).toEqual([["x", "image", " b"]]);
    expect(lines(await save(without))).toEqual(["x", "[] b"]);
  });
  it("is left when the picture goes", async () => {
    const doc = open(file(p(t("x")) + p(pic + t(" b"), BEFORE)));
    const bytes = await save({ ...doc, blocks: doc.blocks.filter((b) => b.kind !== "image") });
    expect([lines(bytes), pages(open(bytes))]).toEqual([["x", " b"], [["x"], [" b"]]]);
  });
});

it("a letterhead with its logo behind the text has its line below both", async () => {
  const line = '<w:pBdr><w:bottom w:val="single" w:sz="8" w:space="6" w:color="1F4E79"/></w:pBdr><w:jc w:val="right"/>';
  let bytes = file(p(t("x")), { header: p(t("Northwind Works, continued  ", "<w:b/>") + pic, line) });
  for (let i = 0; i < 3; i++) {
    bytes = await save(open(bytes));
    const name = Object.keys(unzipSync(bytes)).find((n) => /^word\/header\d+\.xml$/.test(n))!;
    expect(lines(bytes, name.slice(5, -4))).toEqual(["Northwind Works, continued  []"]);
    expect(strFromU8(unzipSync(bytes)[name]!).match(/<w:bottom w:val="single"[^>]*>/g)).toHaveLength(1);
  }
});

it("a field that holds the picture, with text on both sides, stays in their paragraph", async () => {
  const mark = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
  let bytes = file(p(t("a ") + mark("begin") + '<w:r><w:instrText xml:space="preserve"> INCLUDEPICTURE "logo.png" </w:instrText></w:r>' + mark("separate") + pic + mark("end") + t(" b")) + p(t("next")));
  for (let i = 0; i < 3; i++) {
    bytes = await save(open(bytes));
    expect(lines(bytes)).toEqual(["a [] b", "next"]);
    expect(strFromU8(unzipSync(bytes)["word/document.xml"]!).match(/w:fldCharType="\w+"/g)).toEqual(["begin", "separate", "end"].map((x) => `w:fldCharType="${x}"`));
  }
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

  it.each<[string, number, number, string[]]>([
    ["behind the text in front", 0, 4, ["one ", "", "[] two", "next"]], ["in front of the text behind", 2, 0, ["one []", "", " two", "next"]],
  ])("an empty line %s is in the file too", async (_, block, offset, all) => {
    const doc = start();
    expect(lines(await save(run(doc, splitParagraph()(at(doc, block, offset)))))).toEqual(all);
  });

  it("a comment from one side to the other has all of it", async () => {
    const doc = start();
    const thread = { id: "t", anchor: { start: { blockId: doc.blocks[0]!.id, offset: 0 }, end: { blockId: doc.blocks[2]!.id, offset: 4 } }, comments: [{ id: "c", author: ANN, createdAt: 1, body: "All" }], quotedText: "" };
    const { bytes } = await exportReviewed(doc, "docx", IMAGES, undefined, undefined, { ...emptyReview("d"), threads: [thread] } as never);
    expect(lines(bytes)).toEqual(["one [] two", "next"]);
    expect(strFromU8(unzipSync(bytes)["word/document.xml"]!)).toMatch(/<w:commentRangeStart [^>]*\/>(?:(?!<\/w:p>).)*<w:drawing>(?:(?!<\/w:p>).)*two(?:(?!<\/w:p>).)*<w:commentRangeEnd/s);
  });
});
