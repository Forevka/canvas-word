// Captions with other separators than "2-1: ", in a .docx: "Рис. 2.1. Міст" and "Рис. 2.1 – Міст" under
// headings that are numbered "РОЗДІЛ 2.". The chapter's number in a caption is only the number: Word's
// STYLEREF does that with \s, whatever stands around the number in the heading.
//
// With CAPTIONS_OUT set it also writes the document there, to try it in Word: open it, press Ctrl+A and F9,
// and everything has to read as before.
import "../../layout/test-canvas-setup";

import { writeFileSync } from "node:fs";
import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import {
  captionLabels, captionsOf, documentLanguage, HEADING_LIST_ID, headingListDefinition, listMarkers, makeDefaultStylesheet, resolveReferences, referenceTargets,
  textOfRuns, usualCaptionLabel, usualCaptionSeparators, applyOps, type Block, type Document,
} from "@cw/shared";
import { DocumentBuilder } from "../../builder";
import { insertCaptionCmd, insertCrossReferenceCmd, updateCaptionListsCmd } from "../../editor/referenceCommands";
import type { Command } from "../../editor/state";
import { documentXml, makeDocx, REL_TYPES, relsXml, stylesPartXml } from "../../import/docx/fixture";
import { runImport } from "../../import/docx/pipeline";
import { runExport } from "../pipeline";

const run = (doc: Document, cmd: Command, blockId = doc.blocks[0]!.id, offset = 0): Document => {
  const t = cmd({ doc, selection: { anchor: { blockId, offset }, focus: { blockId, offset } } });
  if (!t) throw new Error("nothing to do");
  return applyOps(doc, t.ops);
};
const read = (doc: Document): string[] => {
  const lines = (blocks: Block[]): string[] => blocks.flatMap((b) => (b.kind === "paragraph" ? [textOfRuns(b.runs)] : []));
  return lines(resolveReferences(doc).doc.blocks).filter(Boolean);
};

const PICTURE = "blob:test";
/** One red pixel, to be seen in Word. */
const RED = Uint8Array.from(atob("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg=="), (c) => c.charCodeAt(0));
const saved = async (doc: Document): Promise<Uint8Array> => (await runExport(doc, "docx", { [PICTURE]: RED })).bytes;
/** Two chapters with a figure and a table each: the first with ". " before the titles, the second with " – ". */
function chapters(): Document {
  const [chapter, ...others] = headingListDefinition({ blocks: [], stylesheet: makeDefaultStylesheet() } as unknown as Document, "decimal").levels;
  const b = DocumentBuilder.create({ idSeed: "captions" })
    .numberHeadings()
    .listDefinition(HEADING_LIST_ID, { levels: [{ ...chapter!, text: "РОЗДІЛ %1.", indentLeftPx: 150, hangingPx: 150 }, ...others] })
    .paragraph("Перелік рисунків").listOfCaptions("Рис.")
    .paragraph("Перелік таблиць").listOfCaptions("Таблиця");
  for (const [title, place, titleSeparator] of [["МОСТИ", "Міст", ". "], ["ВЕЖІ", "Вежа", " – "]] as const) {
    const options = { chapterLevel: 1, numberSeparator: ".", titleSeparator } as const;
    b.paragraph(title).withStyle("Heading1")
      .image(PICTURE, { widthPx: 200, heightPx: 80, align: "center" })
      .caption("Рис.", place, { ...options, bookmark: place })
      .caption("Таблиця", `${place}: розміри`, { ...options, above: true })
      .table([["Довжина", "Ширина"], ["100", "20"]]);
  }
  return b.paragraph("Це видно на ").crossReference("Міст").text(" і на ").crossReference("Вежа").text(".").build();
}
const READS = [
  "Перелік рисунків", "Рис. 1.1. Міст", "Рис. 2.1 – Вежа", "Перелік таблиць", "Таблиця 1.1. Міст: розміри", "Таблиця 2.1 – Вежа: розміри",
  "МОСТИ", "Рис. 1.1. Міст", "Таблиця 1.1. Міст: розміри", "ВЕЖІ", "Рис. 2.1 – Вежа", "Таблиця 2.1 – Вежа: розміри", "Це видно на Рис. 1.1 і на Рис. 2.1.",
];

describe("captions under \"РОЗДІЛ 1.\"", () => {
  it("are saved and read again with their separators, and their lists and references", async () => {
    const doc = chapters();
    expect(read(doc)).toEqual(READS);
    const bytes = await saved(doc);
    if (process.env.CAPTIONS_OUT) writeFileSync(process.env.CAPTIONS_OUT, bytes);
    const parts = unzipSync(bytes);
    expect(strFromU8(parts["word/numbering.xml"]!)).toContain('w:val="РОЗДІЛ %1."');
    const xml = strFromU8(parts["word/document.xml"]!);
    expect(xml.match(/ STYLEREF 1 \\s /g)).toHaveLength(4);
    // The names that Word gives them, so that a caption added there counts on.
    expect([...xml.matchAll(/ SEQ (\S+) /g)].map((m) => m[1])).toEqual(["Рис.", "Таблиця", "Рис.", "Таблиця"]);
    expect(xml).toMatch(/ TOC [^<]*\\c (?:"|&quot;)Рис\.(?:"|&quot;)/);
    // What stands between the two fields.
    const [caption] = xml.match(/<w:p>(?:(?!<\/w:p>).)*STYLEREF 1 \\s(?:(?!<\/w:p>).)*<\/w:p>/)!;
    expect([...caption!.matchAll(/<w:t(?: [^>]*)?>([^<]*)</g)].map((m) => m[1])).toEqual(["Рис. ", "1", ".", "1", ". Міст"]);

    const back = runImport(bytes).doc;
    expect([...listMarkers(back).values()]).toEqual(["РОЗДІЛ 1.", "РОЗДІЛ 2."]);
    expect(read(back)).toEqual(READS);
    expect(back.blocks.filter((b) => b.kind === "image")).toHaveLength(2);
    expect(captionsOf(back, "Рис.").map((c) => c.separator)).toEqual([".", "."]);
    expect(read(runImport(await saved(back)).doc)).toEqual(READS);
  });

  it("go on with a new one after opening: number, list and reference", async () => {
    let doc = runImport(await saved(chapters())).doc;
    const picture = doc.blocks.filter((b) => b.kind === "image").at(-1)!;
    doc = applyOps(doc, [{ type: "insertBlock", index: doc.blocks.indexOf(picture), block: { ...picture, id: "new" } }]);
    expect(usualCaptionSeparators(doc, "Рис.")).toEqual({ numberSeparator: ".", titleSeparator: " – " });
    doc = run(doc, insertCaptionCmd({ label: "Рис.", text: "Брама", chapterLevel: 1, ...usualCaptionSeparators(doc, "Рис.") }, "new"));
    doc = run(doc, updateCaptionListsCmd());
    expect(read(doc).slice(1, 4)).toEqual(["Рис. 1.1. Міст", "Рис. 2.1 – Брама", "Рис. 2.2 – Вежа"]);
    expect(read(doc).at(-1)).toBe("Це видно на Рис. 1.1 і на Рис. 2.2.");
  });
});

describe("a file that Word wrote", () => {
  const field = (instr: string, result: string): string =>
    `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>${result}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
  const text = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
  const p = (style: string, content: string): string => `<w:p><w:pPr><w:pStyle w:val="${style}"/></w:pPr>${content}</w:p>`;
  const caption = (label: string, sequence: string, between: string, title: string): string =>
    p("Caption", text(`${label} `) + field("STYLEREF 1 \\s", "9") + between + field(`SEQ ${sequence} \\* ARABIC \\s 1`, "9") + text(title));
  const NUMBERING = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading1"/><w:suff w:val="space"/><w:lvlText w:val="РОЗДІЛ %1."/><w:lvlJc w:val="left"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;
  const styles = (lang: string): string => stylesPartXml(
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
     <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr><w:outlineLvl w:val="0"/></w:pPr></w:style>
     <w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/><w:basedOn w:val="Normal"/></w:style>`,
    `<w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val="${lang}"/></w:rPr></w:rPrDefault></w:docDefaults>`,
  );
  const makeWordFile = (body: string, lang = "uk-UA"): Uint8Array => makeDocx({
    "[Content_Types].xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
    "_rels/.rels": relsXml([{ id: "rId1", type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument", target: "word/document.xml" }]),
    "word/document.xml": documentXml(body),
    "word/_rels/document.xml.rels": relsXml([{ id: "rId1", type: REL_TYPES.styles, target: "styles.xml" }, { id: "rId2", type: REL_TYPES.numbering, target: "numbering.xml" }]),
    "word/styles.xml": styles(lang),
    "word/numbering.xml": NUMBERING,
  });
  const wordFile = (body: string, lang?: string): Document => runImport(makeWordFile(body, lang)).doc;

  it("shows only the chapter's number, whatever stands between the numbers and before the title", () => {
    const doc = wordFile(
      p("Heading1", text("Мости")) + caption("Рис.", "Рис.", text("."), ". Міст") + caption("Рис.", "Рис.", "<w:r><w:noBreakHyphen/></w:r>", " – Арка") +
      p("Heading1", text("Вежі")) + caption("Рис.", "Рис.", text("."), " – Вежа"));
    expect(captionsOf(doc).map((c) => c.text)).toEqual(["Рис. 1.1. Міст", "Рис. 1\u20112 – Арка", "Рис. 2.1 – Вежа"]);
    const target = referenceTargets(doc).find((t) => t.text.includes("Вежа") && t.kind === "caption")!;
    expect(target.sequence).toBe("Рис.");
    const id = doc.blocks[0]!.id;
    expect(read(run(doc, insertCrossReferenceCmd(target, "labelAndNumber"), id, 0))[0]).toBe("Рис. 2.1Мости");
    expect(read(run(doc, insertCrossReferenceCmd(target, "number"), id, 0))[0]).toBe("2.1Мости");
  });

  it("has its label once in the dialog, and a new caption counts on from those it has", () => {
    const doc = wordFile(p("Heading1", text("Мости")) + caption("Рис.", "Рис.", text("."), ". Міст") + p("Normal", text("далі")));
    expect(captionLabels(doc)).toEqual(["Рис.", "Таблиця", "Figure", "Table", "Equation"]);
    const next = run(doc, insertCaptionCmd({ label: "Рис.", text: "Арка", chapterLevel: 1, numberSeparator: ".", titleSeparator: ". " }), doc.blocks.at(-1)!.id, 2);
    expect(read(next).at(-1)).toBe("Рис. 1.2. Арка");
  });

  it("can have a list and no caption yet: the first one gets into it", () => {
    const list = `<w:p>${field('TOC \\h \\z \\c "Рис."', "Немає")}</w:p>`;
    let doc = wordFile(list + p("Normal", text("Текст роботи")));
    doc = run(doc, insertCaptionCmd({ label: "Рис.", text: "Міст" }), doc.blocks.at(-1)!.id, 2);
    expect(read(run(doc, updateCaptionListsCmd()))[0]).toBe("Рис. 1: Міст");
  });

  it("counts on from its captions, also where a list looks for another spelling", () => {
    let doc = wordFile(`<w:p>${field('TOC \\h \\z \\c "Рис_"', "Немає")}</w:p>` + p("Caption", text("Рис. ") + field("SEQ Рис. \\* ARABIC", "1") + text(". Міст")) + p("Normal", text("далі")));
    doc = run(doc, insertCaptionCmd({ label: "Рис.", text: "Арка", titleSeparator: ". " }), doc.blocks.at(-1)!.id, 2);
    expect(read(doc).at(-1)).toBe("Рис. 2. Арка");
  });

  it("lists its captions in every spelling, whichever the list has", () => {
    const seq = (name: string, title: string): string => p("Caption", text("Рис. ") + field(`SEQ ${name} \\* ARABIC`, "1") + text(`. ${title}`));
    for (const name of ["Рис.", "Рис_"]) {
      const doc = wordFile(`<w:p>${field(`TOC \\h \\z \\c "${name}"`, "Немає")}</w:p>` + seq("Рис_", "Міст") + seq("Рис.", "Арка"));
      expect(read(run(doc, updateCaptionListsCmd())).slice(0, 2)).toEqual(["Рис. 1. Міст", "Рис. 1. Арка"]);
    }
  });

  it("goes on with the first name that a label has, also when Word added a caption with another", () => {
    const seq = (label: string, name: string): string => p("Caption", text(`${label} `) + field(`SEQ ${name} \\* ARABIC`, "1"));
    const doc = wordFile(seq("Fig.", "Fig_") + seq("Fig.", "Fig_") + seq("Fig.", "Fig_") + seq("Fig.", "Fig.") + p("Normal", text("on")));
    expect(read(run(doc, insertCaptionCmd({ label: "Fig." }), doc.blocks.at(-1)!.id, 2)).at(-1)).toBe("Fig. 4");
  });

  it("keeps labels apart that only look alike, and their lists", () => {
    const seq = (label: string, name: string): string => p("Caption", text(`${label} `) + field(`SEQ ${name} \\* ARABIC`, "1"));
    const list = (name: string): string => `<w:p>${field(`TOC \\h \\z \\c "${name}"`, "None")}</w:p>`;
    for (const [one, other] of [["Fig", "Fig."], ["Table", "Table*"]] as const) {
      const body = seq(one, one) + seq(other, `${one}_`) + seq(other, `${one}_`) + p("Normal", text("on"));
      const doc = wordFile(list(one) + body);
      expect(read(run(doc, updateCaptionListsCmd())).filter((t) => t === `${one} 1`)).toHaveLength(2);
      expect(read(run(doc, updateCaptionListsCmd())).filter((t) => t === `${other} 1`)).toHaveLength(1);
      for (const [label, next] of [[one, 2], [other, 3]] as const) {
        expect(read(run(doc, insertCaptionCmd({ label }), doc.blocks.at(-1)!.id, 2)).at(-1)).toBe(`${label} ${next}`);
      }
    }
  });

  it("can have a label of two words, and a new caption with it still counts after saving", async () => {
    let doc = wordFile(caption("My chart", '"My chart"', text("."), ": A") + p("Normal", text("on")));
    doc = run(doc, insertCaptionCmd({ label: "My chart", text: "B" }), doc.blocks.at(-1)!.id, 2);
    const back = runImport(await saved(doc)).doc;
    expect(captionsOf(back).map((c) => [c.sequence, c.text.slice(-4)])).toEqual([["My chart", "1: A"], ["My chart", "2: B"]]);
  });

  it("goes on in the builder: with its numbers, and in one list", async () => {
    const file = makeWordFile(caption("Рис.", "Рис.", text("."), ". Міст"));
    const doc = (await DocumentBuilder.fromTemplate(file, { keepBody: true })).caption("Рис.", "Арка", { titleSeparator: ". " }).listOfCaptions("Рис.").build();
    expect(read(doc).map((t) => t.replace(/^Рис. 0\./, "Рис. "))).toEqual(["Рис. 1. Міст", "Рис. 2. Арка", "Рис. 1. Міст", "Рис. 2. Арка"]);
  });

  it("in Ukrainian begins with the labels and separators that are usual there, also when it is empty", () => {
    for (const body of [p("Normal", ""), p("Normal", text("Текст роботи"))]) {
      const doc = wordFile(body);
      expect([usualCaptionLabel(doc, "figure"), usualCaptionLabel(doc, "table")]).toEqual(["Рис.", "Таблиця"]);
      expect(usualCaptionSeparators(doc, "Рис.")).toEqual({ numberSeparator: ".", titleSeparator: ". " });
    }
    // Also where all of it is in a table, and whatever the keyboard was.
    expect(usualCaptionLabel(wordFile(`<w:tbl><w:tr><w:tc>${p("Normal", text("Назва роботи"))}</w:tc></w:tr></w:tbl>`), "table")).toBe("Таблиця");
    expect(usualCaptionLabel(wordFile(p("Normal", text("Її робота")), "en-US"), "figure")).toBe("Рис.");
    // Other languages with these letters are as they were.
    for (const [words, lang] of [["Введение", "en-US"], ["Отчет о работе", "en-US"], ["Увод", "en-US"], ["Увод в темата", "bg-BG"], ["Уводзіны і мэты", "be-BY"], ["Кіріспе", "kk-KZ"]] as const) {
      expect([words, usualCaptionLabel(wordFile(p("Normal", text(words)), lang), "figure")]).toEqual([words, "Figure"]);
    }
    // English text that somebody typed with a Ukrainian keyboard set up.
    const english = wordFile(p("Normal", text("The text of a report")));
    expect(documentLanguage(english)).toBeUndefined();
    expect([usualCaptionLabel(english, "figure"), captionLabels(english)[0], usualCaptionSeparators(english, "Figure")]).toEqual(["Figure", "Figure", { numberSeparator: "-", titleSeparator: ": " }]);
    // One that has its own already goes on with them, as they are written there.
    const own = wordFile(p("Normal", text("Текст роботи")) + caption("Рисунок", "Рисунок", text("-"), ": Міст"));
    expect([usualCaptionLabel(own, "figure"), usualCaptionSeparators(own, "Рисунок")]).toEqual(["Рисунок", { numberSeparator: "-", titleSeparator: ": " }]);
    const short = wordFile(p("Normal", text("Текст роботи")) + caption("Табл.", "Табл.", text("."), " - Розміри") + caption("Рис", "Рис", text("."), ". Міст"));
    expect([usualCaptionLabel(short, "table"), usualCaptionSeparators(short, "Табл.").titleSeparator, usualCaptionLabel(short, "figure")]).toEqual(["Табл.", " – ", "Рис"]);
    expect(captionLabels(short)).toEqual(["Рис", "Таблиця", "Figure", "Table", "Equation", "Табл."]);
  });
});
