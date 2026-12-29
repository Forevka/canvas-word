// Word doesn't open a file in which a content control for plain text, a choice, a date or a box
// to tick holds more than that kind may. Which contents those are was measured in Word.
import "../../layout/test-canvas-setup";

import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { applyReviewOp, emptyReview, paragraphsOf, type Document, type SdtProps } from "@cw/shared";
import { CONTENT_TYPES_XML, documentXml, makeDocx } from "../../import/docx/fixture";
import { runImport } from "../../import/docx/pipeline";
import { runExport } from "../../review/ooxml/exportReview";

const KINDS: Record<Exclude<SdtProps["type"], "richText">, string> = {
  plainText: "<w:text/>",
  dropDown: '<w:dropDownList><w:listItem w:displayText="Yes" w:value="y"/></w:dropDownList>',
  comboBox: '<w:comboBox><w:listItem w:displayText="Yes" w:value="y"/></w:comboBox>',
  date: '<w:date><w:dateFormat w:val="d/M/yyyy"/></w:date>',
  checkbox: '<w14:checkbox xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w14:checked w14:val="1"/></w14:checkbox>',
};
const run = (s: string): string => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`;
const p = (inner: string): string => `<w:p>${inner}</w:p>`;
const table = (cell: string): string => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${cell}</w:tc></w:tr></w:tbl>`;
const control = (kind: string, content: string): string => `<w:sdt><w:sdtPr><w:alias w:val="Note"/><w:tag w:val="${"t".repeat(90)}"/>${kind}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const field = `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run("1")}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const open = (body: string): Document => runImport(makeDocx({ "[Content_Types].xml": CONTENT_TYPES_XML, "word/document.xml": documentXml(body) })).doc;

async function saved(doc: Document, review = emptyReview("d")): Promise<{ xml: string; kinds: string[]; warned: boolean }> {
  const { bytes, warnings } = await runExport(doc, "docx", {}, undefined, undefined, review);
  const xml = strFromU8(unzipSync(bytes)["word/document.xml"]!);
  return { xml, kinds: [...xml.matchAll(/<w:sdtPr>.*?<\/w:sdtPr>/gs)].map(([pr]) => /<(w:text|w:dropDownList|w:comboBox|w:date|w14:checkbox)\b/.exec(pr)?.[1] ?? "rich"), warned: warnings.some((w) => w.code === "control-as-rich-text") };
}

describe.each(Object.entries(KINDS))("a content control for %s", (type, kind) => {
  const own = /<([\w:]+)/.exec(kind)![1]!;
  it.each([
    ["one paragraph", control(kind, p(run("one")))],
    ["a table of one paragraph", control(kind, table(p(run("one"))))],
    ["part of a paragraph", p(run("So ") + control(kind, run("one")))],
    ["another in a rich one", control("", p(run("a")) + control(kind, p(run("b"))))],
    ["a placeholder of two paragraphs", control(`<w:showingPlcHdr/>${kind}`, p(run("one")) + p(run("two")))],
  ])("stays one with %s", async (_, body) => {
    const { kinds, warned } = await saved(open(body));
    expect(kinds.at(-1)).toBe(own);
    expect(warned).toBe(false);
  });

  it.each([
    ["two paragraphs", control(kind, p(run("one")) + p(run("two")))],
    ["an empty paragraph too", control(kind, p(run("one")) + p(""))],
    ["a table after a paragraph", control(kind, p(run("one")) + table(p(run("two"))))],
    ["another control", p(control(kind, control("", run("one"))))],
  ])("becomes one for rich text with %s", async (_, body) => {
    const doc = open(body);
    const { xml, kinds, warned } = await saved(doc);
    expect(kinds[0]).toBe("rich");
    expect(warned).toBe(true);
    expect(xml).toContain('<w:alias w:val="Note"/>');
    expect(xml).toContain("t".repeat(90));
    // In the document it is what it was.
    expect(Object.values(doc.sdts!)[0]!.type).toBe(type);
  });

  it("holds a field only as one for rich text, if it isn't a box to tick", async () => {
    expect((await saved(open(p(run("Page ") + control(kind, field))))).kinds).toEqual([type === "checkbox" ? own : "rich"]);
  });

  // Word refuses a file where one ends behind text of the control (tried in Word).
  it.each([
    ["ends in it, begun before it", [0, 2], [1, 3], "rich"],
    ["lies around part of its text", [1, 1], [1, 4], "rich"],
    ["marks a point behind some of its text", [1, 3], [1, 3], "rich"],
    ["begins in it and ends behind it", [1, 3], [2, 2], own],
    ["marks a point before its text", [1, 0], [1, 0], own],
    ["lies around all of it", [0, 2], [2, 2], own],
  ])("is written as Word takes it when a bookmark %s", async (_, from, to, expected) => {
    const doc = open(p(run("before")) + control(kind, p(run("inside"))) + p(run("after")));
    const at = ([paragraph, offset]: number[]) => ({ blockId: paragraphsOf(doc)[paragraph!]!.id, offset: offset! });
    for (const name of ["mark", "_cwrev_1"]) { // as those for tracked changes used to be called
      const { xml, kinds } = await saved({ ...doc, bookmarks: { [name]: { start: at(from as number[]), end: at(to as number[]) } } });
      expect(xml).toContain(`w:name="${name}"`);
      expect(kinds).toEqual([expected]);
    }
  });

  it("holds a comment only as one for rich text", async () => {
    const doc = open(control(kind, p(run("Some words"))));
    const at = paragraphsOf(doc)[0]!.id;
    const thread = { id: "t", status: "open" as const, anchor: { start: { blockId: at, offset: 0 }, end: { blockId: at, offset: 4 } }, comments: [{ id: "c", author: { id: "a", firstName: "Ada", lastName: "L" }, createdAt: 1, body: [] }] };
    const { xml, kinds, warned } = await saved(doc, applyReviewOp(emptyReview("d"), { type: "addThread", t: thread }).layer);
    expect(xml).toContain("<w:commentReference");
    expect(kinds).toEqual(["rich"]);
    expect(warned).toBe(true);
  });
});
