// What was read and saved again is what it was: notes with a mark of their own.
import { describe, expect, it } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import { applyOp, renumberedNotes, type Document, type Paragraph } from "@cw/shared";
import { deleteNoteCmd, insertFootnoteCmd } from "../../editor/commands";
import { CONTENT_TYPES_XML, documentXml, makeDocx, relsXml } from "../../import/docx/fixture";
import { runImport } from "../../import/docx/pipeline";
import { writeDocx } from "./writeDocx";

const r = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (...inner: string[]): string => `<w:p>${inner.join("")}</w:p>`;

const bodyOf = (bytes: Uint8Array): string =>
  /<w:body>(.*?)(?:<w:sectPr.*)?<\/w:body>/s.exec(strFromU8(unzipSync(bytes)["word/document.xml"]!))![1]!
    .replace(/<w:(rPr|pPr)>.*?<\/w:\1>/gs, "").replace(/<w:t>/g, '<w:t xml:space="preserve">');
const first = (doc: Document): Paragraph => doc.blocks[0] as Paragraph;

describe("a note with a mark of its own", () => {
  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const own = (id: number, mark: string, kind = "foot"): string => `<w:r><w:${kind}noteReference w:customMarkFollows="1" w:id="${id}"/>${mark}</w:r>`;
  const counted = (id: number): string => `<w:r><w:footnoteReference w:id="${id}"/></w:r>`;
  const star = '<w:t xml:space="preserve">*</w:t>';
  const dagger = '<w:sym w:font="Symbol" w:char="F0A7"/>';
  const file = (body: string): Uint8Array => makeDocx({
    "[Content_Types].xml": CONTENT_TYPES_XML,
    "word/document.xml": documentXml(body),
    "word/_rels/document.xml.rels": relsXml([{ id: "rId1", type: `${OFFICE}/footnotes`, target: "footnotes.xml" }, { id: "rId2", type: `${OFFICE}/endnotes`, target: "endnotes.xml" }]),
    "word/footnotes.xml": `<w:footnotes ${W}><w:footnote w:id="1">${p("<w:r><w:footnoteRef/></w:r>", r(" One"))}</w:footnote><w:footnote w:id="2">${p(r("* Own"))}</w:footnote><w:footnote w:id="3">${p("<w:r><w:footnoteRef/></w:r>", r(" Two"))}</w:footnote></w:footnotes>`,
    "word/endnotes.xml": `<w:endnotes ${W}><w:endnote w:id="1">${p(r("* End"))}</w:endnote></w:endnotes>`,
  });
  const BODY = p(r("a"), counted(1), r("b"), own(2, star), r("c"), counted(3), r("d"), own(1, star, "end"));
  const { doc } = runImport(file(BODY));
  const words = (d: Document): string => first(d).runs.map((x) => x.text).join("");

  it("shows that, and isn't counted", () => expect(words(doc)).toBe("a1b*c2d*"));

  it.each([["text", BODY], ["a symbol", p(r("b"), own(2, dagger))]])("is saved with it: %s", (_, body) => {
    const once = writeDocx(runImport(file(body)).doc).bytes;
    const twice = writeDocx(runImport(once).doc).bytes;
    for (const bytes of [once, twice]) expect(bodyOf(bytes)).toBe(body);
    const note = /<w:footnote w:id="2">.*?<\/w:footnote>/s.exec(strFromU8(unzipSync(twice)["word/footnotes.xml"]!))![0];
    expect(note).toContain("* Own");
    expect(note).not.toContain("<w:footnoteRef/>");
  });

  it("stays when others come and go, and goes itself", () => {
    const at = { blockId: first(doc).id, offset: 0 };
    const added = insertFootnoteCmd()({ doc, selection: { anchor: at, focus: at } } as never)!.ops.reduce((d, op) => applyOp(d, op).doc, doc);
    expect(words(added)).toBe("1a2b*c3d*");
    const without = (id: string): string => words(deleteNoteCmd("footnote", id)({ doc, selection: null } as never)!.ops.reduce((d, op) => applyOp(d, op).doc, doc));
    expect([without("fn1"), without("fn2")]).toEqual(["ab*c1d*", "a1bc2d*"]);
    expect(renumberedNotes(undefined, doc)).toEqual([]);
  });

  it("is numbered if the file has no mark for it", () => {
    expect(words(runImport(file(p(r("a"), own(2, "")))).doc)).toBe("a1");
  });
});
