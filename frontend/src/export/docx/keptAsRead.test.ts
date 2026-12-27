// What was read and saved again is what it was: marks beside controls, empty controls, notes with a mark of their own, links that are fields.
import { describe, expect, it } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import { applyOp, DocumentEditor, isHiddenParagraph, renumberedNotes, type Document, type Paragraph } from "@cw/shared";
import { deleteNoteCmd, insertFootnoteCmd, setSdtContent } from "../../editor/commands";
import { CONTENT_TYPES_XML, documentXml, makeDocx, relsXml, simpleDocx } from "../../import/docx/fixture";
import { runImport } from "../../import/docx/pipeline";
import { writeDocx } from "./writeDocx";

const r = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (...inner: string[]): string => `<w:p>${inner.join("")}</w:p>`;
const control = (content: string, kind = "<w:text/>"): string => `<w:sdt><w:sdtPr><w:tag w:val="T"/>${kind}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const char = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const instr = (text: string): string => `<w:r><w:instrText xml:space="preserve"> ${text} </w:instrText></w:r>`;
const field = (instruction: string, result: string): string => char("begin") + instr(instruction) + char("separate") + result + char("end");
const FROM = '<w:bookmarkStart w:id="0" w:name="mark"/>';
const TO = '<w:bookmarkEnd w:id="0"/>';

const bodyOf = (bytes: Uint8Array): string =>
  /<w:body>(.*?)(?:<w:sectPr.*)?<\/w:body>/s.exec(strFromU8(unzipSync(bytes)["word/document.xml"]!))![1]!
    .replace(/<w:(rPr|pPr)>.*?<\/w:\1>/gs, "").replace(/<w:t>/g, '<w:t xml:space="preserve">');
/** Saved, and saved again. */
const saves = (body: string): string[] => {
  const first = writeDocx(runImport(simpleDocx(body)).doc).bytes;
  return [bodyOf(first), bodyOf(writeDocx(runImport(first).doc).bytes)];
};
const same = (body: string): void => expect(saves(body)).toEqual([body, body]);
const opened = (body: string): Document => runImport(simpleDocx(body)).doc;
const first = (doc: Document): Paragraph => doc.blocks[0] as Paragraph;

describe("a bookmark in a paragraph with a content control", () => {
  const rich = (content: string): string => control(content, "");
  it.each([
    ["elsewhere", p(r("a"), FROM, r("b"), TO, r("c"), control(r("d")), r("e"))],
    ["around it", p(r("a"), FROM, control(r("b")), TO, r("c"))],
    ["at one place beside it", p(r("a"), FROM, TO, control(r("b")))],
    ["from the text into it", p(FROM, r("a"), rich(r("b") + TO + r("c")))],
    ["inside of it", p(r("a"), rich(r("b") + FROM + r("c") + TO + r("d")), r("e"))],
    ["between two of them", p(rich(r("a")), FROM, r("b"), TO, rich(r("c")))],
    ["across one inside another", p(rich(r("a") + FROM + rich(r("b")) + r("c") + TO + r("d")))],
  ])("stays where it is: %s", (_, body) => same(body));

  it("has all of a control that holds only text: Word opens no file with one that begins or ends in it", () => {
    const whole = p(r("a"), FROM, control(r("bcd")), TO, r("e"));
    expect(saves(p(r("a"), control(r("b") + FROM + r("c") + TO + r("d")), r("e")))).toEqual([whole, whole]);
    const into = p(FROM, r("a"), control(r("bc")), TO, r("d"));
    expect(saves(p(FROM, r("a"), control(r("b") + TO + r("c")), r("d")))).toEqual([into, into]);
  });
});

describe("an in-line content control without content", () => {
  it.each([["", "<w:text/>"], ["<w:r><w:t></w:t></w:r>", "<w:text/>"], ["", '<w:showingPlcHdr/><w:text/>'], ["", '<w14:checkbox><w14:checked w14:val="0"/></w14:checkbox>']])("stays, and takes no room: %s%s", (content, kind) => {
    const body = p(r("a "), control(content, kind), r(" b"));
    const saved = p(r("a "), control("", kind).replace("<w:sdtContent></w:sdtContent>", "<w:sdtContent/>"), r(" b"));
    expect(saves(body).map((x) => x.replace("<w:sdtContent></w:sdtContent>", "<w:sdtContent/>"))).toEqual([saved, saved]);
    expect(first(opened(body)).runs.filter((x) => !x.style.hidden).map((x) => x.text).join("")).toBe("a  b");
  });

  it("doesn't hide its paragraph", () => {
    const only = first(opened(p(control(""))));
    expect(isHiddenParagraph(only) && !only.style.markShown).toBe(false);
  });

  it("can be filled in, and that shows", () => {
    const doc = opened(p(r("a "), control(""), r(" b")));
    const id = Object.keys(doc.sdts!)[0]!;
    const state = { doc, selection: { anchor: { blockId: first(doc).id, offset: 0 }, focus: { blockId: first(doc).id, offset: 0 } } };
    const typed = setSdtContent(id, "Ann")(state as never)!.ops.reduce((d, op) => applyOp(d, op).doc, doc);
    for (const now of [new DocumentEditor(doc).setSdtText(id, "Ann").doc, typed]) {
      expect(first(now).runs.map((x) => [x.text, !!x.style.hidden, x.style.sdtPath])).toEqual([["a ", false, undefined], ["Ann", false, [id]], [" b", false, undefined]]);
    }
  });
});

it("the space that Word puts into a citation is text before it", () => {
  const body = p(r("As Smith"), field("CITATION Smi93", r(" (1993)")), r(" says"));
  expect(first(opened(body)).runs.map((x) => [x.text, x.style.fieldId !== undefined])).toEqual([["As Smith ", false], ["(1993)", true], [" says", false]]);
});

describe("a link that is a field", () => {
  const linked = (body: string, block = 0): (string | undefined)[][] => (opened(body).blocks[block] as Paragraph).runs.map((x) => [x.text, x.style.link]);
  const URL = 'HYPERLINK "https://example.com/a?b=1&amp;c=2"';
  const TO_IT = "https://example.com/a?b=1&c=2";

  it("is one, and nothing beside it", () => {
    const want = [["a ", undefined], ["here", TO_IT], [" b", undefined]];
    expect(linked(p(r("a "), field(URL, r("here")), r(" b")))).toEqual(want);
    expect(linked(p(r("a "), `<w:fldSimple w:instr="${URL.replace(/"/g, "&quot;")}">${r("here")}</w:fldSimple>`, r(" b")))).toEqual(want);
    expect(linked(p(`<w:r><w:t xml:space="preserve">a </w:t><w:fldChar w:fldCharType="begin"/><w:instrText>${URL}</w:instrText><w:fldChar w:fldCharType="separate"/><w:t>here</w:t><w:fldChar w:fldCharType="end"/><w:t xml:space="preserve"> b</w:t></w:r>`))).toEqual(want);
  });

  it("with a place there, and with a tip", () => {
    expect(linked(p(field('HYPERLINK "https://example.com" \\l "place" \\o "Tip"', r("x"))))).toEqual([["x", "https://example.com#place"]]);
    expect(linked(p(field('HYPERLINK "https://example.com" \\o "Tip"', r("x"))))).toEqual([["x", "https://example.com"]]);
    expect(linked(p(field('HYPERLINK \\l "place"', r("x"))))).toEqual([["x", "#place"]]);
  });

  it("around another field, and within one", () => {
    expect(linked(p(field(URL, r("page ") + field("PAGEREF mark \\h", r("3")))))).toEqual([["page 3", TO_IT]]);
    expect(linked(p(field("QUOTE x", r("see ") + field(URL, r("here")))))).toEqual([["see ", undefined], ["here", TO_IT]]);
  });

  it("over two paragraphs is on the first, and a warning says so", () => {
    const body = p(char("begin"), instr(URL), char("separate"), r("one")) + p(r("two"), char("end")) + p(r("three"));
    expect([0, 1, 2].map((i) => linked(body, i)[0]![1])).toEqual([TO_IT, undefined, undefined]);
    expect(runImport(simpleDocx(body)).warnings.map((w) => w.code)).toContain("link-over-paragraphs");
  });

  it("is saved as Word's other kind of link, once and for all", () => {
    const [one, two] = saves(p(field(URL, r("here"))));
    expect(one).toMatch(/^<w:p><w:hyperlink r:id="\w+"><w:r><w:t xml:space="preserve">here<\/w:t><\/w:r><\/w:hyperlink><\/w:p>$/);
    expect(two).toBe(one);
  });
});

describe("what stands before the number of a note", () => {
  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const NUMBER = "<w:r><w:footnoteRef/></w:r>";
  const file = (note: string): Uint8Array => makeDocx({
    "[Content_Types].xml": CONTENT_TYPES_XML,
    "word/document.xml": documentXml(p(r("a"), '<w:r><w:footnoteReference w:id="1"/></w:r>')),
    "word/_rels/document.xml.rels": relsXml([{ id: "rId1", type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes", target: "footnotes.xml" }]),
    "word/footnotes.xml": `<w:footnotes ${W}><w:footnote w:id="1">${note}</w:footnote></w:footnotes>`,
  });
  const noteOf = (bytes: Uint8Array): string => /<w:footnote w:id="1">(.*?)<\/w:footnote>/s.exec(strFromU8(unzipSync(bytes)["word/footnotes.xml"]!))![1]!.replace(/<w:(rPr|pPr)>.*?<\/w:\1>/gs, "").replace(/<w:t>/g, '<w:t xml:space="preserve">');

  it.each([
    ["(1) Text", p(r("("), NUMBER, r(") Text"))],
    ["[1]", p(r("["), NUMBER, r("]"))],
    ["see 1.", p(r("see "), NUMBER, r(". Text"))],
    ["a symbol", p('<w:r><w:sym w:font="Symbol" w:char="F0A7"/></w:r>', NUMBER, r("Text"))],
    ["nothing after it", p(r("("), NUMBER)],
    ["in a control for text", p(control(r("(")), NUMBER, r(") Text"))],
    ["in the second paragraph", p() + p(r("("), NUMBER, r(") Text"))],
    ["nothing", p(NUMBER, r("Text"))],
  ])("stays there: %s", (_, note) => {
    let bytes = file(note);
    for (let i = 0; i < 3; i++) {
      bytes = writeDocx(runImport(bytes).doc).bytes;
      expect(noteOf(bytes).replace(/<w:p\/>/g, "<w:p></w:p>")).toBe(note);
    }
  });

  it.each([
    ["in a control for text with the number and more", p(control(r("(") + NUMBER + r(") T")))],
    ["in a control for text around its paragraph", control(p(r("(") + NUMBER + r(") T")))],
    ["nothing, in a control for text around its paragraph", control(p(NUMBER + r("T")))],
  ])("makes the control one for any content, which Word opens: %s", (_, note) => {
    const { doc, warnings } = runImport(file(note));
    expect(warnings).toEqual([]);
    const first = writeDocx(doc);
    expect(first.warnings.map((w) => w.code)).toContain("control-as-rich-text");
    const want = note.replace("<w:text/>", "");
    for (const bytes of [first.bytes, writeDocx(runImport(first.bytes).doc).bytes]) expect(noteOf(bytes)).toBe(want);
  });

  it("goes before it no longer once it is deleted, and what is typed behind the number stays there", () => {
    const { doc } = runImport(file(p(r("("), NUMBER, r(") Text"))));
    const note = Object.values(doc.footnotes!)[0]![0]!;
    const typed = applyOp(doc, { type: "insertText", at: { blockId: note.id, offset: 1 }, text: "x" }).doc;
    expect(noteOf(writeDocx(typed).bytes)).toBe(p(r("("), NUMBER, r("x) Text")));
    const without = applyOp(doc, { type: "deleteRange", blockId: note.id, start: 0, end: 1 }).doc;
    expect(noteOf(writeDocx(without).bytes)).toBe(p(NUMBER, r(") Text")));
  });
});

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

  const thrice = (bytes: Uint8Array): Uint8Array[] => [1, 2, 3].map(() => (bytes = writeDocx(runImport(bytes).doc).bytes));
  const t = (text: string): string => `<w:t xml:space="preserve">${text}</w:t>`;

  it.each(["* ", "*****", "(note)", "[1]", "1a", "12"])("is saved whole: %s", (mark) => {
    const body = p(r("b"), own(2, t(mark)), r("c"));
    for (const bytes of thrice(file(body))) expect(bodyOf(bytes)).toBe(body);
  });

  it("is saved whole with a tab or a line break in it", () => {
    for (const between of ["<w:tab/>", "<w:br/>"]) {
      const body = p(own(2, `${t("*")}${between}${t("x")}`), r("c"));
      for (const bytes of thrice(file(body))) expect(bodyOf(bytes)).toBe(body);
    }
  });

  it("isn't what is typed behind it", () => {
    const { doc: opened } = runImport(file(p(r("b"), own(2, t("(note)")), r("c"))));
    const { blocks: [typed] } = applyOp(opened, { type: "insertText", at: { blockId: first(opened).id, offset: 7 }, text: "new" }).doc;
    expect((typed as Paragraph).runs.map((x) => [x.text, x.style.noteMark])).toEqual([["b", undefined], ["(note)", true], ["newc", undefined]]);
  });

  it("ends at a page break and at the next note in its run", () => {
    const page = '<w:br w:type="page"/>';
    for (const bytes of thrice(file(p(own(2, `${star}${page}${t("x")}`))))) {
      expect(bodyOf(bytes).match(/<w:footnoteReference/g)).toHaveLength(1);
      expect(strFromU8(unzipSync(bytes)["word/document.xml"]!)).toContain("<w:pageBreakBefore/>");
      expect(bodyOf(bytes)).toContain(r("x"));
    }
    for (const bytes of thrice(file(p(own(2, `${star}<w:footnoteReference w:id="1"/>${t("x")}`))))) expect(bodyOf(bytes)).toBe(p(own(2, star), counted(1), r("x")));
  });

  it("or a number stays in a control that holds nothing else", () => {
    for (const note of [counted(1), own(2, star), own(1, star, "end")]) {
      const body = p(r("a"), control(note, "<w:richText/>"), r("b"));
      for (const bytes of thrice(file(body))) expect(bodyOf(bytes)).toContain(note);
    }
  });

  it("or a number is referred to once, whatever is bold in it", () => {
    const { doc: opened } = runImport(file(p(r("a"), counted(1), own(2, t("**")), r("b"))));
    const { blocks: [q] } = opened;
    const split = (q as Paragraph).runs.flatMap((x) => (x.style.footnoteRef === undefined ? [x] : [{ ...x, text: x.style.noteMark ? "*" : "1" }, { text: x.style.noteMark ? "*" : "0", style: { ...x.style, bold: true } }]));
    const body = bodyOf(writeDocx({ ...opened, blocks: [{ ...(q as Paragraph), runs: split }] }).bytes);
    expect(body).toBe(p(r("a"), counted(1), own(2, star), r("*"), r("b")));
  });
});
