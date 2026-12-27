// The fields of Zotero, Mendeley and EndNote, written as those write them. Each replaces all
// that its field holds whenever it brings the document up to date, so what a field holds in
// the file that is saved has to be what it held before, to the letter.
import "../../layout/test-canvas-setup";

import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { applyOps, deserializeDocument, paragraphsOf, serializeDocument, textOfRuns, type DocPosition, type Document, type FieldDef, type Op, type Paragraph } from "@cw/shared";
import { deleteBackward, insertText, replaceFieldResultCmd, splitParagraph } from "../../editor/commands";
import { insertPasted } from "../../editor/paste";
import type { Command } from "../../editor/state";
import { CONTENT_TYPES_XML, documentXml, headerPartXml, makeDocx, REL_TYPES, relsXml } from "../../import/docx/fixture";
import { parseOoxmlFragment } from "../../import/docx/fragment";
import { runImport } from "../../import/docx/pipeline";
import { rangeToClipboard } from "../../input/clipboard";
import { readPasted } from "../../input/pasteHtml";
import { dom } from "../../input/test-dom";
import { reorderPageGroupsOps } from "../../layout/pageGroups";
import { writeDocx } from "./writeDocx";

const xmlText = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const run = (s: string, props = ""): string => `<w:r>${props && `<w:rPr>${props}</w:rPr>`}<w:t xml:space="preserve">${xmlText(s)}</w:t></w:r>`;
const mark = (type: string, data = ""): string => `<w:r><w:fldChar w:fldCharType="${type}">${data && `<w:fldData xml:space="preserve">${data}</w:fldData>`}</w:fldChar></w:r>`;
/** Word cuts long instructions into several runs. */
const instr = (s: string): string => (s.match(/[^]{1,90}/g) ?? []).map((part) => `<w:r><w:instrText xml:space="preserve">${xmlText(part)}</w:instrText></w:r>`).join("");
const opens = (code: string, data = ""): string => mark("begin", data) + instr(code) + mark("separate");
const field = (code: string, result: string, data = ""): string => opens(code, data) + result + mark("end");
const p = (inner: string): string => `<w:p>${inner}</w:p>`;

const csl = (id: string, shows: string): string =>
  JSON.stringify({
    citationID: id,
    properties: { formattedCitation: `\\uldash{${shows}}`, plainCitation: shows, noteIndex: 0 },
    citationItems: [{ id: 12, uris: ["http://zotero.org/users/local/a1/items/B2"], itemData: { id: 12, type: "book", title: 'On "braces" {and} <i>others</i> \\ & more', author: [{ family: "Ray", given: "A." }], issued: { "date-parts": [["2020"]] } } }],
    schema: "https://github.com/citation-style-language/schema/raw/master/csl-citation.json",
  });
const zotero = (id: string, shows: string): string => ` ADDIN ZOTERO_ITEM CSL_CITATION ${csl(id, shows)} `;
const mendeley = (id: string, shows: string): string => `ADDIN CSL_CITATION ${JSON.stringify({ citationItems: [{ id: "ITEM-1", itemData: { title: "Tides", type: "book" } }], mendeley: { formattedCitation: shows, plainTextFormattedCitation: shows, previouslyFormattedCitation: shows }, properties: { noteIndex: 0 }, id })}`;
const LIST = ' ADDIN ZOTERO_BIBL {"uncited":[],"omitted":[],"custom":[]} CSL_BIBLIOGRAPHY ';
const DATA = "PEVuZE5vdGU+PENpdGU+PEF1dGhvcj5SYXk8L0F1dGhvcj48WWVhcj4yMDE5PC9ZZWFyPjwvQ2l0\r\nZT48L0VuZE5vdGU+";
/** As EndNote does when a citation is too long for the instruction. */
const endnote = (result: string): string =>
  mark("begin", DATA) + instr(" ADDIN EN.CITE ") + mark("begin", DATA) + instr(" ADDIN EN.CITE.DATA ") + mark("end") + mark("separate") + result + mark("end");

/** Every field in a part: what it is and what it holds, with ends of paragraphs as ¶. */
function fieldsOf(xml: string): string[] {
  const out: string[] = [];
  const open: { code: string; holds: string; says: boolean }[] = [];
  const unescaped = (s: string): string => s.replace(/&(lt|gt|quot|apos|amp|#10|#13);/g, (_, e: string) => ({ lt: "<", gt: ">", quot: '"', apos: "'", amp: "&", "#10": "\n", "#13": "\r" })[e]!);
  for (const [all, type, data, code, text] of xml.matchAll(/<w:fldChar w:fldCharType="(\w+)"(?:\/>|>(?:<w:fldData[^>]*>([^<]*)<\/w:fldData>)?<\/w:fldChar>)|<w:instrText[^>]*>([^<]*)<|<w:t(?: [^>]*)?>([^<]*)<|<\/w:p>|<w:tbl>|<w:hyperlink /g)) {
    if (type === "begin") open.push({ code: data ? `[${unescaped(data)}]` : "", holds: "", says: false });
    else if (type === "separate") open.at(-1)!.says = true;
    else if (type === "end") {
      const f = open.pop()!;
      if (open.length > 0 && !open.at(-1)!.says) open.at(-1)!.code += `{${f.code}}`;
      else out.push(`${f.code} = ${f.holds}`);
    } else if (code !== undefined) open.at(-1)!.code += unescaped(code);
    else for (const f of open) if (f.says) f.holds += text !== undefined ? unescaped(text) : all === "</w:p>" ? "¶" : all.startsWith("<w:tbl") ? "▦" : "→";
  }
  expect(open).toEqual([]);
  return out;
}
const partsOf = (bytes: Uint8Array): Record<string, string> => Object.fromEntries(Object.entries(unzipSync(bytes)).filter(([name]) => /\.(xml|rels)$/.test(name)).map(([name, b]) => [name, strFromU8(b)]));
const saved = (doc: Document): Record<string, string> => partsOf(writeDocx(deserializeDocument(serializeDocument(doc))).bytes);
const bodyOf = (doc: Document): string[] => fieldsOf(saved(doc)["word/document.xml"]!);
const file = (body: string, parts: { notes?: string; endnotes?: string; header?: string } = {}): Uint8Array => {
  const rels = [{ id: "rId2", type: REL_TYPES.footnotes, target: "footnotes.xml" }, { id: "rId3", type: REL_TYPES.endnotes, target: "endnotes.xml" }, { id: "rId4", type: REL_TYPES.header, target: "header1.xml" }];
  const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  return makeDocx({
    "[Content_Types].xml": CONTENT_TYPES_XML,
    "word/_rels/document.xml.rels": relsXml(rels),
    "word/document.xml": documentXml(`${body}<w:sectPr><w:headerReference w:type="default" r:id="rId4"/></w:sectPr>`),
    "word/footnotes.xml": `<w:footnotes ${ns}><w:footnote w:id="2">${parts.notes ?? p("")}</w:footnote></w:footnotes>`,
    "word/endnotes.xml": `<w:endnotes ${ns}><w:endnote w:id="2">${parts.endnotes ?? p("")}</w:endnote></w:endnotes>`,
    "word/header1.xml": headerPartXml(parts.header ?? p(run("Header"))),
  });
};
const opened = (body: string): Document => runImport(file(body)).doc;
const paragraph = (doc: Document, starts: string): Paragraph => paragraphsOf(doc).find((q) => textOfRuns(q.runs).startsWith(starts))!;
const after = (doc: Document, ...steps: [starts: string, offset: number, Command][]): Document =>
  steps.reduce((d, [starts, offset, command]) => {
    const at = { blockId: paragraph(d, starts).id, offset };
    return applyOps(d, command({ doc: d, selection: { anchor: at, focus: at } })!.ops);
  }, doc);

describe("the fields of other programs", () => {
  const A = zotero("a1", "(Ray, 2020)");
  const B = zotero("b2", "[1]");
  const NOTE = '<w:r><w:footnoteReference w:id="2"/></w:r><w:r><w:endnoteReference w:id="2"/></w:r>';
  const box = `<w:r><w:drawing><wp:inline><wp:extent cx="1800000" cy="900000"/><wp:docPr id="9" name="Box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1800000" cy="900000"/></a:xfrm><a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent>${p(run("Boxed ") + field(A, run("(Ray, 2020)")) + run("."))}</w:txbxContent></wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
  const bodies: Record<string, string> = {
    "in the middle of a sentence": p(run("Before ") + field(A, run("(Ray, 2020)")) + run(" after.")),
    "two in a paragraph, and side by side": p(run("Before ") + field(A, run("(Ray, 2020)")) + run(" and ") + field(B, run("[1]")) + field(mendeley("c", "[2]"), run("[2]")) + run(".")),
    "the only thing in a paragraph": p(field(A, run("(Ray, 2020)"))),
    "in several looks": p(run("As shown") + field(A, run("(Ray, ") + run("et al.", "<w:i/>") + run(", 2020)", '<w:vertAlign w:val="superscript"/>')) + run(".")),
    "EndNote's, with its data": p(run("Before ") + endnote(run("(Ray, 2019)")) + run(" after ") + field(" ADDIN EN.CITE <EndNote><Cite><Author>Ray</Author></Cite></EndNote>", run("(Ray)")) + run(".")),
    "with links in it": p(run("Before ") + field(A, `${run("(")}<w:hyperlink w:anchor="_ENREF_1">${run("Ray, 2020")}</w:hyperlink>${run(")")}`) + run(" after.")),
    "with no result": p(run("Before") + field(A, "") + run(" after.")),
    "in a table": `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${p(run("In a cell ") + field(A, run("(Ray, 2020)")))}</w:tc></w:tr></w:tbl>${p(run("End"))}`,
    "in a text box": p(run("Beside")) + p(box),
    "in a control": p(`<w:sdt><w:sdtPr><w:alias w:val="Text"/><w:tag w:val="t"/></w:sdtPr><w:sdtContent>${run("Before ")}${field(A, run("(Ray, 2020)"))}${run(" after.")}</w:sdtContent></w:sdt>`),
    "partly in a control": p(run("Before ") + opens(A) + run("(Ray, ") + `<w:sdt><w:sdtPr><w:alias w:val="Year"/></w:sdtPr><w:sdtContent>${run("2020")}</w:sdtContent></w:sdt>` + run(")") + mark("end") + run(" after.")),
    "beside a bookmark": p(`<w:bookmarkStart w:id="1" w:name="here"/>${run("Before ")}${field(A, run("(Ray, 2020)"))}<w:bookmarkEnd w:id="1"/>${run(" after.")}`),
    "all of it in one run, with the text around it": p(`<w:r><w:t xml:space="preserve">Before </w:t><w:fldChar w:fldCharType="begin"/><w:instrText xml:space="preserve">${xmlText(A)}</w:instrText><w:fldChar w:fldCharType="separate"/><w:t>(Ray, 2020)</w:t><w:fldChar w:fldCharType="end"/><w:t xml:space="preserve"> after.</w:t></w:r>`),
    "a list of sources": p(run("Text.")) + p(opens(LIST) + run("Ray, A. (2020). One.")) + p(run("Sun, B. (2021). Two.")) + p(run("Tao, C. (2022). Three.") + mark("end")) + p(run("After.")),
    "a list in the middle of other text": p(run("Sources: ") + opens(LIST) + run("Ray, A. (2020). One.")) + p("") + p(run("Sun, B. (2021). Two.") + mark("end") + run(" That was all.")),
    "a list that ends in the paragraph after it": p(opens("ADDIN Mendeley Bibliography CSL_BIBLIOGRAPHY ") + run("Ray, A. (2020). One.")) + p(run("Sun, B. (2021). Two.")) + p(mark("end") + run("Conclusions")),
    "a list that ends in an empty paragraph": p(opens(" ADDIN EN.REFLIST ") + run("Ray, A. (2020). One.")) + p(run("Sun, B. (2021). Two.")) + p("") + p(mark("end")),
    "a list that begins before its first paragraph": p(run("Sources") + opens(LIST)) + p("") + p(run("Ray, A. (2020). One.")) + p(run("Sun, B. (2021). Two.") + mark("end")),
    "two lists that meet in a paragraph": p(opens(LIST) + run("One.")) + p(run("Two.") + mark("end") + run(" and ") + opens(" ADDIN EN.REFLIST ") + run("Three.")) + p(run("Four.") + mark("end")),
    "a list with a table": p(opens(LIST) + run("One.")) + `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${p(run("Cell"))}</w:tc></w:tr></w:tbl>` + p(run("Two.") + mark("end")),
    "a list in a control": `<w:sdt><w:sdtPr><w:alias w:val="List"/></w:sdtPr><w:sdtContent>${p(opens(LIST) + run("One.")) + p(run("Two.") + mark("end"))}</w:sdtContent></w:sdt>`,
    "Word's own that the editor doesn't know": p(run("Sum: ") + field(" = SUM(ABOVE) \\# \"0.00\" ", run("4.00")) + run(" by ") + field(" USERNAME ", run("Ann")) + run(".")),
  };

  for (const [what, body] of Object.entries(bodies)) {
    it(`hold what they held: ${what}`, () => {
      const doc = opened(body);
      const was = fieldsOf(body);
      expect(was.length).toBeGreaterThan(0);
      const first = saved(doc);
      // Nothing to show takes a hidden space, or the field would be gone.
      const same = (xml: string): string[] => fieldsOf(xml).map((f) => (what === "with no result" ? f.trimEnd() : f));
      expect(same(first["word/document.xml"]!)).toEqual(was.map((f) => (what === "with no result" ? f.trimEnd() : f)));
      expect(same(saved(runImport(writeDocx(doc).bytes).doc)["word/document.xml"]!)).toEqual(same(first["word/document.xml"]!));
    });
  }

  it("hold what they held in notes and headers", () => {
    const story = p(run("See ") + field(A, run("(Ray, 2020)")) + run(" and ") + endnote(run("(Ray, 2019)")) + run("."));
    const list = p(run("Read ") + opens(LIST) + run("One.")) + p(run("Two.") + mark("end") + run(" there."));
    for (const xml of [story, list]) {
      const parts = saved(runImport(file(p(run("Text") + NOTE), { notes: xml, endnotes: xml, header: xml })).doc);
      for (const name of ["footnotes", "endnotes", "header1"]) expect(fieldsOf(parts[`word/${name}.xml`]!), name).toEqual(fieldsOf(xml));
    }
  });

  it("are only text where the field never ends, or not where it began", () => {
    const cell = `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${p(run("A cell ") + opens(A) + run("(Ray, 2020)"))}</w:tc></w:tr></w:tbl>`;
    for (const body of [p(run("Before ") + opens(LIST) + run("One.")) + p(run("Two.")), cell + p(run("End") + mark("end"))]) {
      const doc = opened(body);
      expect(Object.keys(doc.fields ?? {})).toEqual([]);
      expect(fieldsOf(saved(doc)["word/document.xml"]!)).toEqual([]);
      expect(paragraphsOf(doc).some((q) => q.fieldId ?? q.runs.some((r) => r.style.fieldId))).toBe(false);
    }
  });

  describe("while somebody writes", () => {
    const doc = (): Document => opened(p(run("Before ") + field(A, run("(Ray, 2020)")) + run(" after.")) + p(field(B, run("[1]"))));
    const [a, b] = [`${A} = (Ray, 2020)`, `${B} = [1]`];

    it("hold nothing of what is typed or pasted beside them or into them", () => {
      const at = "Before ".length;
      const end = at + "(Ray, 2020)".length;
      expect(bodyOf(after(doc(), ["Before", at, insertText("x")]))).toEqual([a, b]);
      expect(bodyOf(after(doc(), ["Before", end, insertText("x")]))).toEqual([a, b]);
      expect(bodyOf(after(doc(), ["Before", at + 4, insertText("x")]))).toEqual([a, b]);
      expect(bodyOf(after(doc(), ["[1]", 0, insertText("x")]))).toEqual([a, b]);
      expect(bodyOf(after(doc(), ["[1]", 3, insertText("x")]))).toEqual([a, b]);
      expect(bodyOf(after(doc(), ["Before", at + 4, splitParagraph()]))).toEqual([a, b]);
      expect(bodyOf(after(doc(), ["[1]", 3, splitParagraph()], ["[1]", 3, insertText("x")]))).toEqual([a, b]);
      const plain = { text: "pasted", style: paragraph(doc(), "Before").runs[0]!.style };
      expect(bodyOf(after(doc(), ["Before", at + 4, insertPasted({ blocks: [{ kind: "text", runs: [plain], style: {} }], lists: [] } as never)]))).toEqual([a, b]);
    });

    it("hold nothing of what an operation inserts there without saying how it looks", () => {
      const d = doc();
      const { id } = paragraph(d, "Before");
      for (const offset of [7, 18]) expect(bodyOf(applyOps(d, [{ type: "insertText", at: { blockId: id, offset }, text: "x" }]))).toEqual([a, b]);
    });

    it("go whole when a part of them is deleted", () => {
      const d = after(doc(), ["Before", "Before (Ray, 2020)".length, deleteBackward()]);
      expect(textOfRuns(paragraph(d, "Before").runs)).toBe("Before  after.");
      expect(bodyOf(d)).toEqual([b]);
      const { id } = paragraph(doc(), "Before");
      const selected = doc();
      const part = deleteBackward()({ doc: selected, selection: { anchor: { blockId: paragraph(selected, "Before").id, offset: 3 }, focus: { blockId: paragraph(selected, "Before").id, offset: 12 } } })!;
      expect(id).toBeTruthy();
      expect(bodyOf(applyOps(selected, part.ops))).toEqual([b]);
    });

    it("hold only their list, whatever is written before, after and between", () => {
      const list = opened(p(run("Sources: ") + opens(LIST) + run("One.")) + p(run("Two.")) + p(run("Three.") + mark("end") + run(" End.")) + p(run("Later")));
      const code = `${LIST} = `;
      expect(bodyOf(after(list, ["Sources", 9, insertText("mine ")]))).toEqual([`${code}One.¶Two.¶Three.`]);
      expect(bodyOf(after(list, ["Three.", 6, insertText(" mine")]))).toEqual([`${code}One.¶Two.¶Three.`]);
      expect(bodyOf(after(list, ["Three.", 6, splitParagraph()]))).toEqual([`${code}One.¶Two.¶Three.`]);
      expect(bodyOf(after(list, ["Two.", 2, splitParagraph()]))).toEqual([`${code}One.¶Tw¶o.¶Three.`]);
      // As in Word, a paragraph of somebody's own within the list is in it: ended there, the entries
      // after it would be left behind, and be there twice once Zotero has updated the list.
      const between = (text: string): string[] => bodyOf(applyOps(list, [{ type: "insertBlock", index: 1, block: { ...paragraph(opened(p(run(text || "x"))), text || "x"), id: "own", ...(text ? {} : { runs: [] }) } }]));
      expect(between("Mine")).toEqual([`${code}One.¶Mine¶Two.¶Three.`]);
      expect(between("")).toEqual([`${code}One.¶¶Two.¶Three.`]);
    });

    it("say when somebody's own text is in their list, which the program will replace", () => {
      const list = opened(p(run("Sources: ") + opens(LIST) + run("One.")) + p(run("Two.")) + p(run("Three.") + mark("end") + run(" End.")) + p(run("Later")));
      const warned = (d: Document): (string | number)[] => writeDocx(d).warnings.filter((w) => w.code === "text-in-foreign-list").map((w) => w.count);
      const own = (text: string): Document => applyOps(list, [{ type: "insertBlock", index: 1, block: { ...paragraph(opened(p(run(text))), text), id: "own" } }]);
      expect(warned(list)).toEqual([]);
      expect(warned(after(list, ["Sources", 9, insertText("mine ")], ["Three.", 6, insertText(" mine")]))).toEqual([]);
      expect(warned(own("Mine"))).toEqual([1]);
      expect(warned(own(" "))).toEqual([]);
      expect(warned(after(list, ["Two.", 4, insertText(" Mine")]))).toEqual([1]);
      expect(warned(after(list, ["Two.", 4, splitParagraph()], ["Two.", 4, insertText(" Mine")]))).toEqual([1]);
    });

    it("go with a list that is cut or copied whole, and are only text in a part of it", () => {
      const list = opened(p(run("Text")) + p(opens(LIST) + run("One.")) + p(run("Two.")) + p(run("Three.") + mark("end")) + p(run("Later")) + p(""));
      const pasted = (from: [string, number], to: [string, number], cut: boolean): Document => {
        const [anchor, focus] = [from, to].map(([starts, offset]) => ({ blockId: paragraph(list, starts).id, offset })) as [DocPosition, DocPosition];
        const { html } = rangeToClipboard(list, paragraphsOf(list), anchor, focus);
        const left = cut ? applyOps(list, deleteBackward()({ doc: list, selection: { anchor, focus } })!.ops) : list;
        const at = { blockId: left.blocks.at(-1)!.id, offset: 0 };
        return applyOps(left, insertPasted(readPasted(dom(html), html)!)({ doc: left, selection: { anchor: at, focus: at } })!.ops);
      };
      const whole = `${LIST} = One.¶Two.¶Three.`;
      const moved = pasted(["One.", 0], ["Three.", 6], true);
      expect(bodyOf(moved)).toEqual([whole]);
      expect(bodyOf(runImport(writeDocx(moved).bytes).doc)).toEqual([whole]);
      expect(moved.blocks.map((b) => textOfRuns((b as Paragraph).runs)).filter(Boolean)).toEqual(["Text", "Later", "One.", "Two.", "Three."]);
      expect(bodyOf(pasted(["Text", 2], ["Later", 3], false))).toEqual([whole, whole]);
      expect(bodyOf(pasted(["One.", 0], ["Two.", 4], false))).toEqual([whole]);
      expect(bodyOf(pasted(["One.", 1], ["Three.", 6], false))).toEqual([whole]);
    });

    it("hold nothing of what is between, when a page goes that a part of the list is on", () => {
      const list = opened(p(run("Text")) + p(opens(LIST) + run("One.")) + p(run("Two.")) + p(run("Three.") + mark("end")) + p(run("Later")));
      const [two, three, text] = ["Two.", "Three.", "Text"].map((starts) => paragraph(list, starts).id) as [string, string, string];
      expect(bodyOf(applyOps(list, reorderPageGroupsOps(list, two, three, text)))).toEqual([`${LIST} = Two.¶Three.`]);
    });

    it("stay with a list when its first or last entry is deleted", () => {
      const list = opened(p(run("Text")) + p(opens(LIST) + run("One.")) + p(run("Two.")) + p(run("Three.") + mark("end")) + p(run("Later")));
      const gone = (starts: string): Document => applyOps(list, [{ type: "removeBlock", blockId: paragraph(list, starts).id }]);
      expect(bodyOf(gone("One."))).toEqual([`${LIST} = Two.¶Three.`]);
      expect(bodyOf(gone("Three."))).toEqual([`${LIST} = One.¶Two.`]);
      const none = applyOps(list, ["One.", "Two.", "Three."].map((starts): Op => ({ type: "removeBlock", blockId: paragraph(list, starts).id })));
      expect(bodyOf(none)).toEqual([]);
    });
  });
});

describe("a document stored by an earlier version, which kept only the paragraph of a field", () => {
  const stored = (texts: string[], instruction: string, name = "ADDIN"): Document => {
    const doc = opened(texts.map((t) => p(run(t))).join("") + p(run("End")));
    const def: FieldDef = { id: "field0", instruction, name, kind: "custom" };
    return { ...doc, fields: { field0: def }, blocks: doc.blocks.map((b, i) => (i < texts.length ? { ...b, fieldId: "field0" } : b)) };
  };

  it("gets the field where its code says what it showed", () => {
    const text = "It was so (Ray, 2020) and will be.";
    for (const code of [zotero("a", "(Ray, 2020)"), mendeley("a", "(Ray, 2020)"), " ADDIN EN.CITE <EndNote><Cite><DisplayText>(<style face=\"italic\">Ray</style>, 2020)</DisplayText></Cite></EndNote>"]) {
      expect(bodyOf(stored([text], code))).toEqual([`${code} = (Ray, 2020)`]);
    }
  });

  it("gets none where that can't be told, and keeps the text", () => {
    const cases: [string[], string][] = [
      [["It was so (Ray, 2020), as (Ray, 2020) says."], zotero("a", "(Ray, 2020)")],
      [["It was changed since."], zotero("a", "(Ray, 2020)")],
      [["Table 1 shows it."], zotero("a", "1")],
      [["Sources", "Ray, A. (2020). One.", "And what I think of it."], LIST],
      [["It was so (Ray, 2020)."], " ADDIN EN.CITE "],
      [["It was so."], " ADDIN ZOTERO_ITEM CSL_CITATION {broken"],
      [["Sum: 4"], " = SUM(ABOVE) "],
    ];
    for (const [texts, code] of cases) {
      const doc = stored(texts, code);
      expect(bodyOf(doc), texts[0]).toEqual([]);
      expect(paragraphsOf(runImport(writeDocx(doc).bytes).doc).map((q) => textOfRuns(q.runs)).filter((t) => t && t !== "Header")).toEqual([...texts, "End"]);
    }
  });

  it("keeps what the host works out, which is its paragraphs", () => {
    expect(bodyOf(stored(["One", "Two"], ' MYCHART "sales" ', "MYCHART"))).toEqual([' MYCHART "sales"  = One¶Two']);
  });
});

describe("a field that the host works out", () => {
  const CHART = ' MYCHART "sales" ';
  const fresh = (body: string): ReturnType<typeof parseOoxmlFragment> => parseOoxmlFragment(body);
  const idOf = (doc: Document): string => Object.keys(doc.fields!)[0]!;
  const updated = (doc: Document, body: string): Document => applyOps(doc, replaceFieldResultCmd(idOf(doc), fresh(body))({ doc, selection: null })!.ops);
  const texts = (doc: Document): string[] => doc.blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : b.kind));

  it("is its paragraph if it has one, and otherwise its text", () => {
    const own = opened(p(field(CHART, run("old"))) + p(field(' MYMAP "x" ', "")));
    expect(Object.values(own.fields!).map((f) => f.kind)).toEqual(["custom", "custom"]);
    expect(own.blocks.slice(0, 2).map((b) => b.fieldId)).toEqual(Object.keys(own.fields!));
    const within = opened(p(run("Sales: ") + field(CHART, run("old")) + run(" so far.")));
    expect(within.blocks[0]!.fieldId).toBeUndefined();
    const now = updated(within, p(run("new")));
    expect(texts(now)).toEqual(["Sales: new so far."]);
    expect(bodyOf(now)).toEqual([`${CHART} = new`]);
  });

  it("keeps all its paragraphs when there is a table among them, saved three times", () => {
    const cell = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>${p(run("cell"))}</w:tc></w:tr></w:tbl>`;
    const read = opened(p(opens(CHART) + run("one")) + cell + p(run("two") + mark("end")) + p(run("after")));
    const made = updated(opened(p(field(CHART, run("old"))) + p(run("after"))), p(run("one")) + cell + p(run("two")));
    for (let doc of [read, made]) for (let i = 0; i < 3; i++) {
      const xml = strFromU8(unzipSync(writeDocx(doc).bytes)["word/document.xml"]!);
      const [begin, one, table, two, end, after] = ['"begin"', ">one<", "<w:tbl>", ">two<", '"end"', ">after<"].map((x) => xml.indexOf(x));
      expect([begin, one, table, two, end, after]).toEqual([begin, one, table, two, end, after].sort((a, b) => a! - b!));
      expect(begin).toBeGreaterThan(0);
      doc = runImport(writeDocx(doc).bytes).doc;
    }
  });

  it("leaves the text around it alone when its result takes several paragraphs", () => {
    const within = opened(p(run("Sales: ") + field(CHART, run("old")) + run(" so far.")));
    const now = updated(within, p(run("one")) + p(run("two")));
    expect(texts(now)).toEqual(["Sales: ", "one", "two", " so far."]);
    expect(bodyOf(now)).toEqual([`${CHART} = one¶two`]);
    expect(bodyOf(updated(now, p(run("three"))))).toEqual([`${CHART} = three`]);
    const wide = opened(p(run("Sales: ") + opens(CHART) + run("one")) + p(run("two") + mark("end") + run(" so far.")));
    expect(texts(updated(wide, p(run("three"))))).toEqual(["Sales: ", "three", " so far."]);
  });
});

describe("the panes of add-ins", () => {
  it("come back with what the add-in keeps there", () => {
    const REL = "http://schemas.microsoft.com/office/2011/relationships";
    const type = (part: string, kind: string): string => `<Override PartName="/word/webextensions/${part}.xml" ContentType="application/vnd.ms-office.${kind}+xml"/>`;
    const panes = '<wetp:taskpanes xmlns:wetp="http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11"><wetp:taskpane dockstate="right" visibility="0" width="350" row="0"><wetp:webextensionref xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></wetp:taskpane></wetp:taskpanes>';
    const extension = '<we:webextension xmlns:we="http://schemas.microsoft.com/office/webextensions/webextension/2010/11" id="{1}"><we:properties><we:property name="MENDELEY_CITATIONS" value="[{&quot;id&quot;:1}]"/></we:properties></we:webextension>';
    const bytes = makeDocx({
      "[Content_Types].xml": CONTENT_TYPES_XML.replace("</Types>", `${type("taskpanes", "webextensiontaskpanes")}${type("webextension1", "webextension")}</Types>`),
      "_rels/.rels": relsXml([{ id: "rId1", type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument", target: "word/document.xml" }, { id: "rId2", type: `${REL}/webextensiontaskpanes`, target: "word/webextensions/taskpanes.xml" }]),
      "word/document.xml": documentXml(p(run("Text"))),
      "word/webextensions/taskpanes.xml": panes,
      "word/webextensions/_rels/taskpanes.xml.rels": relsXml([{ id: "rId1", type: `${REL}/webextension`, target: "webextension1.xml" }]),
      "word/webextensions/webextension1.xml": extension,
    });
    const parts = saved(runImport(bytes).doc);
    expect(parts["word/webextensions/taskpanes.xml"]).toBe(panes);
    expect(parts["word/webextensions/webextension1.xml"]).toBe(extension);
    expect(parts["_rels/.rels"]).toContain(`${REL}/webextensiontaskpanes`);
    expect(parts["word/_rels/document.xml.rels"]).not.toContain("webextension");
  });
});
