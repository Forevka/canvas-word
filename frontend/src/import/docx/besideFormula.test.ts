// A display formula has a line of its own only where nothing else is on that line, as measured
// in Word. What stands beside it stays in any case.
// @vitest-environment node
import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { mathToPlainText, type Block, type Document } from "@cw/shared";
import { writeDocx } from "../../export/docx/writeDocx";
import { runImport as reviewed } from "../../review/ooxml/importReview";
import { CONTENT_TYPES_XML, documentXml, makeDocx, relsXml, REL_TYPES, simpleDocx } from "./fixture";
import { runImport } from "./pipeline";

const p = (x: string, pPr = ""): string => `<w:p>${pPr && `<w:pPr>${pPr}</w:pPr>`}${x}</w:p>`;
const r = (x: string, rPr = ""): string => `<w:r>${rPr && `<w:rPr>${rPr}</w:rPr>`}<w:t xml:space="preserve">${x}</w:t></w:r>`;
const mr = (x: string): string => `<m:r><m:t>${x}</m:t></m:r>`;
const math = (...x: string[]): string => x.map((y) => `<m:oMath>${mr(y)}</m:oMath>`).join("");
const display = (...x: string[]): string => `<m:oMathPara>${math(...x)}</m:oMathPara>`;
const BR = "<w:r><w:br/></w:r>";
const TAB = "<w:r><w:tab/></w:r>";
const by = 'w:id="1" w:author="Ann" w:date="2026-01-01T00:00:00Z"';

/** Display formulas are in [ ], inline ones in { }. */
const say = (b: Block): string =>
  b.kind === "equation" ? `[${mathToPlainText(b.equation.root)}]`
  : b.kind === "paragraph" ? b.runs.map((x) => (x.style.equation ? `{${mathToPlainText(x.style.equation.root)}}` : x.text)).join("")
  : b.kind;
const blocks = (doc: Document): string[] => doc.blocks.map(say);
const open = (body: string): Document => runImport(simpleDocx(body)).doc;
const again = (doc: Document): Document => runImport(writeDocx(doc).bytes).doc;

describe("a display formula", () => {
  it.each<[string, string, string[]]>([
    ["alone", p(display("x")), ["[x]"]],
    ["behind text", p(r("a ") + display("x")), ["a {x}"]],
    ["in front of text", p(display("x") + r(" b")), ["{x} b"]],
    ["between text", p(r("a ") + display("x") + r(" b")), ["a {x} b"]],
    ["behind a line break", p(r("a") + BR + display("x")), ["a", "[x]"]],
    ["in front of a line break", p(display("x") + BR + r("b")), ["[x]", "b"]],
    ["between line breaks", p(r("a") + BR + display("x") + BR + r("b")), ["a", "[x]", "b"]],
    ["beside spaces", p(r("a") + BR + r("  ") + display("x") + r(" ") + BR + r("b")), ["a", "[x]", "b"]],
    ["with its number at a tab", p(display("x") + TAB + r("(3)")), ["{x}\t(3)"]],
    ["with its number at a second tab", p(TAB + display("x") + TAB + r("(3)")), ["\t{x}\t(3)"]],
    ["beside another", p(display("x") + display("y")), ["[x]", "[y]"]],
    ["with another in it", p(display("x", "y")), ["[x]", "[y]"]],
    ["with others and text between", p(display("x") + BR + r("so") + BR + display("y")), ["[x]", "so", "[y]"]],
    ["beside hidden text", p(r("h", "<w:vanish/>") + display("x")), ["h{x}"]],
    ["in a link", p(`<w:hyperlink w:anchor="b">${display("x")}</w:hyperlink>`), ["{x}"]],
    ["in an inline content control", p(`<w:sdt><w:sdtPr><w:tag w:val="t"/></w:sdtPr><w:sdtContent>${display("x")}</w:sdtContent></w:sdt>`), ["{x}"]],
    ["that was added", p(`<w:ins ${by}>${display("x")}</w:ins>`), ["[x]"]],
    ["that was deleted", p(r("a") + `<w:del ${by}>${display("x")}</w:del>`), ["a"]],
    ["behind a page break", p(`<w:r><w:br w:type="page"/></w:r>${display("x")}`), ["", "[x]"]],
    ["not in a paragraph", display("x"), ["[x]"]],
  ])("%s", (_, body, expected) => {
    const doc = open(body);
    expect(blocks(doc)).toEqual(expected);
    expect(blocks(again(doc))).toEqual(expected);
  });

  it("stands behind the number of a list item, and counts", () => {
    const list = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>';
    const { doc } = runImport(makeDocx({
      "[Content_Types].xml": CONTENT_TYPES_XML,
      "word/document.xml": documentXml(p(display("x"), list) + p(r("a") + BR + display("y"), list)),
      "word/_rels/document.xml.rels": relsXml([{ id: "n", type: REL_TYPES.numbering, target: "numbering.xml" }]),
      "word/numbering.xml": `<w:numbering xmlns:w="w"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
    }));
    expect(blocks(doc)).toEqual(["{x}", "a", "[y]"]);
    expect(doc.blocks.map((b) => b.kind === "paragraph" && b.style.list !== undefined)).toEqual([true, true, false]);
  });

  it("keeps its number beside it in a table", () => {
    const tc = (x: string): string => `<w:tc><w:tcPr/>${p(x)}</w:tc>`;
    const [t] = open(`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="900"/></w:tblGrid><w:tr>${tc(display("x"))}${tc(r("(3)"))}</w:tr></w:tbl>`).blocks;
    expect(t?.kind === "table" && t.rows[0]!.cells.map((c) => c.blocks.map(say))).toEqual([["[x]"], ["(3)"]]);
  });

  it("keeps its bookmark, and the section that ends with it", () => {
    const doc = open(p(`<w:bookmarkStart w:id="4" w:name="eq"/>${display("x")}<w:bookmarkEnd w:id="4"/>`, '<w:sectPr><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/></w:sectPr>') + p(r("b")));
    expect(doc.bookmarks!.eq!.start.blockId).toBe(doc.blocks[0]!.id);
    expect(doc.blocks.some((b) => b.kind === "paragraph" && b.style.sectionBreak)).toBe(true);
  });

  it("stays a tracked change", () => {
    const { doc, review } = reviewed(simpleDocx(p(r("a") + `<w:del ${by}>${display("x")}</w:del><w:ins ${by}>${display("y")}</w:ins>`)), undefined, { tracked: true });
    expect(blocks(doc)).toEqual(["a{x}{y}"]);
    expect(review!.suggestions.map((s) => [s.kind, s.anchor.start.offset, s.anchor.end.offset])).toEqual([["delete", 1, 2], ["insert", 2, 3]]);
  });

  it("doesn't upset a paragraph that was added with it alone", () => {
    const { doc, warnings } = reviewed(simpleDocx(p(display("x"), `<w:rPr><w:ins ${by}/></w:rPr>`) + p(r("b"))), undefined, { tracked: true });
    expect(blocks(doc)).toEqual(["[x]", "b"]);
    expect(warnings.map((w) => w.code)).toContain("review-paragraph-marks");
  });

  it("doesn't bring back what was deleted in it", () => {
    const { doc, warnings } = runImport(simpleDocx(p(`<m:oMath>${mr("x")}<w:del ${by}>${mr("y")}</w:del><w:ins ${by}>${mr("z")}</w:ins></m:oMath>`)));
    expect(blocks(doc)).toEqual(["{xz}"]);
    expect(warnings.map((w) => w.code)).toContain("math-changes");
  });
});

describe("equations below one another", () => {
  const array = (...rows: string[]): string => p(`<m:oMathPara><m:oMath><m:eqArr><m:eqArrPr><m:maxDist m:val="1"/></m:eqArrPr>${rows.map((x) => `<m:e>${x}</m:e>`).join("")}</m:eqArr></m:oMath></m:oMathPara>`);
  const matrix = (doc: Document) => (doc.blocks[0]!.kind === "equation" ? doc.blocks[0]!.equation.root.children[0]! : undefined);

  it("are aligned at their signs, with their numbers", () => {
    const doc = open(array(mr("a&amp;=b#") + mr("(1)"), mr("c") + mr("&amp;") + mr("=d")));
    const m = matrix(doc);
    expect(m).toMatchObject({ type: "matrix", equations: "numbered", colAlign: ["right", "left", "right"] });
    expect(m!.type === "matrix" && m!.rows.map((row) => row.map(mathToPlainText))).toEqual([["a", "=b", "(1)"], ["c", "=d", ""]]);
    expect(matrix(again(doc))).toEqual(m);
    const xml = strFromU8(unzipSync(writeDocx(doc).bytes)["word/document.xml"]!);
    expect(xml).toContain("<m:eqArr><m:eqArrPr><m:maxDist");
    expect([...xml.matchAll(/<m:t[^>]*>([^<]*)</g)].map((x) => x[1]).join("")).toBe("a&amp;=b#(1)c&amp;=d");
  });

  it("stay equations without any", () => {
    const m = matrix(open(array(mr("a"), mr("b"))));
    expect(m).toEqual(matrix(again(open(array(mr("a"), mr("b"))))));
    expect(m).toMatchObject({ equations: "aligned", rows: [[{}], [{}]] });
  });
});
