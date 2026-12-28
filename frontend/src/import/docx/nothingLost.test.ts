// Every letter of a file is in the document, or a warning says that it isn't.
// @vitest-environment node
import { readdirSync, readFileSync } from "node:fs";
import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import type { Document } from "@cw/shared";
import { runImport as reviewed } from "../../review/ooxml/importReview";
import { writeDocx } from "../../export/docx/writeDocx";
import { simpleDocx } from "./fixture";
import { runImport as plain } from "./pipeline";
import { attr, children, parseXml, type XmlNode } from "./xml";

const withReview: typeof reviewed = (bytes) => reviewed(bytes, undefined, { tracked: true });

const FIXTURES = `${__dirname}/__fixtures__`;
const squeeze = (s: string): string => s.replace(/[\s\u00ad\u2011]/g, "");

/** What w:t and m:t say, but not numbers of pages, which are worked out here. */
function said(xml: string): string[] {
  const out: string[] = [];
  let field: string[] = [];
  const walk = (n: XmlNode): void => {
    if (n.tagName === "w:fldChar") {
      const type = attr(n, "w:fldCharType");
      if (type === "begin") field.push("");
      if (type === "end") field = field.slice(0, -1);
    }
    if (n.tagName === "w:instrText" && field.length > 0) field[field.length - 1] += n.children.join("");
    if (n.tagName === "mc:AlternateContent") return children(n).slice(0, 1).forEach(walk);
    if (n.tagName !== "w:t" && n.tagName !== "m:t") return children(n).forEach(walk);
    const text = squeeze(n.children.filter((c) => typeof c === "string").join(""));
    if (text && !/^\s*(?:PAGE|NUMPAGES|SECTIONPAGES|PAGEREF)\b/.test(field.at(-1) ?? "")) out.push(text);
  };
  parseXml(xml, "part").forEach(walk);
  return out;
}

function textIn(x: unknown): string {
  if (Array.isArray(x)) return x.map(textIn).join("");
  if (!x || typeof x !== "object") return "";
  return Object.entries(x).map(([k, v]) => (k === "text" && typeof v === "string" ? squeeze(v) : textIn(v))).join("");
}

const howOften = (s: string): Map<string, number> => [...s].reduce((m, c) => m.set(c, (m.get(c) ?? 0) + 1), new Map<string, number>());

describe.each([["plain", plain], ["with its tracked changes", withReview]] as const)("a file opened %s", (_, open) => {
  it.each(readdirSync(FIXTURES).filter((f) => f.endsWith(".docx")))("has everything of %s", (name) => {
    const bytes = new Uint8Array(readFileSync(`${FIXTURES}/${name}`));
    const { doc } = open(bytes);
    const parts = unzipSync(bytes);
    for (const part of Object.keys(parts).filter((p) => /^word\/(?:document|header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(p))) {
      const file = said(strFromU8(parts[part]!));
      const here = textIn(part === "word/document.xml" ? doc.blocks : doc);
      expect(file.filter((t) => !here.includes(t)), part).toEqual([]);
      const have = howOften(here);
      expect([...howOften(file.join(""))].filter(([c, n]) => n > (have.get(c) ?? 0)), part).toEqual([]);
    }
    const pictures = Object.keys(parts).filter((p) => /^word\/(?:document|header\d*|footer\d*)\.xml$/.test(p)).reduce((n, p) => n + (strFromU8(parts[p]!).match(/<a:blip /g)?.length ?? 0), 0);
    expect(JSON.stringify(doc).match(/"kind":"image"/g)?.length ?? 0).toBeGreaterThanOrEqual(pictures);
  });
});

const r = (text: string): string => `<w:r><w:t>${text}</w:t></w:r>`;
const p = (x: string): string => `<w:p>${x}</w:p>`;
const by = 'w:id="1" w:author="Ann" w:date="2026-01-01T00:00:00Z"';
const cell = (x: string, pr = ""): string => `<w:tc><w:tcPr>${pr}</w:tcPr>${x}</w:tc>`;
const table = (rows: string): string => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows}</w:tbl>`;
const control = (x: string, pr = '<w:tag w:val="t"/>'): string => `<w:sdt><w:sdtPr>${pr}</w:sdtPr><w:sdtContent>${x}</w:sdtContent></w:sdt>`;
const char = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const instr = (text: string): string => `<w:r><w:instrText>${text}</w:instrText></w:r>`;
const math = (x: string): string => `<m:oMath>${x}</m:oMath>`;
const shape = (x: string): string =>
  `<w:r><w:drawing><wp:inline><wp:extent cx="1000000" cy="500000"/><wp:docPr id="7" name="s"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:spPr><a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent>${x}</w:txbxContent></wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
const pict = (x: string, shapes = `<v:shape style="width:80pt;height:40pt"><v:textbox><w:txbxContent>${x}</w:txbxContent></v:textbox></v:shape>`): string => `<w:r><w:pict>${shapes}</w:pict></w:r>`;
const ruby = (base: string, guide: string): string => `<w:r><w:ruby><w:rubyPr/><w:rt>${r(guide)}</w:rt><w:rubyBase>${r(base)}</w:rubyBase></w:ruby></w:r>`;

const KEPT: Record<string, (word: string) => string> = {
  "custom XML around a word": (w) => p(`<w:customXml w:element="e">${r(w)}</w:customXml>`),
  "custom XML around a paragraph": (w) => `<w:customXml w:element="e">${p(r(w))}</w:customXml>`,
  "custom XML around a row": (w) => table(`<w:customXml w:element="e"><w:tr>${cell(p(r(w)))}${cell(p(""))}</w:tr></w:customXml>`),
  "a content control around a row": (w) => table(control(`<w:tr>${cell(p(r(w)))}${cell(p(""))}</w:tr>`)),
  "a row that repeats": (w) => table(`<w:tr>${cell(p(""))}${cell(p(""))}</w:tr>${control(control(`<w:tr>${cell(p(r(w)))}${cell(p(""))}</w:tr>`, "<w15:repeatingSectionItem/>"), "<w15:repeatingSection/>")}`),
  "a content control around a cell": (w) => table(`<w:tr>${control(cell(p(r(w))))}${cell(p(""))}</w:tr>`),
  "text that was moved here": (w) => p(`<w:moveTo ${by}>${r(w)}</w:moveTo>`),
  "a formula that was moved here": (w) => p(`<w:moveTo ${by}>${math(`<m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>${w}</m:t></m:r>`)}</w:moveTo>`),
  "the direction of a text": (w) => p(`<w:dir w:val="rtl"><w:bdo w:val="ltr">${r(w)}</w:bdo></w:dir>`),
  "alternatives around a paragraph": (w) => `<mc:AlternateContent><mc:Choice Requires="wps">${p(r(w))}</mc:Choice><mc:Fallback>${p(r(w))}</mc:Fallback></mc:AlternateContent>`,
  "alternatives around a run": (w) => p(`<mc:AlternateContent><mc:Choice Requires="wps">${r(w)}</mc:Choice><mc:Fallback>${r(w)}</mc:Fallback></mc:AlternateContent>`),
  "a phonetic guide": (w) => p(ruby("base", w)),
  "a text with a phonetic guide": (w) => p(ruby(w, "guide")),
  "a button": (w) => p(char("begin") + instr(` MACROBUTTON NoMacro ${w} `) + char("end")),
  "a text box": (w) => p(shape(p(r(w)))),
  "a table in a text box": (w) => p(shape(table(`<w:tr>${cell(p(r(w)))}</w:tr>`) + p(""))),
  "a formula in a text box": (w) => p(shape(p(`<m:oMathPara>${math(`<m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>${w}</m:t></m:r>`)}</m:oMathPara>`))),
  "text behind a text box": (w) => p(r("a") + shape(p(r("b"))) + r(w)),
  "an old text box": (w) => p(pict(p(r(w)))),
  "text behind an object": (w) => p(`<w:r><w:object/></w:r>${r(w)}`),
  "the second formula of a paragraph": (w) => p(`<m:oMathPara>${math("<m:r><m:t>x</m:t></m:r>")}${math(`<m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>${w}</m:t></m:r>`)}</m:oMathPara>`),
  "text behind a formula": (w) => p(`<m:oMathPara>${math("<m:r><m:t>x</m:t></m:r>")}</m:oMathPara>${r(w)}`),
};

const WARNED: Record<string, [code: string, (word: string) => string]> = {
  "a cell that is merged with the one above": ["merged-cell-text", (w) => table(`<w:tr>${cell(p(r("a")), '<w:vMerge w:val="restart"/>')}${cell(p(""))}</w:tr><w:tr>${cell(p(r(w)), "<w:vMerge/>")}${cell(p(""))}</w:tr>`)],
  "a field without an end": ["field-unclosed", (w) => p(char("begin") + instr(" PAGE ") + char("separate") + r(w))],
  "an old equation": ["field-not-shown", (w) => p(char("begin") + instr(` EQ \\f(${w},2) `) + char("end"))],
  "WordArt": ["wordart-text", (w) => p(pict("", `<v:shape style="width:80pt;height:40pt"><v:textpath string="${w}"/></v:shape>`))],
  "an object": ["objects-skipped", (w) => p(`<w:r><w:object><v:shape><v:textbox><w:txbxContent>${p(r(w))}</w:txbxContent></v:textbox></v:shape></w:object></w:r>`)],
};

describe("text in every place where it can stand", () => {
  const times = (doc: Document): number => JSON.stringify({ ...doc, fields: {} }).split("Findling").length - 1; // shown, not only in the instruction of a field

  it.each(Object.entries(KEPT))("is kept: %s", (_, body) => {
    for (const open of [plain, withReview]) {
      const { doc } = open(simpleDocx(body("Findling")));
      expect(times(doc)).toBe(1);
      expect(times(open(writeDocx(doc).bytes).doc)).toBe(1);
    }
  });

  it.each(Object.entries(WARNED))("is said to be missing: %s", (_, [code, body]) => {
    for (const open of [plain, withReview]) {
      const { doc, warnings } = open(simpleDocx(body("Findling")));
      expect(times(doc)).toBe(0);
      expect(warnings.map((w) => w.code)).toContain(code);
    }
  });

  it("keeps the control around a cell, inside of it", () => {
    const { doc } = plain(simpleDocx(KEPT["a content control around a cell"]!("Findling")));
    const block = doc.blocks[0]!.kind === "table" ? doc.blocks[0]!.rows[0]!.cells[0]!.blocks[0]! : undefined;
    expect(doc.sdts![block!.sdtPath![0]!]!.tag).toBe("t");
  });

  it("follows changes in a row that a content control is around", () => {
    const { doc, review } = withReview(simpleDocx(table(control(`<w:tr>${cell(p(r("a") + `<w:del ${by}><w:r><w:delText>gone</w:delText></w:r></w:del><w:ins ${by}>${r("come")}</w:ins>`))}${cell(p(""))}</w:tr>`))));
    expect(textIn(doc.blocks)).toBe("agonecome");
    expect(review!.suggestions.map((s) => s.kind).sort()).toEqual(["delete", "insert"]);
  });
});
