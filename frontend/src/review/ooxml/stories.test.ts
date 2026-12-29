// Tracked changes outside the body: in headers and footers, notes and text boxes.
import { writeFileSync } from "node:fs";
import { bakeReview, parseReview, serializeReview, textOfRuns, type Block, type Document } from "@cw/shared";
import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { CONTENT_TYPES_XML, documentXml, footerPartXml, headerPartXml, makeDocx, REL_TYPES, relsXml } from "../../import/docx/fixture";
import { runExport } from "./exportReview";
import { runImport } from "./importReview";
import { rounds } from "./rounds";
import { box, by, CASES, del, ins, MARK_DEL, MARK_INS, p, r, row, settle, table, wordText } from "./word";

const W = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`;
const rel = (id: number, kind: string, target: string) => ({ id: `rId${id}`, type: REL_TYPES.header.replace(/header$/, kind), target });
interface Parts { body?: string; header?: string; first?: string; footer?: string; footnote?: string; endnote?: string }
const note = (kind: string, text: string): string => `<w:${kind}s ${W}><w:${kind} w:id="2">${text}</w:${kind}></w:${kind}s>`;
function file({ body = p(r("body")), header = p(r("h")), first = p(r("1st")), footer = p(r("f")), footnote = p(r("fn")), endnote = p(r("en")) }: Parts): Uint8Array {
  const bands = `<w:sectPr><w:headerReference w:type="default" r:id="rId1"/><w:headerReference w:type="first" r:id="rId2"/><w:footerReference w:type="default" r:id="rId3"/><w:footerReference w:type="first" r:id="rId3"/><w:titlePg/></w:sectPr>`;
  const notes = p(`<w:r><w:footnoteReference w:id="2"/></w:r><w:r><w:endnoteReference w:id="2"/></w:r>`);
  return makeDocx({
    "[Content_Types].xml": CONTENT_TYPES_XML,
    "word/document.xml": documentXml(body + notes + bands).replace("<w:document ", `<w:document xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" `),
    "word/header1.xml": headerPartXml(header), "word/header2.xml": headerPartXml(first), "word/footer1.xml": footerPartXml(footer),
    "word/footnotes.xml": note("footnote", footnote), "word/endnotes.xml": note("endnote", endnote),
    "word/_rels/document.xml.rels": relsXml([rel(1, "header", "header1.xml"), rel(2, "header", "header2.xml"), rel(3, "footer", "footer1.xml"), rel(4, "footnotes", "footnotes.xml"), rel(5, "endnotes", "endnotes.xml")]),
  });
}

const inBox = (blocks: Block[]): Block[] => blocks.flatMap((b) => (b.kind === "shape" ? b.text!.blocks : []));
/** Each place: how the text gets there, where it is in the model, and in which part of a saved file. */
const PLACES: Record<string, { put: (text: string) => Parts; at: (doc: Document) => Block[]; part: RegExp; tag: string; tables: boolean }> = {
  header: { put: (header) => ({ header }), at: (d) => d.section.header!, part: /header\d*\.xml$/, tag: "w:hdr", tables: true },
  "header of the first page": { put: (first) => ({ first }), at: (d) => d.section.headerFirst!, part: /header\d*\.xml$/, tag: "w:hdr", tables: true },
  footer: { put: (footer) => ({ footer }), at: (d) => d.section.footer!, part: /footer\d*\.xml$/, tag: "w:ftr", tables: true },
  footnote: { put: (footnote) => ({ footnote }), at: (d) => Object.values(d.footnotes!)[0]!, part: /footnotes\.xml$/, tag: "w:footnote", tables: false },
  endnote: { put: (endnote) => ({ endnote }), at: (d) => Object.values(d.endnotes!)[0]!, part: /endnotes\.xml$/, tag: "w:endnote", tables: false },
  "text box": { put: (text) => ({ body: p(r("a")) + p(box(text)) + p(r("b")) }), at: (d) => inBox(d.blocks), part: /document\.xml$/, tag: "w:txbxContent", tables: false },
  "text box beside the text": { put: (text) => ({ body: p(box(text, false) + r("beside")) }), at: (d) => inBox(d.blocks), part: /document\.xml$/, tag: "w:txbxContent", tables: false },
  "text box in a header": { put: (text) => ({ header: p(box(text)) + p(r("b")) }), at: (d) => inBox(d.section.header!), part: /header\d*\.xml$/, tag: "w:txbxContent", tables: false },
};
const said = (doc: Document): string[] => texts(doc.blocks).filter((x) => x && x !== "11"); // but for the numbers of the notes
const texts = (blocks: Block[]): string[] => blocks.flatMap((b) => (b.kind === "paragraph" ? [textOfRuns(b.runs)] : b.kind === "table" ? b.rows.flatMap((x) => x.cells.flatMap((c) => texts(c.blocks))) : []));
const open = (bytes: Uint8Array, tracked = true) => {
  const res = runImport(bytes, undefined, { tracked, collectMediaBytes: true });
  return { doc: res.doc, review: res.review && parseReview(serializeReview(res.review)), warnings: res.warnings.map((w) => w.code).filter((w) => w !== "changes-accepted") }; // which says it once more
};
const save = async ({ doc, review }: ReturnType<typeof open>) => {
  const { bytes, warnings } = await runExport(doc, "docx", {}, undefined, undefined, review);
  return { bytes, warnings: warnings.map((w) => w.code), parts: Object.entries(unzipSync(bytes)).map(([name, data]) => [name, strFromU8(data)] as const) };
};
const HOW = ["accept", "reject"] as const;

describe.each(Object.entries(PLACES))("tracked changes in a %s", (_place, { put, at, part, tag, tables }) => {
  const cases = Object.entries(CASES).filter(([, body]) => tables || !body.includes("<w:tbl>"));
  it.each(cases)("%s: read and written, they are what Word makes of them", async (_name, text) => {
    const bytes = file(put(text));
    const opened = open(bytes);
    const xml = `<x ${W}>${`<${tag}>${text}</${tag}>`}</x>`;
    expect(opened.warnings.filter((w) => /lost|outside|marks/.test(w))).toEqual([]);
    for (const how of HOW) expect(texts(at(bakeReview(opened.doc, opened.review!, how))), how).toEqual(wordText(xml, how, tag));
    expect(texts(at(open(bytes, false).doc)), "opened without them").toEqual(wordText(xml, "accept", tag));
    expect(JSON.stringify(opened.doc)).not.toContain("_cwrev:");

    const saved = await save(opened);
    expect(saved.warnings).toEqual([]);
    const story = saved.parts.filter(([name, content]) => part.test(name) && content.includes(`<${tag}`) && /w:(?:ins|del|moveFrom|moveTo) /.test(content));
    expect(story).toHaveLength(1);
    expect(story[0]![1]).not.toContain("_cwrev");
    for (const how of HOW) {
      const word = open(settle(saved.bytes, how));
      expect(texts(at(word.doc)), `${how} in Word`).toEqual(texts(at(bakeReview(opened.doc, opened.review!, how))));
    }
    const [once, ...again] = await rounds(bytes, 2);
    for (const x of again) expect(x.content).toEqual(once!.content);
  });

  it("of how text and paragraphs look are read and written", async () => {
    const text = p(`<w:r><w:rPr><w:b/><w:rPrChange ${by()}><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>word</w:t></w:r>`, "", `<w:jc w:val="center"/><w:pPrChange ${by()}><w:pPr><w:jc w:val="right"/></w:pPr></w:pPrChange>`);
    const look = (doc: Document): unknown[] => at(doc).flatMap((b) => (b.kind === "paragraph" ? [[b.style.align, b.runs[0]!.style.bold, b.runs[0]!.style.italic]] : []));
    const first = open(file(put(text)));
    for (const o of [first, open((await save(first)).bytes)]) {
      expect([look(o.doc)[0], look(bakeReview(o.doc, o.review!, "reject"))[0]]).toEqual([["center", true, false], ["right", false, true]]);
      expect(o.warnings).toEqual([]);
    }
  });
});

describe("tracked changes beside a page number in a header", () => {
  const char = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
  const page = `${char("begin")}<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>${char("separate")}${r("1")}${char("end")}`;
  it("and of it are read and written", async () => {
    const changes = { [p(r("Page ") + page + r(" of ") + del("ten") + ins("all"))]: ["Page {page} of all", "Page {page} of ten"], [p(r("Page ") + `<w:ins ${by()}>${page}</w:ins>`)]: ["Page {page}", "Page "], [p(r("Page ") + `<w:del ${by()}>${page.replace("w:instrText xml", "w:delInstrText xml").replace("/w:instrText", "/w:delInstrText").replace(/w:t(?=[ >])/g, "w:delText")}</w:del>`)]: ["Page ", "Page {page}"] };
    for (const [header, [accepted, rejected]] of Object.entries(changes)) {
      const first = open(file({ header }));
      const saved = await save(first);
      expect([first.warnings, saved.warnings]).toEqual([[], []]);
      for (const o of [first, open(saved.bytes)]) expect(HOW.map((how) => texts(bakeReview(o.doc, o.review!, how).section.header!))).toEqual([[accepted], [rejected]]);
      expect(HOW.map((how) => texts(open(settle(saved.bytes, how)).doc.section.header!))).toEqual([[accepted], [rejected]]);
    }
  });
});

describe("tracked changes that edits don't reach", () => {
  const cell = (inner: string): string => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc>${inner}</w:tc></w:tr></w:tbl>`;
  const nested = (inner: string): string => cell(cell(inner) + p("")) + p(r("z"));
  it("in a table within a table are accepted when it is opened without them", () => {
    const cases = { [p(r("a ") + del("old") + ins("new"))]: ["a new"], [p(r("a"), MARK_INS) + p(r("b"), MARK_DEL) + p(r("c"))]: ["a", "bc"], [cell(p(r("deep ") + del("old") + ins("new"))) + p(del("x") + r("y"))]: ["deep new", "y"] };
    for (const [text, left] of Object.entries(cases)) {
      const o = open(file({ body: nested(text) }), false);
      expect([said(o.doc), o.warnings]).toEqual([[...left, "z"], ["tracked-changes"]]);
    }
    const rows = table(row([r("a")]), row([ins("new")], `<w:ins ${by()}/>`), row([del("old")], `<w:del ${by()}/>`));
    expect(said(open(file({ body: cell(rows + p("")) + p(r("z")) }), false).doc)).toEqual(["a", "new", "z"]);
    expect(said(open(file({ body: cell(table(row([del("old")], `<w:del ${by()}/>`)) + p("")) + p(r("z")) }), false).doc)).toEqual(["z"]);
  });
  it("in tables within tables within tables are accepted, or stay when they are of text", () => {
    const innermost = table(row([r("a ")]), row([ins("came ") + del("went")], `<w:ins ${by()}/>`));
    const deep = nested(cell(innermost + p(ins("new") + del("old"))) + p(""));
    expect(said(open(file({ body: deep }), false).doc)).toEqual(["a ", "came ", "new", "z"]);
    const o = open(file({ body: deep }));
    expect([said(o.doc), o.review!.suggestions.map((s) => s.kind), o.warnings]).toEqual([["a ", "came went", "newold", "z"], ["delete", "insert", "delete"], ["review-outside-body"]]);
  });
  it("don't include a row that came or went and begins with a table, a text box or an equation", async () => {
    const begins = { table: cell(p(r("in"))), box: p(box(p(r("in")))), equation: p(`<m:oMathPara xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></m:oMathPara>`) };
    const rows = (bs: Block[]): number[] => bs.flatMap((b) => (b.kind === "table" ? [b.rows.length] : []));
    for (const [what, begin] of Object.entries(begins)) for (const [tag, kept] of [["ins", [2, 1]], ["del", [1, 2]]] as const) for (const others of [true, false]) {
      const one = (x: string, tr = ""): string => `<w:tr>${tr}<w:tc>${x}</w:tc></w:tr>`;
      const body = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid>${others ? one(p(r("stays"))) : ""}${one(begin + p(r("mine")), `<w:trPr><w:${tag} ${by()}/></w:trPr>`)}</w:tbl>` + p(r("z"));
      const o = open(file({ body }));
      const left = kept.map((n) => (others ? [n] : n === 2 ? [1] : []));
      expect([what, tag, HOW.map((how) => rows(bakeReview(o.doc, o.review!, how).blocks)), o.warnings]).toEqual([what, tag, left, []]);
      const back = bakeReview(o.doc, o.review!, tag === "ins" ? "accept" : "reject");
      expect(said(back)).toEqual([...(others ? ["stays"] : []), ...(what === "table" ? ["in"] : []), "mine", "z"]);
      expect(rows(open(file({ body }), false).doc.blocks)).toEqual(left[0]);
      const saved = await save(o);
      expect([what, tag, saved.warnings, HOW.map((how) => rows(open(settle(saved.bytes, how)).doc.blocks))]).toEqual([what, tag, [], left]);
    }
  });
  it("in a table in a row that was removed: a row added there is in neither", async () => {
    const mark = (tag: string): string => `<w:trPr><w:${tag} ${by()}/></w:trPr>`;
    const one = (x: string, tr = ""): string => `<w:tr>${tr}<w:tc>${x}</w:tc></w:tr>`;
    const tbl = (...rows: string[]): string => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid>${rows.join("")}</w:tbl>`;
    for (const [inner, left] of [[tbl(one(p(r("in"))), one(p(ins("came")), mark("ins"))), ["in"]], [tbl(one(p(ins("came")), mark("ins"))), []]] as const) {
      const body = tbl(one(p(r("stays"))), one(inner + p(r("under")), mark("del"))) + p(r("z"));
      const o = open(file({ body }));
      const want = [["stays", "z"], ["stays", ...left, "under", "z"]];
      expect(HOW.map((how) => wordText(`<x ${W}><w:body>${body}</w:body></x>`, how).filter((x) => x))).toEqual(want);
      expect(HOW.map((how) => said(bakeReview(o.doc, o.review!, how)))).toEqual(want);
      const { bytes } = await save(o);
      expect(HOW.map((how) => said(open(settle(bytes, how)).doc))).toEqual(want);
    }
  });
  it("in a row that was added stay when they are of formatting", async () => {
    const bold = `<w:r><w:rPr><w:b/><w:rPrChange ${by("Bob")}><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>bold</w:t></w:r>`;
    const middle = p(r("a"), "", `<w:jc w:val="center"/><w:pPrChange ${by("Bob")}><w:pPr/></w:pPrChange>`);
    const added = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc>${p(r("k"))}</w:tc></w:tr><w:tr><w:trPr><w:ins ${by()}/></w:trPr><w:tc>${middle}</w:tc></w:tr></w:tbl>${p(r("z"))}`;
    const look = open(file({ body: added }));
    expect([look.review!.suggestions.map((s) => s.author.firstName).sort(), look.warnings, (await save(look)).parts.some(([, xml]) => xml.includes("<w:pPrChange"))]).toEqual([["Ada", "Bob"], [], true]);
    expect(HOW.map((how) => said(bakeReview(look.doc, look.review!, how)))).toEqual([["k", "a", "z"], ["k", "z"]]);
    for (const inner of [p(r("a ") + bold), cell(p(r("a ") + bold)) + p("")]) {
      const body = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc>${p(r("k"))}</w:tc></w:tr><w:tr><w:trPr><w:ins ${by()}/></w:trPr><w:tc>${inner}</w:tc></w:tr></w:tbl>${p(r("z"))}`;
      const o = open(file({ body }));
      expect([o.review!.suggestions.map((s) => [s.kind, s.author.firstName]).sort(), o.warnings]).toEqual([[["format", "Bob"], ["structural", "Ada"]], []]);
      expect(HOW.map((how) => said(bakeReview(o.doc, o.review!, how)))).toEqual([["k", "a bold", "z"], ["k", "z"]]);
      const saved = await save(o);
      const xml = saved.parts.find(([name]) => name === "word/document.xml")![1];
      expect([saved.warnings, /<w:rPrChange [^>]*w:author="Bob"[^>]*>(.*?)<\/w:rPrChange>/s.exec(xml)?.[1]]).toEqual([[], expect.stringMatching(/<w:i w:val="1"\/>/)]);
      expect(HOW.map((how) => said(open(settle(saved.bytes, how)).doc))).toEqual([["k", "a bold", "z"], ["k", "z"]]);
    }
  });
  it("in thousands of tables within tables are accepted in the time that so many tables take", () => {
    const long = file({ body: nested(p(r("a ") + del("old") + ins("new"))).repeat(4000) });
    const from = performance.now();
    const o = open(long, false);
    expect(performance.now() - from).toBeLessThan(8000);
    expect(said(o.doc)).toEqual(Array(4000).fill(["a new", "z"]).flat());
  });
  it("in a table within a table stay in the file when they are of its text, and a paragraph's end that came or went is accepted", async () => {
    const text = open(file({ body: nested(p(r("a ") + del("old") + ins("new"))) }));
    expect([text.review!.suggestions.map((s) => s.kind), text.warnings]).toEqual([["delete", "insert"], []]);
    expect(HOW.map((how) => said(bakeReview(text.doc, text.review!, how)))).toEqual([["a new", "z"], ["a old", "z"]]);
    const xml = (await save(text)).parts.find(([name]) => name === "word/document.xml")![1];
    expect(HOW.map((how) => wordText(xml, how).filter((x) => x))).toEqual([["a new", "z"], ["a old", "z"]]);
    const ends = open(file({ body: nested(p(r("a"), MARK_INS) + p(r("b"), MARK_DEL) + p(r("c"))) }));
    expect([said(ends.doc), ends.review!.suggestions, ends.warnings]).toEqual([["a", "bc", "z"], [], ["review-outside-body"]]);
  });
  it("in a table within a table are saved when they are of formatting, or beside a field to fill in", async () => {
    const bold = `<w:r><w:rPr><w:b/><w:rPrChange ${by()}><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>bold</w:t></w:r>`;
    const looks = (await save(open(file({ body: nested(p(r("a ") + bold)) })))).parts.find(([name]) => name === "word/document.xml")![1];
    expect(/<w:rPrChange [^>]*>(.*?)<\/w:rPrChange>/s.exec(looks)?.[1]).toMatch(/<w:i w:val="1"\/>/);
    const control = `<w:sdt><w:sdtPr><w:text/></w:sdtPr><w:sdtContent>${r("fill in")}</w:sdtContent></w:sdt>`;
    const beside = (await save(open(file({ body: nested(p(r("a ") + del("old ") + control + ins(" new"))) })))).parts.find(([name]) => name === "word/document.xml")![1];
    expect(HOW.map((how) => wordText(beside, how).filter((x) => x))).toEqual([["a fill in new", "z"], ["a fill in new", "z"]]);
  });
  it("in a text box in a table are accepted, with a notice", () => {
    const o = open(file({ body: cell(p(box(p(r("in ") + del("old") + ins("new")))) + p("")) }));
    expect([/"text":"in [^"]*"/.exec(JSON.stringify(o.doc.blocks[0]))![0], o.review!.suggestions, o.warnings]).toEqual(['"text":"in new"', [], ["review-outside-body"]]);
  });
  it("in the header of an earlier section are accepted, with a notice, and those of the last section stay", () => {
    const ends = `<w:sectPr><w:headerReference w:type="default" r:id="rId9"/></w:sectPr>`;
    const files = unzipSync(file({ body: p(r("one"), "", ends), header: p(r("last ") + del("old") + ins("new")) }));
    const more = Object.fromEntries(Object.entries(files).map(([name, data]) => [name, strFromU8(data)]));
    more["word/header9.xml"] = headerPartXml(p(r("early ") + del("old") + ins("new")) + p(r("x"), MARK_DEL) + p(r("y")));
    more["word/_rels/document.xml.rels"] = more["word/_rels/document.xml.rels"]!.replace("</Relationships>", `<Relationship Id="rId9" Type="${REL_TYPES.header}" Target="header9.xml"/></Relationships>`);
    const o = open(makeDocx(more));
    const early = o.doc.blocks[0]!.kind === "paragraph" ? o.doc.blocks[0]!.style.sectionBreak!.props.header! : [];
    expect([texts(early), texts(o.doc.section.header!), o.review!.suggestions.length, o.warnings]).toEqual([["early new", "xy"], ["last oldnew"], 2, ["review-outside-body"]]);
  });
});

it("a document with changes in every place is written for the check with the schemas", async () => {
  const text = CASES["additions and removals side by side"]! + CASES["words in a sentence"]!;
  const bytes = file({ body: p(r("a")) + p(box(text)) + p(r("b")), header: text + CASES["table rows"]!, first: CASES["moved text"]!, footer: text + p(box(text)), footnote: text, endnote: text });
  const saved = await save(open(bytes));
  expect(saved.parts.filter(([, xml]) => /<w:ins /.test(xml)).map(([name]) => name.replace(/\d+\.xml$/, ".xml")).sort()).toEqual(["word/document.xml", "word/endnotes.xml", "word/footer.xml", "word/footnotes.xml", "word/header.xml", "word/header.xml"]);
  if (process.env["STORIES_OUT"]) writeFileSync(process.env["STORIES_OUT"], saved.bytes);
});
