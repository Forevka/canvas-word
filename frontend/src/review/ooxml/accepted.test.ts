// What a host and the reader are told when tracked changes of a file couldn't be kept.
import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { CONTENT_TYPES_XML, documentXml, headerPartXml, makeDocx, REL_TYPES, relsXml } from "../../import/docx/fixture";
import { runImport } from "./importReview";
import { box, by, del, ins, MARK_DEL, MARK_INS, p, r, row, table } from "./word";

const file = (body: string, more: Record<string, string> = {}): Uint8Array => makeDocx({ "[Content_Types].xml": CONTENT_TYPES_XML, "word/document.xml": documentXml(body), ...more });
const said = (bytes: Uint8Array, tracked = true) => runImport(bytes, undefined, { tracked }).warnings.filter((w) => w.code === "changes-accepted");
const cell = (inner: string): string => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc>${inner}</w:tc></w:tr></w:tbl>`;

it("says nothing when all are kept, or when nobody asked for them", () => {
  expect(said(file(p(r("a ") + del("old") + ins("new"))))).toEqual([]);
  expect(said(file(cell(p(box(p(ins("new")))) + p(""))), false)).toEqual([]);
});

it("says how many were accepted, and where", () => {
  const inTables = table(row([r("a")]), row([ins("new")], `<w:ins ${by()}/>`), row([del("old")], `<w:del ${by()}/>`));
  expect(said(file(cell(p(box(p(r("in ") + del("old") + ins("new")))) + p("")) + p(r("z"))))).toEqual([
    { code: "changes-accepted", message: `2 tracked changes in this file couldn't be kept and were accepted, all in text boxes.`, count: 2, places: [{ place: "text-box", count: 2 }] },
  ]);
  expect(said(file(`<w:tbl><w:tblPr><w:tblPrChange ${by()}><w:tblPr/></w:tblPrChange></w:tblPr><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc>${inTables}${p("")}</w:tc></w:tr></w:tbl>${p(r("z"))}`))).toEqual([
    { code: "changes-accepted", message: `3 tracked changes in this file couldn't be kept and were accepted: 2 in tables within tables, 1 of formatting.`, count: 3, places: [{ place: "table-in-table", count: 2 }, { place: "formatting", count: 1 }] },
  ]);
});

it("counts a change once in a header that several sections have", () => {
  const ref = `<w:headerReference w:type="default" r:id="rId1"/>`;
  const ends = (n: number): string => p(r(`${n}`), "", `<w:sectPr>${ref}</w:sectPr>`);
  const bytes = file(ends(1) + ends(2) + p(r("last")) + `<w:sectPr/>`, {
    "word/header1.xml": headerPartXml(p(r("early ") + del("old") + ins("new"))),
    "word/_rels/document.xml.rels": relsXml([{ id: "rId1", type: REL_TYPES.header, target: "header1.xml" }]),
  });
  const files = Object.fromEntries(Object.entries(unzipSync(bytes)).map(([name, data]) => [name, strFromU8(data)]));
  files["word/document.xml"] = files["word/document.xml"]!.replace("<w:document ", `<w:document xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" `).replace("<w:sectPr/>", `<w:sectPr><w:headerReference w:type="default" r:id="rId2"/></w:sectPr>`);
  files["word/header2.xml"] = headerPartXml(p(r("last")));
  files["word/_rels/document.xml.rels"] = relsXml([{ id: "rId1", type: REL_TYPES.header, target: "header1.xml" }, { id: "rId2", type: REL_TYPES.header, target: "header2.xml" }]);
  expect(said(makeDocx(files))).toEqual([
    { code: "changes-accepted", message: `2 tracked changes in this file couldn't be kept and were accepted, all in headers or footers of earlier sections.`, count: 2, places: [{ place: "earlier-header", count: 2 }] },
  ]);
});

it("says so of rows of a table in a text box, which has no table here", () => {
  const rows = (...all: string[]): string => p(box(`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>${all.join("")}</w:tbl>${p("")}`));
  const mark = (tag: "ins" | "del"): string => `<w:trPr><w:${tag} ${by()}/></w:trPr>`;
  const tr = (text: string, props = ""): string => `<w:tr>${props}<w:tc>${p(r(text))}</w:tc></w:tr>`;
  expect(said(file(rows(tr("gone", mark("del")), tr("came", mark("ins")), tr("stays"))))[0]).toMatchObject({ count: 2, places: [{ place: "text-box", count: 2 }] });
  expect(said(file(rows(tr("came", mark("ins")), tr("too", mark("ins")))))[0]).toMatchObject({ count: 1 }); // a whole table
});

it("says so of a paragraph break that was added to a row before that was removed", () => {
  const gone = `<w:tr><w:trPr>${MARK_DEL}</w:trPr><w:tc>${p(r("one"), MARK_INS) + p(r("two"))}</w:tc></w:tr>`;
  expect(said(file(table(gone, row([r("stays")])) + p(r("z"))))[0]).toMatchObject({ count: 1, places: [{ place: "paragraph-break", count: 1 }] });
});

it("says so of a number that a paragraph had", () => {
  const numbered = p(r("a"), "", `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/><w:numberingChange ${by()} w:original="%1:1:0:."/></w:numPr>`);
  expect(said(file(numbered))[0]).toMatchObject({ count: 1, places: [{ place: "formatting", count: 1 }] });
});

it("counts what was removed at once as one, whatever is in it", () => {
  const pages = `<w:r><w:br w:type="page"/></w:r>`;
  expect(said(file(p(r("a") + `<w:del ${by()}>${pages}${r("b").replaceAll("w:t", "w:delText")}${pages}</w:del>` + r("c"))))[0]).toMatchObject({ count: 1, places: [{ place: "page-break", count: 1 }] });
});

describe("a change in an equation that stands around its pieces, and not in them", () => {
  const MATH = `xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"`;
  const piece = (text: string): string => `<m:r><m:t>${text}</m:t></m:r>`;
  const line = (inside: string): string => p(r("a ") + `<m:oMath ${MATH}>${inside}</m:oMath>` + r(" b"));
  const letters = (doc: unknown): string => [...JSON.stringify(doc).matchAll(/"type":"ident","text":"(.)"/g)].map((m) => m[1]).join("");
  const change = (tag: "ins" | "del", inside: string): string => `<w:${tag} ${by()}>${inside}</w:${tag}>`;
  const root = `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${piece("q")}</m:e></m:rad>`;

  it.each([true, false])("leaves nothing of what was removed (tracked: %s)", (tracked) => {
    for (const gone of [piece("y"), piece("y") + piece("z"), root]) {
      const { doc, warnings } = runImport(file(line(piece("x") + change("del", gone))), undefined, { tracked });
      expect([letters(doc), JSON.stringify(doc).includes('"rad')]).toEqual(["x", false]);
      if (tracked) expect(warnings.find((w) => w.code === "changes-accepted")).toMatchObject({ count: 1, places: [{ place: "equation", count: 1 }] });
    }
  });

  it("says so of what was added", () => {
    const bytes = file(line(piece("x") + change("ins", piece("y"))));
    expect([letters(runImport(bytes).doc), said(bytes)[0]?.places]).toEqual(["xy", [{ place: "equation", count: 1 }]]);
  });

  it("is a suggestion if it is all of it", () => {
    const { doc, review, warnings } = runImport(file(line(change("del", piece("x") + root))), undefined, { tracked: true });
    expect([letters(doc), review!.suggestions.map((s) => s.kind), warnings.map((w) => w.code)]).toEqual(["xq", ["delete"], []]);
  });
});
