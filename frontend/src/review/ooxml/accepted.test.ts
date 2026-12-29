// What a host and the reader are told when tracked changes of a file couldn't be kept.
import { strFromU8, unzipSync } from "fflate";
import { expect, it } from "vitest";
import { CONTENT_TYPES_XML, documentXml, headerPartXml, makeDocx, REL_TYPES, relsXml } from "../../import/docx/fixture";
import { runImport } from "./importReview";
import { box, by, del, ins, p, r, row, table } from "./word";

const REST = " The file itself is unchanged until it is saved over.";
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
    { code: "changes-accepted", message: `2 tracked changes in this file couldn't be kept and were accepted, all in text boxes within tables or groups.${REST}`, count: 2, places: [{ place: "text-box", count: 2 }] },
  ]);
  expect(said(file(`<w:tbl><w:tblPr><w:tblPrChange ${by()}><w:tblPr/></w:tblPrChange></w:tblPr><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc>${inTables}${p("")}</w:tc></w:tr></w:tbl>${p(r("z"))}`))).toEqual([
    { code: "changes-accepted", message: `3 tracked changes in this file couldn't be kept and were accepted: 2 in tables within tables, 1 of formatting.${REST}`, count: 3, places: [{ place: "table-in-table", count: 2 }, { place: "formatting", count: 1 }] },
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
    { code: "changes-accepted", message: `2 tracked changes in this file couldn't be kept and were accepted, all in headers or footers of earlier sections.${REST}`, count: 2, places: [{ place: "earlier-header", count: 2 }] },
  ]);
});
