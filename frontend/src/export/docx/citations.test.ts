// Sources, citations and bibliographies to and from Word. The first fixture is put together as
// Word writes such a file.
import { describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import {
  applyOp, bakeReview, BIBLIOGRAPHY_BLOCK, blankDocument, buildInstruction, emptyReview, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, displayDocument, isBibliography, resolveSections, textOfRuns,
  type Block, type CitationItem, type Document, type FieldDef, type Paragraph, type Run, type Source,
} from "@cw/shared";
import { CONTENT_TYPES_XML, makeDocx, REL_TYPES, relsXml } from "../../import/docx/fixture";
import { runImport } from "../../import/docx/pipeline";
import { runExport } from "../../review/ooxml/exportReview";
import { runImport as runReviewImport } from "../../review/ooxml/importReview";
import { exportText } from "../text";
import { editCitationCmd, setBibliographyCmd } from "../../editor/citations";
import type { Command } from "../../editor/state";
import { writeDocx } from "./writeDocx";

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const CUSTOM_XML = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml";
const fld = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const instr = (s: string): string => `<w:r><w:instrText xml:space="preserve">${s}</w:instrText></w:r>`;
const t = (s: string, rPr = ""): string => `<w:r>${rPr}<w:t xml:space="preserve">${s}</w:t></w:r>`;
const citation = (code: string, says: string, id: number): string =>
  `<w:sdt><w:sdtPr><w:id w:val="${id}"/><w:citation/></w:sdtPr><w:sdtContent>${fld("begin")}${instr(code)}${fld("separate")}${t(says)}${fld("end")}</w:sdtContent></w:sdt>`;

const SOURCES = `<?xml version="1.0" standalone="no"?>
<b:Sources SelectedStyle="\\APASixthEditionOfficeOnline.xsl" StyleName="APA" Version="6" xmlns:b="http://schemas.openxmlformats.org/officeDocument/2006/bibliography" xmlns="http://schemas.openxmlformats.org/officeDocument/2006/bibliography">
<b:Source><b:Tag>Mor19</b:Tag><b:SourceType>JournalArticle</b:SourceType><b:Guid>{0B8B6A31-1111-4C1C-9E11-0F3B1D7C2A01}</b:Guid><b:Author><b:Author><b:NameList><b:Person><b:Last>Moreau</b:Last><b:First>Lina</b:First><b:Middle>K.</b:Middle></b:Person><b:Person><b:Last>Okafor</b:Last><b:First>Daniel</b:First></b:Person></b:NameList></b:Author></b:Author><b:Title>Wetlands and memory</b:Title><b:JournalName>Journal of Invented Ecology</b:JournalName><b:Year>2019</b:Year><b:Month>March</b:Month><b:Pages>11-29</b:Pages><b:Volume>7</b:Volume><b:Issue>2</b:Issue><b:StandardNumber>10.5555/jie.2019.7</b:StandardNumber><b:RefOrder>1</b:RefOrder></b:Source>
<b:Source><b:Tag>Riv21</b:Tag><b:SourceType>Book</b:SourceType><b:Guid>{0B8B6A31-2222-4C1C-9E11-0F3B1D7C2A02}</b:Guid><b:LCID>en-US</b:LCID><b:Author><b:Author><b:Corporate>River Council</b:Corporate></b:Author></b:Author><b:Title>Rivers &amp; roads</b:Title><b:Year>2021</b:Year><b:City>Lund</b:City><b:Publisher>Harbour Press</b:Publisher><b:Edition>2</b:Edition><b:ShortTitle>Rivers</b:ShortTitle><b:RefOrder>2</b:RefOrder></b:Source>
<b:Source><b:Tag>Fil05</b:Tag><b:SourceType>Film</b:SourceType><b:Author><b:Director><b:NameList><b:Person><b:Last>Haas</b:Last><b:First>Ida</b:First></b:Person></b:NameList></b:Director></b:Author><b:Title>The dry delta</b:Title><b:Year>2005</b:Year></b:Source>
</b:Sources>`;
const PROPS = '<?xml version="1.0"?><ds:datastoreItem ds:itemID="{A1}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="http://schemas.openxmlformats.org/officeDocument/2006/bibliography"/></ds:schemaRefs></ds:datastoreItem>';

const entry = (s: string, before = "", after = ""): string => `<w:p><w:pPr><w:pStyle w:val="Bibliography"/><w:ind w:left="720" w:hanging="720"/></w:pPr>${before}${t(s)}${after}</w:p>`;
function wordFile(sources = SOURCES): Uint8Array {
  const body =
    `<w:p>${t("Rivers move ")}${citation(" CITATION Mor19 \\p 12 \\l 1033 ", "(Moreau &amp; Okafor, 2019, p. 12)", 101)}${t(".")}</w:p>` +
    `<w:p>${t("Both agree")}${citation(" CITATION Riv21 \\n  \\l 1033  \\m Mor19", "(2021; Moreau &amp; Okafor, 2019)", 102)}${t(".")}<w:r><w:footnoteReference w:id="2"/></w:r></w:p>` +
    `<w:sdt><w:sdtPr><w:id w:val="103"/><w:docPartObj><w:docPartGallery w:val="Bibliographies"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent>` +
    `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>${t("References")}</w:p>` +
    `<w:sdt><w:sdtPr><w:id w:val="104"/><w:bibliography/></w:sdtPr><w:sdtContent>` +
    entry("Haas, I. (2005).", fld("begin") + instr(" BIBLIOGRAPHY ") + fld("separate")) + entry("Moreau, L. K. (2019).") + entry("River Council. (2021).") + `<w:p>${fld("end")}</w:p>` +
    `</w:sdtContent></w:sdt></w:sdtContent></w:sdt><w:p>${t("After")}</w:p>`;
  const styles = `<w:styles ${NS}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Bibliography"><w:name w:val="Bibliography"/><w:basedOn w:val="Normal"/></w:style></w:styles>`;
  const notes = `<w:footnotes ${NS}><w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r>${t(" See ")}${citation(" CITATION Riv21 \\p 3 \\l 1033 ", "(River Council, 2021, p. 3)", 105)}${t(".")}</w:p></w:footnote></w:footnotes>`;
  return makeDocx({
    "[Content_Types].xml": CONTENT_TYPES_XML.replace("</Types>", '<Override PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/></Types>'),
    "word/document.xml": `<w:document ${NS}><w:body>${body}</w:body></w:document>`,
    "word/styles.xml": styles,
    "word/footnotes.xml": notes,
    "word/_rels/document.xml.rels": relsXml([
      { id: "rId1", type: REL_TYPES.styles, target: "styles.xml" }, { id: "rId2", type: REL_TYPES.footnotes, target: "footnotes.xml" }, { id: "rId3", type: CUSTOM_XML, target: "../customXml/item1.xml" },
    ]),
    "customXml/item1.xml": sources,
    "customXml/itemProps1.xml": PROPS,
    "customXml/_rels/item1.xml.rels": relsXml([{ id: "rId1", type: `${CUSTOM_XML}Props`, target: "itemProps1.xml" }]),
  });
}
const says = (doc: Document): string[] => (displayDocument(doc)?.doc ?? doc).blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : b.kind));
const partsOf = (doc: Document): Record<string, string> => Object.fromEntries(Object.entries(unzipSync(writeDocx(doc).bytes)).map(([k, v]) => [k, strFromU8(v)]));

describe("a file from Word", () => {
  const { doc } = runImport(wordFile());

  it("has its sources", () => {
    expect(Object.keys(doc.sources!)).toEqual(["Mor19", "Riv21", "Fil05"]);
    expect(doc.sources!["Mor19"]).toEqual({
      tag: "Mor19", type: "article", title: "Wetlands and memory", author: [{ family: "Moreau", given: "Lina K." }, { family: "Okafor", given: "Daniel" }],
      containerTitle: "Journal of Invented Ecology", year: "2019", month: 3, volume: "7", issue: "2", pages: "11-29", DOI: "10.5555/jie.2019.7", guid: "{0B8B6A31-1111-4C1C-9E11-0F3B1D7C2A01}",
    });
    expect(doc.sources!["Riv21"]).toMatchObject({ type: "book", author: [{ literal: "River Council" }], title: "Rivers & roads", edition: "2", carried: ["<b:ShortTitle>Rivers</b:ShortTitle>"] });
    expect(doc.sources!["Fil05"]).toMatchObject({ type: "other", author: [{ family: "Haas", given: "Ida" }] });
    expect(doc.citationSettings).toEqual({ style: "apa", word: { selectedStyle: "\\APASixthEditionOfficeOnline.xsl", styleName: "APA", version: "6" } });
    expect(doc.parts ?? []).toEqual([]);
  });

  it("has live citations, also in its notes, and a live bibliography", () => {
    expect(says(doc)).toEqual([
      "Rivers move (Moreau & Okafor, 2019, p. 12).", expect.stringMatching(/^Both agree\(Moreau & Okafor, 2019; 2021\)\./), "References",
      expect.stringMatching(/^Haas, I\. \(2005\)\. The dry delta/), expect.stringMatching(/^Moreau, L\. K\., & Okafor, D\. \(2019\)\. Wetlands and memory/), expect.stringMatching(/^River Council\. \(2021\)/), "After",
    ]);
    expect(doc.blocks.filter(isBibliography)).toHaveLength(1);
    expect(doc.sdts ?? {}).toEqual({});
    const note = Object.values(displayDocument(doc)!.doc.footnotes!)[0]![0]!;
    expect(textOfRuns(note.runs)).toContain("See (River Council, 2021, p. 3).");
    const specs = Object.values(doc.fields!).map((f) => f.spec);
    expect(specs).toEqual([
      { type: "CITATION", lcid: "1033", items: [{ tag: "Mor19", locator: "12" }] },
      { type: "CITATION", lcid: "1033", items: [{ tag: "Riv21", suppressAuthor: true }, { tag: "Mor19" }] },
      { type: "CITATION", lcid: "1033", items: [{ tag: "Riv21", locator: "3" }] },
    ]);
  });

  it("is written back as Word had it, with one list of sources", () => {
    const parts = partsOf(doc);
    const xml = parts["word/document.xml"]!;
    expect(xml.match(/<w:citation\/>/g)).toHaveLength(2);
    expect(xml.match(/<w:bibliography\/>/g)).toHaveLength(1);
    expect(xml).toContain('<w:instrText xml:space="preserve"> CITATION Mor19 \\p 12 \\l 1033 </w:instrText>');
    expect(xml).toMatch(/<w:instrText[^>]*> BIBLIOGRAPHY <\/w:instrText>/);
    expect(parts["word/footnotes.xml"]).toContain("CITATION Riv21 \\p 3");
    expect((xml.match(/fldCharType="begin"/g) ?? []).length).toBe((xml.match(/fldCharType="end"/g) ?? []).length);
    const lists = Object.entries(parts).filter(([k, v]) => k.startsWith("customXml/item") && v.includes("<b:Sources"));
    expect(lists).toHaveLength(1);
    const sources = lists[0]![1];
    expect(sources).toContain('SelectedStyle="\\APASixthEditionOfficeOnline.xsl" StyleName="APA" Version="6"');
    expect(sources).toContain("<b:SourceType>Film</b:SourceType>");
    expect(sources).toContain("<b:Director>");
    expect(sources).toContain("<b:ShortTitle>Rivers</b:ShortTitle>");
    expect(sources).not.toContain("<b:Author><b:Author><b:NameList><b:Person><b:Last>Haas");
    expect(parts["word/_rels/document.xml.rels"]!.match(/\/customXml"/g)).toHaveLength(1);
    expect(parts["customXml/_rels/item1.xml.rels"]).toContain("customXmlProps");
    expect(parts["[Content_Types].xml"]).toContain("/customXml/itemProps1.xml");
  });

  it("comes back the same", () => {
    const again = runImport(writeDocx(doc).bytes).doc;
    expect(again.sources).toEqual({ ...doc.sources, Fil05: { ...doc.sources!["Fil05"], guid: again.sources!["Fil05"]!.guid } });
    expect(again.citationSettings).toEqual(doc.citationSettings);
    expect(says(again)).toEqual(says(doc));
    expect(Object.values(again.fields!).map((f) => f.spec)).toEqual(Object.values(doc.fields!).map((f) => f.spec));
  });

  it("keeps sources that say next to nothing: Word's placeholders are cited too", () => {
    const list = SOURCES.replace("</b:Sources>", "<b:Source><b:Tag>Placeholder1</b:Tag><b:Guid>{0B8B6A31-3333-4C1C-9E11-0F3B1D7C2A03}</b:Guid></b:Source><b:Source><b:Tag>Nor99</b:Tag><b:SourceType>Book</b:SourceType><b:Year>1999</b:Year><b:Publisher>North</b:Publisher></b:Source></b:Sources>");
    const { doc: d } = runImport(wordFile(list));
    expect(d.sources!["Placeholder1"]).toMatchObject({ tag: "Placeholder1" });
    expect(d.sources!["Nor99"]).toEqual({ tag: "Nor99", type: "book", year: "1999", publisher: "North" });
    expect(Object.keys(runImport(writeDocx(d).bytes).doc.sources!)).toEqual(Object.keys(d.sources!));
  });

  it("keeps a style that Word has and the editor hasn't", () => {
    const { doc: d } = runImport(wordFile(SOURCES.replace("\\APASixthEditionOfficeOnline.xsl", "\\BMC-Medicine.xsl").replace('StyleName="APA"', 'StyleName="BMC"')));
    expect(d.citationSettings).toEqual({ style: "apa", word: { selectedStyle: "\\BMC-Medicine.xsl", styleName: "BMC", version: "6" } });
    expect(partsOf(d)["customXml/item1.xml"]).toContain('SelectedStyle="\\BMC-Medicine.xsl" StyleName="BMC"');
  });

  it("cites by name in Word's GOST, and by number in ours", () => {
    const { doc: d } = runImport(wordFile(SOURCES.replace("\\APASixthEditionOfficeOnline.xsl", "\\GostName.XSL").replace('StyleName="APA"', 'StyleName="GOST - Name Sort"')));
    expect(says(d)[0]).toContain("Moreau");
    expect(partsOf(d)["customXml/item1.xml"]).toContain('StyleName="GOST - Name Sort"');
    expect(runImport(writeDocx({ ...d, citationSettings: { style: "dstu" } }).bytes).doc.citationSettings!.style).toBe("dstu");
  });

  it("leaves a citation's code alone, whatever the order in it", () => {
    const code = " CITATION Riv21 \\n \\p 12 ";
    const file = unzipSync(wordFile());
    file["word/document.xml"] = strToU8(strFromU8(file["word/document.xml"]!).replace(" CITATION Mor19 \\p 12 \\l 1033 ", code));
    expect(partsOf(runImport(zipSync(file)).doc)["word/document.xml"]).toContain(`>${code}<`);
  });

  it("keeps the locks that somebody else put on its fields, also where the citation is changed here", () => {
    const file = unzipSync(wordFile());
    const lock = (xml: string): string => xml.replace(/w:fldCharType="begin"/g, 'w:fldCharType="begin" w:fldLock="1"');
    for (const part of ["word/document.xml", "word/footnotes.xml"]) file[part] = strToU8(lock(strFromU8(file[part]!)));
    const { doc: d } = runImport(zipSync(file));
    expect(says(d)).toEqual(says(doc));
    const count = (x: Document): number[] => ["word/document.xml", "word/footnotes.xml"].map((p) => partsOf(x)[p]!.match(/w:fldLock="true"/g)?.length ?? 0);
    expect(count(doc)).toEqual([0, 0]);
    expect(count(d)).toEqual([3, 1]);
    expect(count(runImport(writeDocx(d).bytes).doc)).toEqual([3, 1]);
    const changed = (command: Command): Document => command({ doc: d, selection: null })!.ops.reduce((x, op) => applyOp(x, op).doc, d);
    expect(count(changed(editCitationCmd(Object.keys(d.fields!)[0]!, [{ tag: "Fil05" }])))).toEqual([3, 1]);
    expect(count(changed(setBibliographyCmd(d.blocks.find(isBibliography)!.id, false)))).toEqual([3, 1]);
    // Simple fields have it too.
    file["word/document.xml"] = strToU8(strFromU8(file["word/document.xml"]!).replace("</w:body>", '<w:p><w:fldSimple w:instr=" CITATION Riv21 " w:fldLock="true"><w:r><w:t>(?)</w:t></w:r></w:fldSimple></w:p></w:body>'));
    expect(count(runImport(zipSync(file)).doc)).toEqual([4, 1]);
  });

  it("has each source once if the file has its list twice", () => {
    const file = unzipSync(wordFile());
    const twice = (list: string): Document => {
      file["customXml/item2.xml"] = strToU8(list);
      file["word/_rels/document.xml.rels"] = strToU8(strFromU8(file["word/_rels/document.xml.rels"]!).replace(/<Relationship Id="rId9"[^>]*>/, "").replace("</Relationships>", `<Relationship Id="rId9" Type="${CUSTOM_XML}" Target="../customXml/item2.xml"/></Relationships>`));
      return runImport(zipSync(file)).doc;
    };
    expect(twice(SOURCES).sources).toEqual(doc.sources);
    expect(twice(SOURCES).parts ?? []).toEqual([]);
    // Another work by the same tag is another source.
    const other = twice(SOURCES.replace("0B8B6A31-1111", "0B8B6A31-9999").replace("Wetlands and memory", "Dry land"));
    expect(Object.values(other.sources!).map((s) => s.title)).toEqual([...Object.values(doc.sources!).map((s) => s.title), "Dry land"]);
  });

  it("keeps Word's list where an earlier version only carried it, once there are sources of ours", () => {
    const part = { path: "customXml/item1.xml", contentType: "application/xml", relType: CUSTOM_XML, text: SOURCES };
    const stored: Document = { ...blankDocument(), parts: [part], sources: { Own1: { tag: "Own1", type: "book", title: "Ours" }, Riv21: { ...doc.sources!["Riv21"]!, title: "Corrected" } } };
    const back = runImport(writeDocx(stored).bytes).doc;
    expect(Object.values(back.sources!).map((s) => s.title)).toEqual(["Ours", "Corrected", "Wetlands and memory", "The dry delta"]);
    expect(back.citationSettings).toEqual(doc.citationSettings);
    expect(partsOf({ ...stored, sources: {} })["customXml/item1.xml"]).toBe(SOURCES);
  });

  it("keeps an empty list of sources as it was, until there is something in it", () => {
    const empty = runImport(wordFile('<b:Sources SelectedStyle="\\APA.XSL" StyleName="APA" xmlns:b="http://schemas.openxmlformats.org/officeDocument/2006/bibliography"/>')).doc;
    expect(empty.sources).toBeUndefined();
    expect(empty.citationSettings).toBeUndefined();
    expect(empty.parts).toHaveLength(1);
    // Without sources nothing can be worked out, so what Word said last stays.
    expect(says(empty).slice(0, 4)).toEqual(["Rivers move (Moreau & Okafor, 2019, p. 12).", expect.stringContaining("(2021; Moreau"), "References", "Haas, I. (2005)."]);
    const parts = partsOf({ ...empty, sources: { A: { tag: "A", type: "book", title: "A book" } } });
    expect(Object.values(parts).filter((x) => x.includes("<b:Sources"))).toHaveLength(1);
  });
});

const run = (text: string, extra: object = {}): Run => ({ text, style: { ...DEFAULT_CHAR_STYLE, ...extra } });
const para = (id: string, ...runs: Run[]): Paragraph => ({ kind: "paragraph", id, revision: 0, runs, style: { ...DEFAULT_PARA_STYLE } });
const field = (id: string, ...items: CitationItem[]): FieldDef => {
  const spec = { type: "CITATION" as const, items };
  return { id, name: "CITATION", kind: "builtin", instruction: buildInstruction(spec), spec };
};
const byTag = (...s: Source[]): Record<string, Source> => Object.fromEntries(s.map((x) => [x.tag, x]));

describe("a document of ours", () => {
  const sources = byTag(
    { tag: "Book", type: "book", title: "A book", author: [{ family: "King", given: "Ada", suffix: "Jr." }], editor: [{ family: "Lee" }], translator: [{ family: "Roy", given: "Bo" }], publisher: "North", publisherPlace: "Oslo", year: "2001", edition: "3", ISBN: "9780000000002", language: "en-GB" },
    { tag: "Part", type: "chapter", title: "A part", author: [{ family: "Li", given: "Wei Ming" }], containerTitle: "The whole", pages: "1–9", year: "n.d.", DOI: "10.5555/x" },
    { tag: "Talk", type: "conference", title: "A talk", containerTitle: "Meeting of makers", publisher: "ACME", year: "2010" },
    { tag: "Thesis", type: "thesis", title: "A thesis", author: [{ family: "Ray" }], publisher: "University of Nowhere", genre: "PhD thesis", year: "2015" },
    { tag: "Report", type: "report", title: "A report", author: [{ literal: "The Office" }], number: "R-7", genre: "White paper", year: "2018" },
    { tag: "Page", type: "webpage", title: "A page", containerTitle: "A site", URL: "https://example.org/a?b=1&c=2", accessed: { year: "2024", month: 5, day: 6 }, year: "2023", month: 12, day: 31 },
    { tag: "Norm", type: "standard", title: "A standard", number: "ISO 1", genre: "International standard", year: "1999" },
    { tag: "Act", type: "law", title: "An act", number: "12-IX", year: "1996" },
    { tag: "Else", type: "other", title: "Something", year: "2000" },
  );
  const list = (data: object): Block => ({ kind: "custom", id: "bib", revision: 0, customType: BIBLIOGRAPHY_BLOCK, data });
  const make = (style: "ieee" | "vancouver" | "dstu" | "apa", data: object = {}): Document => ({
    ...blankDocument(), sources, citationSettings: { style }, fields: { f: field("f", { tag: "Book", locator: "5", prefix: "see" }, { tag: "Act", suffix: "as amended" }) },
    blocks: [para("p", run("So "), run("(old)", { fieldId: "f" }), run(".")), list(data), para("end", run("End"))],
  });

  it("keeps every kind of source and all its fields", () => {
    const again = runImport(writeDocx(make("apa")).bytes).doc;
    for (const s of Object.values(sources)) expect({ ...again.sources![s.tag], guid: undefined }).toEqual({ ...s, guid: undefined });
  });

  it.each(["ieee", "vancouver", "dstu"] as const)("keeps the style %s, and what is listed", (style) => {
    for (const data of [{}, { all: true }]) {
      const doc = make(style, data);
      const again = runImport(writeDocx(doc).bytes).doc;
      expect(again.citationSettings!.style).toBe(style);
      expect(again.blocks.find(isBibliography)!.data).toEqual(data);
      expect(says(again)).toEqual(says(doc));
      expect(Object.values(again.fields!)[0]!.spec).toMatchObject({ items: [{ tag: "Book", locator: "5", prefix: "see" }, { tag: "Act", suffix: "as amended" }] });
    }
  });

  it("keeps the order by the alphabet, as a variable that Word leaves alone, and gives Word the numbers", () => {
    for (const all of [sources, {}]) {
      const doc: Document = { ...make("dstu"), sources: all, citationSettings: { style: "dstu", order: "alphabet" } };
      const parts = partsOf(doc);
      expect(parts["word/settings.xml"]).toContain('<w:docVar w:name="WordCanvas.SourceOrder" w:val="alphabet"/>');
      const again = runImport(writeDocx(doc).bytes).doc;
      expect(again.citationSettings).toMatchObject({ style: "dstu", order: "alphabet" });
      expect(says(again)).toEqual(says(doc));
      expect(again.carried?.["w:docVars"]).toBeUndefined();
    }
    const order = (o?: "alphabet"): string[] =>
      [...partsOf({ ...make("dstu"), citationSettings: { style: "dstu", ...(o ? { order: o } : {}) } })["customXml/item1.xml"]!.matchAll(/<b:Tag>(\w+)<\/b:Tag>(?:(?!<\/b:Source>).)*<b:RefOrder>(\d)/g)].map((m) => `${m[1]} ${m[2]}`);
    expect(order()).toEqual(["Book 1", "Act 2"]);
    expect(order("alphabet")).toEqual(["Book 2", "Act 1"]);
  });

  it("goes by what is shown where an older editor only carried that variable", () => {
    const carried = { settings: '<w:docVars><w:docVar w:name="Mine" w:val="1"/><w:docVar w:name="WordCanvas.SourceOrder" w:val="alphabet"/></w:docVars>' };
    const doc: Document = { ...make("dstu"), carried: { "w:docVars": carried.settings } };
    const xml = partsOf(doc)["word/settings.xml"]!;
    expect(xml).toContain('w:name="Mine"');
    expect(xml).not.toContain("SourceOrder");
    expect(partsOf({ ...doc, citationSettings: { style: "dstu", order: "alphabet" } })["word/settings.xml"]!.match(/SourceOrder/g)).toHaveLength(1);
  });

  const locks = (xml: string): string[] => [...xml.matchAll(/<w:fldChar ([^>]*w:fldCharType="begin"[^>]*)\/>/g)].map((m) => (m[1]!.includes('w:fldLock="true"') ? "locked" : "open"));

  it("locks citations and the list where Word would make others of them, and nowhere else", () => {
    const said = (style: "ieee" | "vancouver" | "dstu" | "apa", order?: "alphabet"): string[] => locks(partsOf({ ...make(style), citationSettings: { style, ...(order ? { order } : {}) } })["word/document.xml"]!);
    for (const style of ["ieee", "vancouver", "apa"] as const) expect(said(style)).toEqual(["open", "open"]);
    for (const style of ["ieee", "vancouver", "dstu"] as const) expect(said(style, "alphabet")).toEqual(["locked", "locked"]);
    expect(said("dstu")).toEqual(["locked", "locked"]);
    expect(said("apa", "alphabet")).toEqual(["open", "open"]);
  });

  it("opens its own locks again with another style", () => {
    const back = runImport(writeDocx(make("dstu")).bytes).doc;
    expect(says(back)).toEqual(says(make("dstu")));
    expect(JSON.stringify(back)).not.toContain('"locked"');
    expect(locks(partsOf({ ...back, citationSettings: { style: "apa" } })["word/document.xml"]!)).toEqual(["open", "open"]);
    // Or if somebody chose that style in Word, or took all sources away there.
    const file = unzipSync(writeDocx(make("dstu")).bytes);
    const list = strFromU8(file["customXml/item1.xml"]!);
    for (const other of [list.replace(/StyleName="[^"]*"/, 'StyleName="APA"').replace(/SelectedStyle="[^"]*"/, 'SelectedStyle="\\APASixthEditionOfficeOnline.xsl"'), list.replace(/<b:Source>.*<\/b:Source>/s, "")]) {
      file["customXml/item1.xml"] = strToU8(other);
      const d = runImport(zipSync(file)).doc;
      expect(JSON.stringify(d)).not.toContain('"locked"');
      expect(says(d).join()).toContain("An act");
      expect(says(runImport(writeDocx(d).bytes).doc).join()).toContain("An act");
      expect(new Set(locks(partsOf({ ...d, citationSettings: { style: "apa" } })["word/document.xml"]!))).toEqual(new Set(["open"]));
    }
  });

  it("keeps somebody's lock through a style that locks as well", () => {
    const d = make("apa");
    const theirs: Document = { ...d, fields: { f: { ...d.fields!["f"]!, locked: true } } };
    const back = runImport(writeDocx({ ...theirs, citationSettings: { style: "dstu" } }).bytes).doc;
    expect(locks(partsOf({ ...back, citationSettings: { style: "apa" } })["word/document.xml"]!)[0]).toBe("locked");
  });

  it("keeps a locked list a list: without a source, with text behind it, and where a section ends in it", () => {
    const list = (doc: Document): string[] => [...partsOf(doc)["word/document.xml"]!.matchAll(/<w:fldChar [^>]*w:fldCharType="begin"[^>]*\/>(?:(?!<w:fldChar).)*BIBLIOGRAPHY/gs)].map((m) => (m[0].includes('w:fldLock="true"') ? "locked" : "open"));
    for (const settings of [{ style: "dstu" }, { style: "ieee", order: "alphabet" }] as const) {
      const empty: Document = { ...blankDocument(), citationSettings: settings, blocks: [para("p", run("So.")), make("dstu").blocks[1]!] };
      const again = runImport(writeDocx(empty).bytes).doc;
      expect(again.citationSettings).toMatchObject(settings);
      expect(again.blocks.some(isBibliography)).toBe(true);
      const file = unzipSync(writeDocx({ ...make("dstu"), fields: { f: field("f", { tag: "Book" }) }, citationSettings: settings }).bytes);
      const xml = strFromU8(file["word/document.xml"]!);
      const end = xml.lastIndexOf('<w:fldChar w:fldCharType="end"/></w:r>') + '<w:fldChar w:fldCharType="end"/></w:r>'.length;
      const behind = `${xml.slice(0, end)}<w:r><w:t>Typed</w:t></w:r>${xml.slice(end)}`;
      const from = xml.indexOf("<w:bibliography/>");
      const section = xml.slice(0, from) + xml.slice(from).replace("</w:pPr>", '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr>');
      for (const changed of [behind, section]) {
        expect(changed).not.toBe(xml);
        file["word/document.xml"] = strToU8(changed);
        const { doc } = runImport(zipSync(file));
        expect(list(doc)).toEqual(["locked"]);
        expect(list(runImport(writeDocx(doc).bytes).doc)).toEqual(["locked"]);
        expect(list({ ...doc, citationSettings: { style: "apa" } })).toEqual(["open"]);
      }
    }
  });

  it("cites a page in Ukrainian in ДСТУ also after Word marked the text as English", () => {
    const text = (lang?: string): Document => ({ ...make("dstu"), blocks: [para("p", run("So ", lang ? { lang: { val: lang } } : {}), run("(old)", { fieldId: "f" }))] });
    const file = unzipSync(writeDocx(text()).bytes);
    const xml = strFromU8(file["word/document.xml"]!);
    file["word/document.xml"] = strToU8(xml.replace(/<w:rPr>/g, '<w:rPr><w:lang w:val="en-US"/>'));
    const back = runImport(zipSync(file)).doc;
    expect(back.blocks[0]).toMatchObject({ runs: [{ style: { lang: { val: "en-US" } } }, {}] });
    expect(says(back)[0]).toContain("с. 5");
    expect(says(runImport(writeDocx(back).bytes).doc)[0]).toContain("с. 5");
    // Marked as English here, it is, also after the file was read once.
    const plain = runImport(writeDocx(text()).bytes).doc;
    const english = { ...plain, blocks: plain.blocks.map((b) => (b.kind === "paragraph" ? { ...b, runs: b.runs.map((r) => ({ ...r, style: { ...r.style, lang: { val: "en-US" } } })) } : b)) };
    expect(says(english)[0]).toContain("p. 5");
    // In a text that is English to begin with it is "p. 5", and stays that.
    expect(says(text("en-US"))[0]).toContain("p. 5");
    expect(says(runImport(writeDocx(text("en-US")).bytes).doc)[0]).toContain("p. 5");
  });

  it("keeps a thesis a thesis, whatever it is called", () => {
    const kinds = [undefined, "Кваліфікаційна робота магістра", "Master's degree project", "Doctoral dissertation", "Thesis"];
    const sources = Object.fromEntries(kinds.map((genre, i) => [`T${i}`, { tag: `T${i}`, type: "thesis" as const, title: "On tides", ...(genre ? { genre } : {}) }]));
    const back = runImport(writeDocx({ ...blankDocument(), sources }).bytes).doc.sources!;
    expect(Object.values(back).map(({ type, genre }) => [type, genre])).toEqual(kinds.map((genre) => ["thesis", genre]));
    expect(Object.values(back).every((s) => !s.carried)).toBe(true);
  });

  it("keeps the ISBN of anything, and what comes after a name", () => {
    const sources = { R: { tag: "R", type: "report" as const, title: "On tides", ISBN: "978-1-4028-9462-6", author: [{ family: "Ray", given: "Ann", suffix: "3rd" }] } };
    expect(runImport(writeDocx({ ...blankDocument(), sources }).bytes).doc.sources!["R"]).toMatchObject(sources.R);
  });

  it("writes what citations say now, not what was kept with them", () => {
    const xml = partsOf(make("ieee"))["word/document.xml"]!;
    expect(xml).not.toContain("(old)");
    expect(xml).toMatch(/\[<\/w:t>|see \[1/);
  });

  it("tells Word not to put the title where the author was left out", () => {
    const doc = (style: "apa" | "mla", locator?: string): string => partsOf({ ...make("apa"), citationSettings: { style }, fields: { f: field("f", { tag: "Book", suppressAuthor: true, ...(locator ? { locator } : {}) }) } })["word/document.xml"]!;
    expect(doc("apa")).toContain("CITATION Book \\n \\t \\l 1033");
    expect(doc("mla", "5")).toContain("CITATION Book \\p 5 \\n \\t \\l 1033");
    expect(doc("mla")).toContain("CITATION Book \\n \\l 1033");
  });

  it("cites in a footnote that was made here", () => {
    const base = make("apa");
    const doc: Document = {
      ...base,
      blocks: [para("p", run("So"), run("1", { footnoteRef: "fn_blk9" }))],
      footnotes: { fn_blk9: [para("n", run("See "), run("(old)", { fieldId: "f" })) as Paragraph] },
    };
    const parts = partsOf(doc);
    expect(parts["word/document.xml"]).toContain('<w:footnoteReference w:id="1"/>');
    expect(parts["word/footnotes.xml"]).toMatch(/<w:footnote w:id="1">.*CITATION Book/s);
    const again = runImport(writeDocx(doc).bytes).doc;
    expect(Object.values(again.fields!)[0]!.spec).toMatchObject({ type: "CITATION", items: [{ tag: "Book" }, { tag: "Act" }] });
  });

  it("marks a citation that was suggested, and reads it back", async () => {
    const doc = make("apa");
    const author = { id: "u", firstName: "Robin", lastName: "" };
    const review = { ...emptyReview("d"), suggestions: [{ id: "s", kind: "insert" as const, anchor: { start: { blockId: "p", offset: 3 }, end: { blockId: "p", offset: 8 } }, author, createdAt: 1_700_000_000_000 }] };
    const { bytes } = await runExport(doc, "docx", {}, undefined, undefined, review);
    const xml = strFromU8(unzipSync(bytes)["word/document.xml"]!);
    expect(xml).toMatch(/<w:sdtContent><w:ins [^>]*>/);
    const back = runReviewImport(bytes, undefined, { tracked: true });
    expect(back.review!.suggestions).toHaveLength(1);
    expect(back.review!.suggestions[0]!.anchor.start.offset).toBe(3);
    expect(says(back.doc)[0]).toBe(says(doc)[0]);
    expect(says(bakeReview(back.doc, back.review!, "reject"))[0]).toBe("So .");
  });
});

describe("a file that nobody wrote by hand", () => {
  const quickly = <T>(work: () => T): T => {
    const from = performance.now();
    const out = work();
    expect(performance.now() - from).toBeLessThan(8000);
    return out;
  };
  const times = (n: number, make: (i: number) => string): string => Array.from({ length: n }, (_, i) => make(i)).join("");
  const root = (inner: string, attrs = ""): string => `<b:Sources ${attrs} xmlns:b="http://schemas.openxmlformats.org/officeDocument/2006/bibliography">${inner}</b:Sources>`;
  const file = (body: string, sources: string): Uint8Array => {
    const parts = unzipSync(wordFile(sources));
    const main = strFromU8(parts["word/document.xml"]!);
    parts["word/document.xml"] = new TextEncoder().encode(main.replace(/<w:body>.*<\/w:body>/s, () => `<w:body>${body}</w:body>`));
    return makeDocx(Object.fromEntries(Object.entries(parts).map(([k, v]) => [k, strFromU8(v)])));
  };

  it("with thousands of sources, citations and authors", () => {
    const n = 3000;
    const person = (i: number): string => `<b:Person><b:Last>Family${i}, Jr.</b:Last><b:First>A${i}</b:First></b:Person>`;
    const sources = times(n, (i) => `<b:Source><b:Tag>${i % 2 ? "Same" : `T${i}`}</b:Tag><b:SourceType>Book</b:SourceType><b:Author><b:Author><b:NameList>${i ? person(i % 7) : times(10_000, person)}</b:NameList></b:Author></b:Author><b:Title>Title ${i}</b:Title><b:Year>2020</b:Year></b:Source>`);
    const bytes = file(times(n, (i) => `<w:p>${citation(` CITATION T${i} \\l 1033 `, "(?)", 1000 + i)}</w:p>`), root(sources));
    const { doc } = quickly(() => runImport(bytes));
    expect(Object.keys(doc.sources!)).toHaveLength(n);
    const again = quickly(() => writeDocx(doc).bytes);
    expect(Object.keys(quickly(() => runImport(again)).doc.sources!)).toHaveLength(n);
  }, 60_000);

  it("with lists that never end, one in another", () => {
    const open = `<w:p>${fld("begin")}${instr(" BIBLIOGRAPHY ")}${fld("separate")}${t("x")}</w:p>`;
    const one = root("<b:Source><b:Tag>A</b:Tag><b:Title>T</b:Title></b:Source>");
    expect(quickly(() => runImport(file(times(8000, () => open), one))).doc.blocks.length).toBeGreaterThan(0);
    const { doc } = quickly(() => runImport(file(`${times(8000, () => open)}<w:p>${times(8000, () => fld("end"))}${t("after")}</w:p>`, one)));
    expect(says(doc).join("")).toContain("after");
  }, 60_000);

  it("with sources that say nothing sensible", () => {
    const deep = `${"<b:X>".repeat(500)}y${"</b:X>".repeat(500)}`;
    const odd = [
      "<b:Source/>", "<b:Source>text</b:Source>", "<b:Other/>", "<b:Source><b:Tag/><b:Title/></b:Source>", `<b:Source><b:Tag>D</b:Tag><b:Title>Deep</b:Title><b:Author>${deep}</b:Author>${deep}</b:Source>`,
      ...["constructor", "__proto__", "toString"].map((w) => `<b:Source><b:Tag>${w}</b:Tag><b:SourceType>${w}</b:SourceType><b:Title>${w}</b:Title><b:LCID>${w}</b:LCID><b:Month>${w}</b:Month><b:Day>99</b:Day></b:Source>`),
      "<b:Source><b:Tag>M</b:Tag><b:Title>M</b:Title><b:Year>2020</b:Year><b:Month>99</b:Month><b:Day>-1</b:Day><b:YearAccessed>x</b:YearAccessed><b:MonthAccessed>1e9</b:MonthAccessed></b:Source>",
    ];
    const codes = [" CITATION ", " CITATION \\l ", " CITATION \\p 3 ", " CITATION constructor ", " CITATION __proto__ \\m ", ' CITATION " ', " CITATION D \\p ", " CITATION M \\m M \\m M \\q \\zz "];
    const body = codes.map((c, i) => `<w:p>${citation(c, `(text ${i})`, 900 + i)}</w:p>`).join("");
    for (const attrs of ["", 'SelectedStyle=""', 'SelectedStyle="constructor"', 'SelectedStyle="\\APA" StyleName="toString"']) {
      const { doc } = runImport(file(body, root(odd.join(""), attrs)));
      expect(says(doc).join()).not.toMatch(/undefined|native code|\[object/);
      expect(says(doc)[0]).toBe("(text 0)");
      expect(Object.keys(doc.sources!)).toEqual(["D", "constructor", "__proto__", "toString", "M"]);
      const again = runImport(writeDocx(doc).bytes).doc;
      expect(says(again)).toEqual(says(doc));
      expect(Object.keys(again.sources!)).toEqual(Object.keys(doc.sources!));
    }
    // Nested deeper than can be read: it stays in the file as it is.
    const deeper = root(`<b:Source>${"<b:X>".repeat(50_000)}${"</b:X>".repeat(50_000)}</b:Source>`);
    expect(runImport(file(body, deeper)).doc.sources).toBeUndefined();
    // What isn't XML at all is no list of sources.
    for (const broken of ["", "<b:Sources", root("<b:Source>").replace("</b:Sources>", "")]) expect(runImport(file(body, broken || " ")).doc.sources).toBeUndefined();
  });

  it("with sources, settings and citations of any other kind in the document, by whatever means", () => {
    const bad: unknown[] = [null, 7, "text", true, [], [null], {}, { a: 1 }];
    const { doc } = runImport(wordFile());
    const [id] = Object.keys(doc.fields!);
    for (const b of bad) {
      const field = doc.fields![id!]!;
      for (const other of [
        { sources: b }, { sources: { Mor19: b } }, { sources: { Mor19: { ...doc.sources!["Mor19"], type: b, title: b, author: b, year: b, month: b, language: b, guid: b, carried: b } } }, { sources: { Mor19: { title: "T", author: [b, { family: b }], carried: [b, "<b:X", "<w:p/>", "<b:A/><b:B/>"] } } },
        { citationSettings: b }, { citationSettings: { style: b, word: b } }, { citationSettings: { style: "of later", word: { selectedStyle: b, styleName: b } } },
        { fields: { ...doc.fields, [id!]: { ...field, spec: { type: "CITATION", items: b } } } }, { fields: { ...doc.fields, [id!]: { ...field, spec: { type: "CITATION", items: [b, { tag: "Mor19", locator: b, prefix: b }] } } } },
      ]) {
        const odd = { ...doc, ...other } as Document;
        const back = runImport(writeDocx(odd).bytes).doc;
        expect(says(back).join()).not.toMatch(/undefined|\[object|NaN/);
        expect(says(back)).toHaveLength(says(odd).length);
      }
    }
  });
});

describe("a list of sources and the sections", () => {
  const make = (): Document => {
    const { doc } = runImport(wordFile());
    const at = doc.blocks.findIndex(isBibliography);
    const p = (id: string, text: string, style: object = {}): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text, style: DEFAULT_CHAR_STYLE }], style: { ...DEFAULT_PARA_STYLE, ...style } });
    const ending = (columns?: { count: number; gapPx: number }): object => ({ sectionBreak: { type: "continuous", props: columns ? { columns } : {} } });
    return { ...doc, blocks: [...doc.blocks.slice(0, at), p("a", "Above", ending()), doc.blocks[at]!, p("z", "", ending({ count: 2, gapPx: 24 })), ...doc.blocks.slice(at + 1)] };
  };

  it("keeps its columns, and stays a list", () => {
    const doc = make();
    const back = runImport(writeDocx(doc).bytes).doc;
    expect(says(back)).toEqual(says(doc));
    const at = back.blocks.findIndex(isBibliography);
    const own = resolveSections(back).find((s) => at >= s.startBlock && at <= s.endBlock)!;
    expect(own.props.columns?.count).toBe(2);
    expect(resolveSections(back)).toHaveLength(3);
  });

  it("that its last entry ends isn't lost: the list is text then", () => {
    const xml = strFromU8(unzipSync(wordFile())["word/document.xml"]!);
    const files = Object.fromEntries(Object.entries(unzipSync(wordFile())).map(([k, v]) => [k, strFromU8(v)]));
    const last = `<w:p>${fld("end")}</w:p>`;
    expect(xml).toContain(last);
    const { doc } = runImport(makeDocx({ ...files, "word/document.xml": xml.replace(last, `<w:p><w:pPr><w:sectPr><w:type w:val="continuous"/><w:pgSz w:w="12240" w:h="15840"/><w:cols w:num="2" w:space="360"/></w:sectPr></w:pPr>${fld("end")}</w:p>`) }));
    expect(resolveSections(doc)[0]!.props.columns?.count).toBe(2);
    expect(says(doc).join()).toContain("River Council. (2021).");
    expect(says(doc).at(-1)).toBe("After");
  });

  it("names pages the way their section does", async () => {
    const doc = make();
    const fields = { ...doc.fields, pg: { id: "pg", name: "PAGEREF", kind: "builtin", instruction: " PAGEREF there ", spec: { type: "PAGEREF", bookmark: "there" } } as FieldDef };
    const at: Paragraph = { kind: "paragraph", id: "pp", revision: 0, runs: [{ text: "?", style: { ...DEFAULT_CHAR_STYLE, fieldId: "pg" } }], style: DEFAULT_PARA_STYLE };
    const withPage = { ...doc, fields, blocks: [at, ...doc.blocks], bookmarks: { there: { start: { blockId: "a", offset: 0 }, end: { blockId: "a", offset: 1 } } } };
    const text = await (await exportText(withPage, "txt", "t", new Map([["a", "iv"]]))).text();
    expect(text.split("\n")[0]!.replace("\r", "")).toContain("iv");
    expect(text).toContain("River Council");
  });
});
