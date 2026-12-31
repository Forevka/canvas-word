// What the entries of a table of contents and of a list of captions point to. Word deletes those bookmarks
// when it makes the list anew, and with them whatever else referred to them: "Error! Reference source not found."
//
// With LISTS_OUT set it also writes the document there, to try it in Word: open it, press Ctrl+A and F9, choose
// to update the whole table each time, and the last line has to read as before.
import "../../layout/test-canvas-setup";

import { writeFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { resolveReferences, textOfRuns, type Document, type Paragraph } from "@cw/shared";
import { DocumentBuilder } from "../../builder";
import { simpleDocx } from "../../import/docx/fixture";
import { runImport } from "../../import/docx/pipeline";
import { runExport } from "../pipeline";

const saved = async (doc: Document): Promise<Uint8Array> => (await runExport(doc, "docx")).bytes;
const xmlOf = (bytes: Uint8Array): string => strFromU8(unzipSync(bytes)["word/document.xml"]!);
const all = (xml: string, what: RegExp): string[] => [...xml.matchAll(what)].map((m) => m[1]!);
const names = (xml: string): string[] => all(xml, /<w:bookmarkStart [^>]*w:name="([^"]*)"/g);
const lastLine = (doc: Document): string => textOfRuns((resolveReferences(doc).doc.blocks.at(-1) as { runs: Parameters<typeof textOfRuns>[0] }).runs);

const REFERS = "See chapter Bridges, Figure 1 and Figure 2.";
const parts = {
  captions: (b: DocumentBuilder) => b.paragraph("Figures").listOfCaptions("Figure"),
  contents: (b: DocumentBuilder) => b.paragraph("Contents").tableOfContents(),
};
function report(...lists: (keyof typeof parts)[]): Document {
  const b = DocumentBuilder.create({ idSeed: "lists" });
  for (const list of lists) parts[list](b);
  return b.bookmarkRange("chapter", (s) => s.paragraph("Bridges").withStyle("Heading1"))
    .paragraph("Text").caption("Figure", "A bridge", { bookmark: "bridge" })
    .paragraph("Towers").withStyle("Heading1")
    .paragraph("Text").caption("Figure", "A tower", { bookmark: "tower" })
    .paragraph("See chapter ").crossReference("chapter").text(", ").crossReference("bridge").text(" and ").crossReference("tower").text(".").build();
}

/** All that entries point to: their page numbers and their links. */
const pointedTo = (xml: string): string[] => [...all(xml, / PAGEREF (\S+) /g), ...all(xml, /<w:hyperlink w:anchor="([^"]*)"/g)];

describe("the bookmarks that entries point to", () => {
  for (const [list, entries] of [["captions", 2], ["contents", 2]] as const) {
    it(`are of their own in a list of ${list}, also where the target has one that somebody named`, async () => {
      const doc = report(list);
      const xml = xmlOf(await saved(doc));
      expect(pointedTo(xml)).toHaveLength(2 * entries);
      for (const name of pointedTo(xml)) expect(name).toMatch(/^_Toc\d+$/);
      expect(new Set(pointedTo(xml)).size).toBe(entries);
      expect(names(xml).filter((n) => !n.startsWith("_"))).toEqual(["chapter", "bridge", "tower"]);
      expect(all(xml, / REF (\S+) /g)).toEqual(["chapter", "bridge", "tower"]);
      // What Word does when it makes the list anew.
      const gone = new Set(pointedTo(xml));
      expect(names(xml).filter((n) => !gone.has(n))).toEqual(["chapter", "bridge", "tower"]);
    });

    it(`stay the same when a document with a list of ${list} is saved again`, async () => {
      const doc = report(list);
      const once = await saved(doc);
      expect(names(xmlOf(await saved(doc)))).toEqual(names(xmlOf(once)));
      const twice = await saved(runImport(once).doc);
      expect(names(xmlOf(twice))).toEqual(names(xmlOf(once)));
      expect(new Set(pointedTo(xmlOf(twice)))).toEqual(new Set(pointedTo(xmlOf(once))));
      expect(lastLine(runImport(twice).doc)).toBe(REFERS);
    });

    it(`are put right in a file with a list of ${list} that was saved before`, async () => {
      // As it was written then: the entries point to the named one, and there is no other.
      let xml = xmlOf(await saved(report(list)));
      const marks = [...xml.matchAll(/<w:bookmarkStart w:id="(\d+)" w:name="(_Toc\d+)"\/><w:bookmarkEnd w:id="\1"\/>/g)];
      const old = list === "captions" ? ["bridge", "tower"] : ["chapter"];
      old.forEach((name, i) => {
        xml = xml.replace(marks[i]![0], "").replaceAll(marks[i]![2]!, name);
      });
      const files = unzipSync(await saved(report(list)));
      const doc = runImport(zipSync({ ...files, "word/document.xml": strToU8(xml) })).doc;
      expect(pointedTo(xml).filter((n) => old.includes(n))).toHaveLength(2 * old.length);

      const again = xmlOf(await saved(doc));
      expect(pointedTo(again).length).toBeGreaterThanOrEqual(2 * entries);
      for (const name of pointedTo(again)) expect(name).toMatch(/^_Toc\d+$/);
      expect(names(again).filter((n) => !n.startsWith("_"))).toEqual(["chapter", "bridge", "tower"]);
      expect(lastLine(runImport(await saved(doc)).doc)).toBe(REFERS);
    });
  }

  it("are Word's where it made some, but not one that only looks like them", async () => {
    const doc = report("captions");
    const [bridge, tower] = ["bridge", "tower"].map((name) => doc.bookmarks![name]!);
    doc.bookmarks = { ...doc.bookmarks, _TocNotes: bridge!, _Toc123: tower!, _Toc456: tower!, _toc900000000: doc.bookmarks!.chapter! };
    const xml = xmlOf(await saved(doc));
    expect(all(xml, / PAGEREF (\S+) /g)).toEqual(["_Toc900000001", "_Toc123"]);
    expect(names(xml)).toHaveLength(Object.keys(doc.bookmarks).length + 1);
  });

  // Entries as Word and others write them, that are read as text with a link because they don't end in a page number of their own.
  const field = (instr: string, result: string): string =>
    `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${result}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
  const text = (t: string): string => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
  const link = (to: string, content: string): string => `<w:hyperlink w:anchor="${to}" w:history="1">${content}</w:hyperlink>`;
  const heading = `<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:bookmarkStart w:id="1" w:name="one"/>${text("One")}<w:bookmarkEnd w:id="1"/></w:p>`;
  const refers = `<w:p>${text("See ")}${field("REF one \\h", text("One"))}</w:p>`;
  const tab = "<w:r><w:tab/></w:r>";
  for (const [what, instr, entry, pointers] of [
    ["have no page number", 'TOC \\o "1-3" \\n \\h', link("one", text("One")), 1],
    ["have a space before it", 'TOC \\o "1-3" \\p " " \\h', link("one", text("One ") + field("PAGEREF one \\h", text("1"))), 2],
    ["have the chapter before it", 'TOC \\o "1-3" \\s Chapter \\h', link("one", text("One") + tab + text("1-") + field("PAGEREF one \\h", text("1"))), 1],
    ["are of a second list", 'TOC \\c "Figure" \\n \\h', link("one", text("One")), 1],
    ["are links though the list has none", 'TOC \\o "1-3"', link("one", text("One") + tab + field("PAGEREF one \\h", text("1"))), 2],
  ] as const) {
    it(`are of their own also where entries ${what}`, async () => {
      const file = simpleDocx(`<w:p>${field(instr, entry)}</w:p>${heading}${refers}`);
      const bytes = await saved(runImport(file).doc);
      const xml = xmlOf(bytes);
      expect(xml).toMatch(/> TOC /);
      expect(pointedTo(xml).length).toBeGreaterThanOrEqual(pointers);
      expect(new Set(pointedTo(xml))).toEqual(new Set(["_Toc900000000"]));
      expect(names(xml).sort()).toEqual(["_Toc900000000", "one"]);
      expect(all(xml, / REF (\S+) /g)).toEqual(["one"]);
      expect(names(xmlOf(await saved(runImport(bytes).doc))).sort()).toEqual(["_Toc900000000", "one"]);
    });
  }

  const second = heading.replace('w:id="1" w:name="one"', 'w:id="2" w:name="two"').replace('w:id="1"/', 'w:id="2"/');
  for (const switches of ["", " \\h"]) {
    it(`${switches ? "are all of an entry's link" : "lead a second link in an entry to where it led"}, in "TOC${switches}"`, async () => {
      const entry = link("one", text("One")) + text(" see ") + link("two", text("Two")) + tab + field("PAGEREF one \\h", text("1"));
      const bytes = await saved(runImport(simpleDocx(`<w:p>${field(`TOC \\o "1-3"${switches}`, entry)}</w:p>${heading}${second}`)).doc);
      const xml = xmlOf(bytes);
      const [one, two] = ["one", "two"].map((name) => names(xml)[names(xml).indexOf(name) + 1]); // each beside the named one
      const links = all(xml, /<w:hyperlink w:anchor="([^"]*)"/g);
      expect(links).toEqual(switches ? [one] : [one, two]);
      expect(xml).not.toMatch(/<w:hyperlink [^>]*>(?:(?!<\/w:hyperlink>).)*<w:hyperlink /); // none in another
      expect(all(xml, / PAGEREF (\S+) /g)).toEqual([one]);
      expect(all(xmlOf(await saved(runImport(bytes).doc)), /<w:hyperlink w:anchor="([^"]*)"/g)).toEqual(links);
    });
  }

  it("leave a link to a header alone", async () => {
    const entry = link("one", text("One")) + text(" see ") + link("band", text("above")) + tab + field("PAGEREF one \\h", text("1"));
    const { doc } = runImport(simpleDocx(`<w:p>${field('TOC \\o "1-3"', entry)}</w:p>${heading}`));
    const header = { ...(doc.blocks.at(-1) as Paragraph), id: "head" };
    doc.section = { ...doc.section, header: [header] };
    doc.bookmarks = { ...doc.bookmarks, band: { start: { blockId: "head", offset: 0 }, end: { blockId: "head", offset: 3 } } };
    // It was gone when the file was read, but its link stayed.
    expect(all(xmlOf(await saved(doc)), /<w:hyperlink w:anchor="([^"]*)"/g)).toEqual(["_Toc900000000", "band"]);
  });

  it("are there also when the entry is in a table behind its target", async () => {
    const { doc } = runImport(simpleDocx(`${heading}<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr><w:p>${text("One")}</w:p></w:tc></w:tr></w:tbl>`));
    const table = doc.blocks.find((b) => b.kind === "table")!;
    const cell = table.rows[0]!.cells[0]!.blocks[0] as Paragraph;
    cell.style.tocEntry = { targetId: doc.blocks[0]!.id, level: 1 };
    const xml = xmlOf(await saved(doc));
    expect(pointedTo(xml).length).toBeGreaterThan(0);
    for (const name of pointedTo(xml)) expect(names(xml)).toContain(name);
  });

  it("don't take the place of another field", async () => {
    const entry = link("one", text("One") + tab + text("1-") + field("PAGEREF one \\h", text("1")));
    const { doc } = runImport(simpleDocx(`<w:p>${field('TOC \\o "1-3" \\s Chapter \\h', entry)}</w:p>${heading}<w:p>${field('DATE \\@ "yyyy"', text("2026"))}</w:p>`));
    const [pageref, date] = ["PAGEREF", "DATE"].map((name) => Object.values(doc.fields!).find((f) => f.name === name)!);
    const id = `${pageref!.id}:listed1`;
    doc.fields = { [pageref!.id]: pageref!, [id]: { ...date!, id } };
    for (const b of doc.blocks) if (b.kind === "paragraph") for (const r of b.runs) if (r.style.fieldId === date!.id) r.style.fieldId = id;
    const xml = xmlOf(await saved(doc));
    expect(xml).toContain('DATE \\@ "yyyy"');
    expect(all(xml, / PAGEREF (\S+) /g)).toEqual(["_Toc900000000"]);
  });

  it("can be in a text box, where the captions of floating pictures are", async () => {
    for (const [name, points, inTable] of [["_Toc5", "_Toc5", false], ["boat", "_Toc900000000", false], ["_Toc5", "_Toc5", true], ["boat", "_Toc900000000", true]] as const) {
      const caption = `<w:p><w:bookmarkStart w:id="1" w:name="${name}"/>${text("Figure ")}${field("SEQ Figure \\* ARABIC", text("1"))}${text(" Boat")}<w:bookmarkEnd w:id="1"/></w:p>`;
      const alone = `<w:p><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="1905000" cy="952500"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="1" name="Box"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="952500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>${caption}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>`;
      const box = inTable ? `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>${alone}</w:tc></w:tr></w:tbl>` : alone;
      const entry = link(name, text("Figure 1 Boat") + tab + field(`PAGEREF ${name} \\h`, text("7")));
      const { doc } = runImport(simpleDocx(`<w:p>${field('TOC \\h \\z \\c "Figure"', entry)}</w:p>${box}`));
      const xml = xmlOf(await saved(doc));
      expect(pointedTo(xml)).toEqual([points, points]);
      expect(names(xml)).toContain(points);
      expect(names(xml)).toContain(name);
      expect(xml).toMatch(/PAGEREF (?:(?!fldCharType="end").)*<w:t>7<\/w:t>/); // the page that Word had there
      // Here the box is on the first page, and without what the file said that is what is written.
      for (const b of doc.blocks) if (b.kind === "paragraph") delete b.style.carried;
      expect(xmlOf(await saved(doc))).toMatch(/PAGEREF (?:(?!fldCharType="end").)*<w:t>1<\/w:t>/);
    }
  });

  it("are in the file to try in Word, for both lists", async () => {
    const doc = report("captions", "contents");
    expect(lastLine(doc)).toBe(REFERS);
    const bytes = await saved(doc);
    if (process.env.LISTS_OUT) writeFileSync(process.env.LISTS_OUT, bytes);
    expect(new Set(pointedTo(xmlOf(bytes))).size).toBe(4);
  });
});
