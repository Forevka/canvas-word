// What the entries of a table of contents and of a list of captions point to. Word deletes those bookmarks
// when it makes the list anew, and with them whatever else referred to them: "Error! Reference source not found."
//
// With LISTS_OUT set it also writes the document there, to try it in Word: open it, press Ctrl+A and F9, choose
// to update the whole table each time, and the last line has to read as before.
import "../../layout/test-canvas-setup";

import { writeFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { resolveReferences, textOfRuns, type Document } from "@cw/shared";
import { DocumentBuilder } from "../../builder";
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

  it("are in the file to try in Word, for both lists", async () => {
    const doc = report("captions", "contents");
    expect(lastLine(doc)).toBe(REFERS);
    const bytes = await saved(doc);
    if (process.env.LISTS_OUT) writeFileSync(process.env.LISTS_OUT, bytes);
    expect(new Set(pointedTo(xmlOf(bytes))).size).toBe(4);
  });
});
