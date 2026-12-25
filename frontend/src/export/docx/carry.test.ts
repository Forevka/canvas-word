import { blankDocument, CARRIED_OBJECT, type CarriedObject, type CustomBlock, type Document } from "@cw/shared";
import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { CORPUS } from "../../fidelity/corpus";
import { runImport } from "../../import/docx/pipeline";
import { runExport } from "../pipeline";
import { isWellFormed } from "./carry";

const open = (name: string): ReturnType<typeof runImport> => runImport(CORPUS[Object.keys(CORPUS).find((k) => k.startsWith(name))!]!(), undefined, { collectMediaBytes: true });
const save = async (doc: Document): Promise<{ files: Record<string, Uint8Array>; text: (f: string) => string; warnings: string[] }> => {
  const res = await runExport(doc, "docx");
  const files = unzipSync(res.bytes);
  return { files, text: (f) => strFromU8(files[f] ?? new Uint8Array()), warnings: res.warnings.map((w) => w.code) };
};
const isObject = (b: Document["blocks"][number]): b is CustomBlock => b.kind === "custom" && b.customType === CARRIED_OBJECT;

describe("what the editor doesn't understand", () => {
  it("a chart is a labelled box here, and a chart again in Word, with its numbers", async () => {
    const { doc, warnings } = open("figures");
    const chart = doc.blocks.find(isObject)!;
    expect(chart.data).toMatchObject({ label: "Chart", alt: "Sales rise every year", widthPx: 576, heightPx: 336 });
    expect(warnings.map((w) => w.code)).toContain("object-kept");
    const { files, text } = await save(doc);
    expect(Object.keys(files)).toEqual(expect.arrayContaining(["word/charts/chart1.xml", "word/charts/_rels/chart1.xml.rels", "word/embeddings/Sheet1.xlsx"]));
    expect(text("[Content_Types].xml")).toContain('PartName="/word/embeddings/Sheet1.xlsx"');
    // The reference in the text leads to the part.
    const id = /<c:chart [^>]*r:id="([^"]+)"/.exec(text("word/document.xml"))![1]!;
    expect(text("word/_rels/document.xml.rels")).toMatch(new RegExp(`Id="${id}"[^>]*Target="/word/charts/chart1.xml"`));
    // And a copy of it gets parts of its own.
    const twice = await save({ ...doc, blocks: [...doc.blocks, { ...chart, id: "copy", data: structuredClone(chart.data) }] });
    expect(Object.keys(twice.files).filter((f) => /charts\/chart\w*\.xml$/.test(f))).toHaveLength(2);
  });

  it("different headers on even pages apply, and are written so that Word knows them", async () => {
    const { doc } = open("report");
    expect(JSON.stringify(doc.section.headerEven)).toContain("Even pages");
    expect((await save(doc)).text("word/settings.xml")).toContain("<w:evenAndOddHeaders/>");
  });

  it("a note shows its number", async () => {
    expect((await save(open("report").doc)).text("word/footnotes.xml")).toMatch(/<w:footnoteRef\/><\/w:r><w:r>/);
  });

  it("Arabic and Hebrew text is bold when the rest is", async () => {
    const { doc } = open("text");
    expect((await save(doc)).text("word/document.xml")).toContain('<w:b w:val="1"/><w:bCs w:val="1"/>');
  });

  it("follows a paragraph that is edited, but only where it makes sense", async () => {
    const { doc } = open("brochure");
    const framed = doc.blocks.find((b) => b.kind === "paragraph" && b.style.carried)!;
    expect(framed.kind === "paragraph" && framed.style.carried).toEqual({ "w:framePr": expect.stringContaining('w:dropCap="drop"') });
  });
});

describe("a document that somebody has tampered with", () => {
  const p = blankDocument().blocks[0]!;
  const withStyle = (carried: Record<string, string>): Document => ({ ...blankDocument(), blocks: [{ ...p, style: { ...(p as { style: object }).style, carried } }] }) as Document;

  it("gets nothing into the file that doesn't belong there", async () => {
    for (const carried of [
      { "w:framePr": '<w:framePr/></w:pPr></w:p><w:p><w:r><w:t>smuggled</w:t></w:r></w:p>' },
      { "w:framePr": '<w:r><w:t>smuggled</w:t></w:r>' },
      { "w:framePr": '<w:framePr r:id="smuggled"/>' },
      { "w:t": "<w:t>smuggled</w:t>" },
      { "w:framePr": "<w:framePr" }, { "w:framePr": 7 as never },
    ]) expect((await save(withStyle(carried))).text("word/document.xml")).not.toContain("smuggled");
  });

  it("can't choose where parts go, or bring macros", async () => {
    const part = (path: string, contentType = "application/xml") => ({ path, contentType, relType: "x", text: "<smuggled/>" });
    for (const evil of [part("word/document.xml"), part("../evil.xml"), part("word/../../evil.xml"), part("/etc/x"), part("word/vbaProject.bin", "application/vnd.ms-office.vbaProject"), part("[Content_Types].xml"), { ...part("word/a.xml"), text: "<a" }]) {
      const { files, warnings } = await save({ ...blankDocument(), parts: [evil] });
      expect(strFromU8(files["word/document.xml"]!)).toContain("<w:document");
      expect(Object.keys(files).filter((f) => /evil|etc|vba/.test(f))).toEqual([]);
      if (evil.path !== "word/document.xml") expect(warnings, evil.path).toContain("part-dropped");
    }
  });

  it("is told apart from XML that is only unusual", () => {
    for (const ok of ['<?xml version="1.0"?>\n<a:b c="1 > 0" d=\'x\'><!-- < --><e/>&amp; &#233;<![CDATA[<x>]]></a:b>\n', "\ufeff<a/>"]) expect(isWellFormed(ok), ok).toBe(true);
    for (const bad of ["", "text", "<a", "<a>", "<a></b>", "<a/><b/>", "<a>&</a>", "<a b=c/>", '<!DOCTYPE a [<!ENTITY x "y">]><a>&x;</a>', "<a/>rest"]) expect(isWellFormed(bad), bad).toBe(false);
  });

  it("loses an object whose parts are missing, not the whole file", async () => {
    const data: CarriedObject = { label: "Chart", widthPx: 10, heightPx: 10, align: "left", parts: {}, xml: '<w:drawing><wp:inline><a:graphic><a:graphicData uri="x" r:id="rId9"/></a:graphic></wp:inline></w:drawing>' };
    const { text, warnings } = await save({ ...blankDocument(), blocks: [{ kind: "custom", id: "c", revision: 0, customType: CARRIED_OBJECT, data }, p] });
    expect(warnings).toContain("object-dropped");
    expect(text("word/document.xml")).not.toContain("w:drawing");
  });
});
