// Endnote import (endnotes.xml + w:endnoteReference). Mirror of the footnote
// import tests, but the bodies land in Document.endnotes (document-end placement).

import { describe, expect, it } from "vitest";
import type { Paragraph } from "@cw/shared";
import { writeDocx } from "../../export/docx/writeDocx";
import { runImport } from "./pipeline";
import { CONTENT_TYPES_XML, documentXml, makeDocx, REL_TYPES, relsXml } from "./fixture";

const para = (b: unknown): Paragraph => {
  expect((b as Paragraph).kind).toBe("paragraph");
  return b as Paragraph;
};

describe("endnotes", () => {
  function docxWithEndnotes(body: string, notes: string): Uint8Array {
    return makeDocx({
      "[Content_Types].xml": CONTENT_TYPES_XML,
      "word/document.xml": documentXml(body),
      "word/_rels/document.xml.rels": relsXml([
        { id: "rE", type: REL_TYPES.endnotes, target: "endnotes.xml" },
      ]),
      "word/endnotes.xml": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:endnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:endnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:endnote>
  ${notes}
</w:endnotes>`,
    });
  }

  const ref = (id: string) =>
    `<w:r><w:rPr><w:rStyle w:val="EndnoteReference"/></w:rPr><w:endnoteReference w:id="${id}"/></w:r>`;
  const note = (id: string, text: string) =>
    `<w:endnote w:id="${id}"><w:p><w:r><w:endnoteRef/></w:r><w:r><w:t xml:space="preserve"> ${text}</w:t></w:r></w:p></w:endnote>`;

  it("maps an endnote reference and its body", () => {
    const r = runImport(
      docxWithEndnotes(`<w:p><w:r><w:t>see</w:t></w:r>${ref("2")}</w:p>`, note("2", "the note text")),
    );
    const markerRun = para(r.doc.blocks[0]).runs.find((x) => x.style.endnoteRef);
    expect(markerRun).toBeDefined();
    expect(markerRun!.text).toBe("1"); // first reference → number 1
    expect(markerRun!.style.verticalAlign).toBe("super");
    expect(markerRun!.style.endnoteRef).toBe("en2");
    // Body stored under the same key; the w:endnoteRef placeholder is dropped.
    expect(r.doc.endnotes?.en2).toBeDefined();
    expect(r.doc.endnotes!.en2!.map((p) => p.runs.map((x) => x.text).join("")).join("")).toContain(
      "the note text",
    );
  });

  it("numbers multiple endnotes sequentially in document order", () => {
    const r = runImport(
      docxWithEndnotes(
        `<w:p><w:r><w:t>a</w:t></w:r>${ref("2")}<w:r><w:t>b</w:t></w:r>${ref("3")}</w:p>`,
        note("2", "first") + note("3", "second"),
      ),
    );
    const markers = para(r.doc.blocks[0]).runs.filter((x) => x.style.endnoteRef);
    expect(markers.map((m) => m.text)).toEqual(["1", "2"]);
    expect(markers.map((m) => m.style.endnoteRef)).toEqual(["en2", "en3"]);
    expect(Object.keys(r.doc.endnotes!)).toEqual(["en2", "en3"]);
  });

  it("keeps two marks side by side apart, with both notes", () => {
    const read = (doc: ReturnType<typeof runImport>["doc"]): (string | undefined)[][] => para(doc.blocks[0]).runs.map((x) => [x.text, x.style.endnoteRef && doc.endnotes?.[x.style.endnoteRef]?.[0]?.runs.map((r) => r.text).join("").trim()]);
    const { doc } = runImport(docxWithEndnotes(`<w:p><w:r><w:t>a</w:t></w:r>${ref("2")}${ref("3")}</w:p>`, note("2", "first") + note("3", "second")));
    expect(read(doc)).toEqual([["a", undefined], ["1", "first"], ["2", "second"]]);
    expect(read(runImport(writeDocx(doc).bytes).doc)).toEqual(read(doc));
  });

  it("raises the number unless the file says otherwise, and keeps that", () => {
    const mark = (rPr: string): string => `<w:r><w:rPr>${rPr}</w:rPr><w:endnoteReference w:id="2"/></w:r>`;
    const styles = `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="character" w:styleId="Plain"><w:name w:val="Plain"/></w:style><w:style w:type="character" w:styleId="High"><w:name w:val="High"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style></w:styles>`;
    const at = (rPr: string): (string | undefined)[] => {
      const { doc } = runImport(makeDocx({
        "[Content_Types].xml": CONTENT_TYPES_XML,
        "word/document.xml": documentXml(`<w:p><w:r><w:t>see</w:t></w:r>${mark(rPr)}</w:p>`),
        "word/_rels/document.xml.rels": relsXml([{ id: "rE", type: REL_TYPES.endnotes, target: "endnotes.xml" }, { id: "rS", type: REL_TYPES.styles, target: "styles.xml" }]),
        "word/endnotes.xml": `<w:endnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${note("2", "it")}</w:endnotes>`,
        "word/styles.xml": styles,
      }));
      return [doc, runImport(writeDocx(doc).bytes).doc].map((d) => para(d.blocks[0]).runs.find((x) => x.style.endnoteRef)!.style.verticalAlign);
    };
    expect(at("")).toEqual(["super", "super"]);
    expect(at('<w:rStyle w:val="High"/>')).toEqual(["super", "super"]);
    expect(at('<w:rStyle w:val="Plain"/>')).toEqual([undefined, undefined]);
    expect(at('<w:rStyle w:val="High"/><w:vertAlign w:val="baseline"/>')).toEqual([undefined, undefined]);
  });

  it("ignores separator/continuation pseudo-notes", () => {
    const r = runImport(docxWithEndnotes(`<w:p><w:r><w:t>x</w:t></w:r>${ref("2")}</w:p>`, note("2", "real")));
    // Only the real note is in the registry (separator id -1 excluded).
    expect(Object.keys(r.doc.endnotes!)).toEqual(["en2"]);
  });
});
