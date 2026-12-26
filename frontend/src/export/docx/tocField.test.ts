// Editor-authored TOCs (tocEntry paragraphs) export as a LIVE Word TOC field with
// per-entry PAGEREF fields and synthesized heading bookmarks — not frozen text.
import { strFromU8, unzipSync } from "fflate";
import { beforeAll, describe, expect, it } from "vitest";
import type { CharStyle, Document, Paragraph, ParaStyle, SectionProps } from "@cw/shared";
import { runImport } from "../../import/docx/pipeline";
import { installMeasureHost } from "../shared/measureHost";
import { runExport } from "../pipeline";

const SECTION: SectionProps = {
  pageWidthPx: 816,
  pageHeightPx: 1056,
  marginPx: { top: 96, right: 96, bottom: 96, left: 96 },
};
const CHAR: CharStyle = {
  fontFamily: "Georgia",
  fontSizePx: 16,
  bold: false,
  italic: false,
  underline: false,
  strikethrough: false,
  color: "#000",
};
const PARA: ParaStyle = {
  align: "left",
  lineHeight: 1.2,
  spaceBeforePx: 0,
  spaceAfterPx: 0,
  indentFirstLinePx: 0,
  indentLeftPx: 0,
};
const para = (id: string, text: string, style: Partial<ParaStyle> = {}): Paragraph => ({
  kind: "paragraph",
  id,
  revision: 0,
  runs: [{ text, style: CHAR }],
  style: { ...PARA, ...style },
});

describe("live TOC field export", () => {
  beforeAll(async () => {
    await installMeasureHost();
  });

  // In Word the marks count for the height of the line: in Normal's size they made lines of
  // smaller text too tall, and a table of contents longer than on our pages.
  it("gives the marks and the instructions the format of the text they stand in", async () => {
    const small = (p: Paragraph): Paragraph => ({ ...p, runs: p.runs.map((r) => ({ ...r, style: { ...r.style, fontSizePx: 12 } })) });
    const page = para("p1", "");
    const doc: Document = {
      section: SECTION,
      fields: { d: { id: "d", kind: "builtin", name: "DATE", instruction: ' DATE \\@ "yyyy" ', spec: { type: "DATE", format: "yyyy" } } },
      blocks: [
        small(para("t1", "Intro", { tocEntry: { targetId: "h1", level: 1 } })),
        para("h1", "Intro", { namedStyle: "heading1" }),
        small({ ...page, runs: [{ text: "Printed in ", style: CHAR }, { text: "2026", style: { ...CHAR, fieldId: "d" } }] }),
      ],
    };
    const xml = strFromU8(unzipSync((await runExport(doc, "docx")).bytes)["word/document.xml"]!);
    const marks = xml.match(/<w:r>(?:(?!<\/w:r>).)*<w:(?:fldChar|instrText)\b/g)!;
    expect(marks).toHaveLength(12);
    for (const mark of marks) expect(mark).toContain('<w:sz w:val="18"/>');
  });

  it("does so for a page number in a footer, which has no text of its own to take it from", async () => {
    const small = { ...CHAR, fontSizePx: 12 };
    const footer = [{ ...para("f", ""), runs: [{ text: "Page {page} of {pages}", style: small }] }];
    const files = unzipSync((await runExport({ section: { ...SECTION, footer }, blocks: [para("p", "Text")] }, "docx")).bytes);
    const xml = strFromU8(files[Object.keys(files).find((f) => /^word\/footer\d*\.xml$/.test(f))!]!);
    expect(xml.match(/<w:r>/g)).toHaveLength(10);
    expect(xml.match(/<w:r><w:rPr>(?:(?!<\/w:rPr>).)*<w:sz w:val="18"\/>/g)).toHaveLength(10);
  });

  it("wraps tocEntry paragraphs in a TOC field with PAGEREF + synthesized bookmark", async () => {
    const doc: Document = {
      section: SECTION,
      blocks: [
        para("t1", "Intro", { tocEntry: { targetId: "h1", level: 1 } }),
        para("h1", "Intro", { namedStyle: "heading1" }),
      ],
    };
    const { bytes } = await runExport(doc, "docx");
    const xml = strFromU8(unzipSync(bytes)["word/document.xml"]!);

    // A live TOC complex field (not w:fldSimple, not plain text).
    expect(xml).toContain('w:fldCharType="begin"');
    expect(xml).toMatch(/<w:instrText[^>]*>\s*TOC\b/);
    // Each entry's number is a live PAGEREF pointing at a (synthesized) heading bookmark.
    expect(xml).toMatch(/PAGEREF\s+_Toc9\d+/);
    expect(xml).toMatch(/<w:bookmarkStart[^>]*w:name="_Toc9\d+"/);
    // The cached page number (heading lands on page 1) is present.
    expect(xml).toContain("<w:t>1</w:t>");

    // Re-imports cleanly: the entry resolves to its heading bookmark.
    const b = runImport(bytes).doc;
    const entry = b.blocks.find((bl) => bl.kind === "paragraph" && bl.runs.some((r) => r.style.link?.startsWith("#_Toc"))) as Paragraph | undefined;
    expect(entry).toBeDefined();
  });

  it("gives an instruction the look of its result, which Word goes by when it updates the field", async () => {
    const look = { ...CHAR, fontSizePx: 14 };
    const entry = para("t1", "Intro", { tocEntry: { targetId: "h1", level: 1 } });
    const date = para("d1", "");
    const { bytes } = await runExport({
      section: SECTION,
      fields: { f1: { id: "f1", kind: "builtin", name: "DATE", instruction: ' DATE \\@ "yyyy" ', spec: { type: "DATE", format: "yyyy" } } },
      blocks: [
        { ...entry, runs: [{ text: "Intro", style: look }] },
        { ...date, runs: [{ text: "2026", style: { ...look, fieldId: "f1" } }] },
        para("h1", "Intro", { namedStyle: "heading1" }),
      ],
    }, "docx");
    const xml = strFromU8(unzipSync(bytes)["word/document.xml"]!);
    for (const name of ["PAGEREF", "DATE"]) {
      expect(xml.match(new RegExp(`<w:r>(?:(?!</w:r>).)*<w:instrText[^>]*> ${name}`))?.[0]).toContain('<w:sz w:val="21"/>');
    }
  });
});
