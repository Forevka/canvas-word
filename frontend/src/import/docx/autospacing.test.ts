// Import + round-trip test for issue #160: Word's "automatic" paragraph spacing
// (w:beforeAutospacing / w:afterAutospacing — the HTML-<p> behavior, common in
// web-sourced docs). When on, Word ignores the explicit w:before/@w:after and
// computes the spacing itself; the importer used to drop the attributes, so an
// autospaced paragraph collapsed to its explicit value (often 0) on import. The
// model now bakes an approximate auto value and keeps a flag so export re-emits
// the attributes.

import { strFromU8, unzipSync } from "fflate";
import { AUTO_PARA_SPACING_PX, type Document, type Paragraph } from "@cw/shared";
import { describe, expect, it } from "vitest";
import { writeDocx } from "../../export/docx/writeDocx";
import { CONTENT_TYPES_XML, documentXml, makeDocx, simpleDocx } from "./fixture";
import { runImport } from "./pipeline";

const para = (b: unknown): Paragraph => {
  expect((b as Paragraph).kind).toBe("paragraph");
  return b as Paragraph;
};
const exportedXml = (d: Document): string => strFromU8(unzipSync(writeDocx(d).bytes)["word/document.xml"]!);

// A paragraph with autospacing on and explicit before/after = 0 (what Word writes).
const AUTOSPACED = `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:beforeAutospacing="1" w:afterAutospacing="1"/></w:pPr><w:r><w:t>auto</w:t></w:r></w:p>`;

describe("paragraph auto-spacing (issue #160)", () => {
  it("bakes an auto value instead of collapsing to the explicit 0", () => {
    const d = runImport(simpleDocx(AUTOSPACED)).doc;
    const s = para(d.blocks[0]).style;
    expect(s.spaceBeforeAuto).toBe(true);
    expect(s.spaceAfterAuto).toBe(true);
    expect(s.spaceBeforePx).toBe(AUTO_PARA_SPACING_PX);
    expect(s.spaceAfterPx).toBe(AUTO_PARA_SPACING_PX);
  });

  it("leaves a normal paragraph's spacing untouched (no autospacing)", () => {
    const d = runImport(simpleDocx(`<w:p><w:pPr><w:spacing w:before="240" w:after="0"/></w:pPr><w:r><w:t>x</w:t></w:r></w:p>`)).doc;
    const s = para(d.blocks[0]).style;
    expect(s.spaceBeforeAuto).toBeUndefined();
    expect(s.spaceBeforePx).toBe(16); // 240 twips = 16px, unchanged
    expect(s.spaceAfterPx).toBe(0);
  });

  it.each(["0", "false", "off", "none"])("is off with %s", (no) => {
    const s = para(runImport(simpleDocx(AUTOSPACED.replace(/Autospacing="1"/g, `Autospacing="${no}"`))).doc.blocks[0]).style;
    expect([s.spaceBeforePx, s.spaceAfterPx]).toEqual([0, 0]);
  });

  it("re-emits the autospacing attributes on export", () => {
    const xml = exportedXml(runImport(simpleDocx(AUTOSPACED)).doc);
    expect(xml).toContain(`w:beforeAutospacing="1"`);
    expect(xml).toContain(`w:afterAutospacing="1"`);
  });

  it("survives import → export → import (autospacing not lost)", () => {
    const a = runImport(simpleDocx(AUTOSPACED)).doc;
    const b = runImport(writeDocx(a).bytes).doc;
    const s = para(b.blocks[0]).style;
    expect(s.spaceBeforeAuto).toBe(true);
    expect(s.spaceAfterAuto).toBe(true);
    expect(s.spaceBeforePx).toBe(AUTO_PARA_SPACING_PX);
  });

  it("counts for nothing with w:doNotUseHTMLParagraphAutoSpacing, which is kept", () => {
    const spacing = `<w:p><w:pPr><w:spacing w:before="120" w:after="240" w:beforeAutospacing="1" w:afterAutospacing="1"/></w:pPr><w:r><w:t>auto</w:t></w:r></w:p>`;
    const file = (settings: string): Uint8Array =>
      makeDocx({
        "[Content_Types].xml": CONTENT_TYPES_XML,
        "word/document.xml": documentXml(spacing),
        "word/settings.xml": `<?xml version="1.0"?><w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:compat>${settings}</w:compat></w:settings>`,
      });
    const first = runImport(file("<w:doNotUseHTMLParagraphAutoSpacing/>")).doc;
    for (const d of [first, runImport(writeDocx(first).bytes).doc]) {
      expect(d.sumParagraphSpacing).toBe(true);
      const s = para(d.blocks[0]).style;
      expect([s.spaceBeforePx, s.spaceAfterPx, s.spaceBeforeAuto, s.spaceAfterAuto]).toEqual([8, 16, true, true]);
    }
    const off = runImport(file(`<w:doNotUseHTMLParagraphAutoSpacing w:val="0"/>`)).doc;
    expect(off.sumParagraphSpacing).toBeUndefined();
    expect(para(off.blocks[0]).style.spaceBeforePx).toBe(AUTO_PARA_SPACING_PX);
    expect(strFromU8(unzipSync(writeDocx(off).bytes)["word/settings.xml"]!)).not.toContain("AutoSpacing");
  });
});
