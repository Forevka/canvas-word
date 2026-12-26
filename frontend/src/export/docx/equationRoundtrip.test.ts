// A display equation must survive .docx: model → OMML (export) → model (import).
// Proves the m: namespace, m:oMathPara emit, and the OMML→MathML import all line up.

import { beforeAll, describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import type { CharStyle, Document, EquationBlock, FieldDef, Paragraph, Run } from "@cw/shared";
import { runExport } from "../pipeline";
import { runImport } from "../../import/docx/pipeline";
import { installMeasureHost } from "../shared/measureHost";
import { parseMathml } from "../../mathml/parse";

beforeAll(async () => {
  await installMeasureHost();
});

const FRAC = "<math><mfrac><mrow><mi>a</mi><mo>+</mo><mn>1</mn></mrow><mn>2</mn></mfrac></math>";

const CHAR: CharStyle = {
  fontFamily: "Georgia, serif",
  fontSizePx: 16,
  bold: false,
  italic: false,
  underline: false,
  strikethrough: false,
  color: "#000000",
};
const paraOf = (runs: Run[]): Paragraph => ({
  kind: "paragraph",
  id: "p1",
  revision: 0,
  runs,
  style: { align: "left", lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 },
});

describe("equation docx round-trip", () => {
  it("preserves a display equation through export then import", async () => {
    const doc: Document = {
      section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
      blocks: [
        { kind: "equation", id: "e1", revision: 0, align: "center", equation: { ...parseMathml(FRAC), display: true } } satisfies EquationBlock,
      ],
    };
    const { bytes } = await runExport(doc, "docx");
    const xml = new TextDecoder().decode(bytes);
    void xml; // (bytes are a zip; the assertion below re-imports instead of grepping)

    const { doc: back } = runImport(bytes);
    const eq = back.blocks.find((b): b is EquationBlock => b.kind === "equation");
    expect(eq).toBeTruthy();
    const root = eq!.equation.root;
    // Top level should be the fraction (collapsed from the single m:oMath child).
    const frac = root.children.find((n) => n.type === "frac");
    expect(frac).toBeTruthy();
    if (frac && frac.type === "frac") {
      // numerator carries a + b structure, denominator is 2
      expect(JSON.stringify(frac.num)).toContain("\"+\"");
      expect(JSON.stringify(frac.den)).toContain("\"2\"");
    }
  });

  it("wraps the display equation in a w:p (m:oMathPara is not a valid child of w:body) — issue #193", async () => {
    const doc: Document = {
      section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
      blocks: [{ kind: "equation", id: "e1", revision: 0, align: "center", equation: { ...parseMathml(FRAC), display: true } } satisfies EquationBlock],
    };
    const { bytes } = await runExport(doc, "docx");
    const xml = strFromU8(unzipSync(bytes)["word/document.xml"]!);
    expect(xml).toMatch(/<w:p><w:pPr><w:spacing [^>]*\/><\/w:pPr><m:oMathPara/);
    // The bug: a bare m:oMathPara sitting directly under w:body.
    expect(xml).not.toContain("<w:body><m:oMathPara");
    expect(xml).not.toMatch(/<\/w:p><m:oMathPara/);
  });

  it("preserves a right-aligned display equation through export then import", async () => {
    const doc: Document = {
      section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
      blocks: [
        { kind: "equation", id: "e1", revision: 0, align: "right", equation: { ...parseMathml(FRAC), display: true } } satisfies EquationBlock,
      ],
    };
    const { bytes } = await runExport(doc, "docx");
    const { doc: back } = runImport(bytes);
    const eq = back.blocks.find((b): b is EquationBlock => b.kind === "equation");
    expect(eq?.align).toBe("right");
  });

  it("preserves a drag-resized equation's scale through export then import", async () => {
    const doc: Document = {
      section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
      blocks: [
        { kind: "equation", id: "e1", revision: 0, align: "center", equation: { ...parseMathml(FRAC), display: true }, scale: 1.5 } satisfies EquationBlock,
      ],
    };
    const { bytes } = await runExport(doc, "docx");
    // Word goes by the size of each letter, and of the fraction for its bar and distances. That
    // of the paragraph's mark, where it was once, says nothing.
    const xml = strFromU8(unzipSync(bytes)["word/document.xml"]!);
    const look = '<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/><w:sz w:val="50"/><w:szCs w:val="50"/></w:rPr>';
    expect(xml.match(/<m:r>.*?<\/m:r>/g)!.every((r) => r.includes(look))).toBe(true);
    expect(xml).toContain(`<m:f><m:fPr><m:ctrlPr>${look}</m:ctrlPr></m:fPr>`);
    expect(xml).toMatch(/<w:pPr><w:spacing [^>]*\/><\/w:pPr><m:oMathPara/);

    const { doc: back } = runImport(bytes);
    const eq = back.blocks.find((b): b is EquationBlock => b.kind === "equation");
    expect(eq?.scale).toBeCloseTo(1.5, 1); // half-point rounding tolerates ~1%
  });

  it("writes the size of an unscaled equation too: without one, Word takes that of the text", async () => {
    const doc: Document = {
      section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
      blocks: [{ kind: "equation", id: "e1", revision: 0, align: "center", equation: { ...parseMathml(FRAC), display: true } } satisfies EquationBlock],
    };
    const { bytes } = await runExport(doc, "docx");
    const xml = strFromU8(unzipSync(bytes)["word/document.xml"]!);
    // The spacing is written, or Word would take that of the default style.
    expect(xml).toContain('<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><m:oMathPara');
    expect(xml).toContain('<w:sz w:val="33"/>'); // 22 px
    const { doc: back } = runImport(bytes);
    const eq = back.blocks.find((b): b is EquationBlock => b.kind === "equation");
    expect(eq?.scale).toBeUndefined();
  });

  it("reads the size where Word looks for it", async () => {
    const file = async (scale?: number) => (await runExport({
      section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
      stylesheet: { defaultStyleId: "Normal", styles: [{ id: "Normal", name: "Normal", char: { fontFamily: "Calibri", fontSizePx: 16 }, para: {} }] },
      blocks: [{ kind: "equation", id: "e1", revision: 0, align: "center", equation: { ...parseMathml(FRAC), display: true }, ...(scale ? { scale } : {}) } satisfies EquationBlock],
    }, "docx")).bytes;
    const px = (bytes: Uint8Array, change: (xml: string) => string): number => {
      const parts = unzipSync(bytes);
      parts["word/document.xml"] = strToU8(change(strFromU8(parts["word/document.xml"]!)));
      return 22 * (runImport(zipSync(parts)).doc.blocks.find((b): b is EquationBlock => b.kind === "equation")!.scale ?? 1);
    };
    const bytes = await file(1.5);
    const mark = (xml: string): string => xml.replace("</w:pPr><m:oMathPara", '<w:rPr><w:sz w:val="40"/></w:rPr></w:pPr><m:oMathPara');
    const plain = (xml: string): string => xml.replace(/<m:oMathPara>.*<\/m:oMathPara>/, (m) => m.replace(/<w:rPr>.*?<\/w:rPr>/g, ""));
    const noSize = (xml: string): string => xml.replace(/<m:oMathPara>.*<\/m:oMathPara>/, (m) => m.replace(/<w:sz(Cs)? [^>]*>/g, ""));
    expect(px(bytes, mark)).toBeCloseTo(33, 0); // its own, and not that of the mark
    expect(px(bytes, noSize)).toBeCloseTo(16, 1); // that of the style
    expect(px(bytes, (x) => mark(noSize(x)))).toBeCloseTo(16, 1);
    expect(px(bytes, (x) => mark(plain(x)))).toBeCloseTo(26.67, 1); // a file of ours up to 0.13
  });

  it("keeps the size of an equation in a line", async () => {
    const run: Run = { text: "\uFFFC", style: { fontFamily: "Calibri", fontSizePx: 24, bold: false, italic: false, underline: false, strikethrough: false, color: "#000000", equation: { ...parseMathml(FRAC), display: false } } };
    const { bytes } = await runExport({
      section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
      blocks: [{ kind: "paragraph", id: "p", revision: 0, runs: [run], style: { align: "left", lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 } }],
    }, "docx");
    expect(strFromU8(unzipSync(bytes)["word/document.xml"]!)).toContain('<w:sz w:val="36"/>');
    const back = runImport(bytes).doc.blocks[0] as Paragraph;
    expect(back.runs.find((r) => r.style.equation)!.style.fontSizePx).toBe(24);
  });

  it("preserves munderover, a double-struck variant, and mspace through the full pipeline", async () => {
    const mathml =
      "<math display=\"block\">" +
      "<munderover><mi>X</mi><mrow><mi>n</mi><mo>=</mo><mn>1</mn></mrow><mi>∞</mi></munderover>" +
      "<mspace width=\"0.5em\"/>" +
      "<mi mathvariant=\"double-struck\">R</mi>" +
      "</math>";
    const doc: Document = {
      section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
      blocks: [
        { kind: "equation", id: "e1", revision: 0, align: "center", equation: parseMathml(mathml) } satisfies EquationBlock,
      ],
    };
    const { bytes } = await runExport(doc, "docx");
    const { doc: back } = runImport(bytes);
    const eq = back.blocks.find((b): b is EquationBlock => b.kind === "equation");
    expect(eq).toBeTruthy();
    const json = JSON.stringify(eq!.equation.root);
    // munderover came back as ONE limit with both under and over (not left nested).
    const limit = eq!.equation.root.children.find((n) => n.type === "limit") as
      | { type: "limit"; under?: unknown; over?: unknown }
      | undefined;
    expect(limit?.under).toBeTruthy();
    expect(limit?.over).toBeTruthy();
    // double-struck variant survived via m:scr.
    expect(json).toContain("\"double-struck\"");
    // mspace recovered as a space node.
    expect(eq!.equation.root.children.some((n) => n.type === "space")).toBe(true);
  });

  it("keeps a hyperlink on an inline equation through the docx round-trip", async () => {
    const url = "https://example.com/math";
    const doc: Document = {
      section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
      blocks: [
        paraOf([
          { text: "see ", style: CHAR },
          { text: "￼", style: { ...CHAR, equation: { ...parseMathml(FRAC), display: false }, link: url } },
        ]),
      ],
    };
    const { bytes } = await runExport(doc, "docx");
    const { doc: back } = runImport(bytes);
    const para = back.blocks.find((b): b is Paragraph => b.kind === "paragraph");
    const eqRun = para?.runs.find((r) => r.style.equation);
    expect(eqRun).toBeTruthy();
    expect(eqRun!.style.link).toBe(url);
  });

  it("preserves a display equation wrapped in a block-level content control", async () => {
    // The equation lives inside a block-level w:sdt; its sdtPath must round-trip
    // (the wrapper is reconstructed by emitBlocks, not dropped on export).
    const doc: Document = {
      section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
      sdts: { eqctl: { type: "richText", tag: "equation-control" } },
      blocks: [
        { kind: "equation", id: "e1", revision: 0, align: "center", equation: { ...parseMathml(FRAC), display: true }, sdtPath: ["eqctl"] } satisfies EquationBlock,
      ],
    };
    const { bytes } = await runExport(doc, "docx");
    const { doc: back } = runImport(bytes);
    const eq = back.blocks.find((b): b is EquationBlock => b.kind === "equation");
    expect(eq).toBeTruthy();
    expect(eq!.sdtPath?.length).toBe(1);
    expect(back.sdts![eq!.sdtPath![0]!]!.tag).toBe("equation-control");
  });

  it("preserves a display equation captured inside a custom field", async () => {
    // The equation is the result region of a custom (host-resolvable) complex
    // field; its fieldId must round-trip and the field definition must survive.
    const fieldDef: FieldDef = { id: "f1", instruction: " MYEQUATION \"sales\" ", name: "MYEQUATION", kind: "custom" };
    const doc: Document = {
      section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
      fields: { f1: fieldDef },
      blocks: [
        { kind: "equation", id: "e1", revision: 0, align: "center", equation: { ...parseMathml(FRAC), display: true }, fieldId: "f1" } satisfies EquationBlock,
      ],
    };
    const { bytes } = await runExport(doc, "docx");
    const { doc: back } = runImport(bytes);
    const eq = back.blocks.find((b): b is EquationBlock => b.kind === "equation");
    expect(eq).toBeTruthy();
    expect(eq!.fieldId).toBeTruthy();
    const def = back.fields?.[eq!.fieldId!];
    expect(def?.instruction).toBe(" MYEQUATION \"sales\" ");
  });

  it("exports an equation to PDF without crashing and emits real bytes", async () => {
    const doc: Document = {
      section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
      blocks: [
        { kind: "equation", id: "e1", revision: 0, align: "center", equation: { ...parseMathml(FRAC), display: true } } satisfies EquationBlock,
      ],
    };
    const { bytes } = await runExport(doc, "pdf");
    expect(bytes.length).toBeGreaterThan(1000);
    expect(new TextDecoder().decode(bytes.slice(0, 5))).toBe("%PDF-");
  });
});
