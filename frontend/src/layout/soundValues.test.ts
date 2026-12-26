// A file or somebody else's change may hold any number. None may hang or stop the layout or
// the files that are made from it.
import "./test-canvas-setup";

import { describe, expect, it } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import { applyOp, resolveSections, type Document, type LineNumbering, type PageNumFmt, type SectionGeometry, type SectionPatch, type Watermark } from "@cw/shared";
import { DocumentBuilder } from "../builder";
import { sectionGeometryAt } from "../editor/sectionOps";
import { renderPdf } from "../export/pdf/renderPdf";
import { writeDocx } from "../export/docx/writeDocx";
import { CONTENT_TYPES_XML, documentXml, makeDocx } from "../import/docx/fixture";
import { runImport } from "../import/docx/pipeline";
import { createLayoutEngine } from "./engine";
import { PLAIN_WATERMARK } from "./watermark";

const words = (n: number): string => Array.from({ length: n }, (_, i) => `word${i % 10}`).join(" ");
/** Three sections, of which the second has these properties. */
const between = (props: SectionPatch): Document => {
  const d = DocumentBuilder.create().paragraph("Before").paragraph(words(400)).paragraph("After").build();
  const breaks: (SectionPatch | undefined)[] = [{}, props];
  return { ...d, blocks: d.blocks.map((b, i) => (b.kind === "paragraph" && breaks[i] ? { ...b, style: { ...b.style, sectionBreak: { type: "continuous", props: breaks[i] } } } : b)) };
};
const documentPart = (d: Document): string => strFromU8(unzipSync(writeDocx(d, {}).bytes)["word/document.xml"]!);

const ODD = [0, -1, -1e9, 0.4, 1e11, 1e300, Infinity, NaN];
const MARGINS = { top: 96, right: 96, bottom: 96, left: 96 };

describe("a section with impossible numbers", () => {
  it.each<[string, (v: number) => SectionPatch]>([
    ["columns", (v) => ({ columns: { count: v, gapPx: 20, sep: true } })],
    ["space between columns", (v) => ({ columns: { count: 3, gapPx: v, sep: true } })],
    ["widths of columns", (v) => ({ columns: { count: 2, gapPx: 20, sep: true, cols: [{ widthPx: v, spaceAfterPx: 9 }, { widthPx: 200, spaceAfterPx: v }] } })],
    ["side margin", (v) => ({ marginPx: { ...MARGINS, left: v }, columns: { count: 2, gapPx: 20 } })],
    ["top margin", (v) => ({ marginPx: { ...MARGINS, top: v }, columns: { count: 2, gapPx: 20 } })],
    ["page height", (v) => ({ pageHeightPx: v, columns: { count: 2, gapPx: 20 } })],
    ["page width", (v) => ({ pageWidthPx: v })],
    ["footer", (v) => ({ footerDistancePx: v })],
    ["line numbers", (v) => ({ lineNumbering: { countBy: v, start: v, distancePx: v } satisfies LineNumbering })],
    ["page number", (v) => ({ pageNumberStart: v })],
  ])("is laid out and exported: %s", async (_, props) => {
    for (const v of ODD) {
      const d = between(props(v));
      expect(createLayoutEngine().layout(d).pages.length).toBeGreaterThan(0);
      expect(documentPart(d)).not.toMatch(/="[^"]*(NaN|Infinity|undefined|e\+)/);
      expect((await renderPdf(d)).bytes.length).toBeGreaterThan(0);
    }
  }, 30_000);

  it("has as many columns as Word allows, all of some width", () => {
    const { columns } = resolveSections(between({ columns: { count: 1e11, gapPx: 1e9 } }))[1]!.props;
    expect(columns!.count).toBe(45);
    expect(44 * columns!.gapPx).toBeLessThan(624);
  });

  it("writes a page number in digits that would be endless in Roman ones", () => {
    const d = between({ pageNumberStart: 1e11, pageNumberFormat: "roman" });
    expect(createLayoutEngine().layout({ ...d, blocks: d.blocks.slice(1) }).pages[0]!.label).toBe("2147483647");
  });

  it("shows plain page numbers for a format that doesn't exist", () => {
    for (const pageNumberFormat of ["constructor", "zz"] as unknown as PageNumFmt[]) {
      const d = between({ pageNumberStart: 7, pageNumberFormat });
      expect(createLayoutEngine().layout({ ...d, blocks: d.blocks.slice(1) }).pages[0]!.label).toBe("7");
      expect(documentPart(d)).toContain('<w:pgNumType w:start="7"/>');
    }
  });

  it("leaves possible ones as they are", () => {
    const props: SectionPatch = {
      pageWidthPx: 1056, pageHeightPx: 816, marginPx: { top: -96, right: 40.5, bottom: 96, left: 0 }, headerDistancePx: 0, footerDistancePx: 47.3,
      columns: { count: 2, gapPx: 24, sep: true, cols: [{ widthPx: 200, spaceAfterPx: 24 }, { widthPx: 401.33, spaceAfterPx: 0 }] },
      pageNumberStart: 0, pageNumberFormat: "Alpha", lineNumbering: { countBy: 5, restart: "newSection" },
    };
    expect(resolveSections(between(props))[1]!.props).toMatchObject(props);
  });
});

describe("a small file", () => {
  const p = (inner: string): string => `<w:p>${inner}</w:p>`;
  const file = (body: string): Uint8Array => makeDocx({ "[Content_Types].xml": CONTENT_TYPES_XML, "word/document.xml": documentXml(body) });

  it("may ask for a hundred billion columns", () => {
    const { doc } = runImport(file(`${p("<w:r><w:t>Text</w:t></w:r>")}<w:sectPr><w:cols w:num="99999999999"/><w:pgNumType w:start="99999999999"/></w:sectPr>`));
    expect(createLayoutEngine().layout(doc).pages).toHaveLength(1);
  });

  it("may have a very long paragraph in columns of different widths", () => {
    const d = between({ columns: { count: 3, gapPx: 24, cols: [150, 200, 226].map((widthPx) => ({ widthPx, spaceAfterPx: 24 })) } });
    const long = d.blocks[1]!;
    if (long.kind !== "paragraph") throw new Error("not a paragraph");
    const text = words(30_000);
    const blocks = d.blocks.map((b) => (b === long ? { ...long, runs: [{ ...long.runs[0]!, text }] } : b));
    const { pages } = createLayoutEngine().layout({ ...d, blocks });
    const shown = pages.flatMap((page) => page.blocks.filter((b) => b.blockId === long.id).flatMap((b) => b.lines.flatMap((l) => l.fragments)));
    expect(shown.map((f) => f.text).join("").replace(/\s/g, "")).toBe(text.replace(/\s/g, ""));
    expect(shown.every((f, i) => i === 0 || f.startOffset - shown[i - 1]!.endOffset <= 1)).toBe(true);
  }, 30_000); // it took minutes
});

describe("an impossible watermark", () => {
  const text = (w: object): Watermark => ({ kind: "text", text: "DRAFT", ...PLAIN_WATERMARK, ...w });
  it.each<[string, (v: number) => Watermark]>([
    ["font size", (v) => text({ fontSizePx: v })],
    ["size", (v) => text({ widthPx: v, heightPx: v })],
    ["picture", (v) => ({ kind: "picture", src: "none", widthPx: v, heightPx: v })],
  ])("is drawn and exported: %s", async (_, make) => {
    for (const v of ODD) {
      const d: Document = { ...between({}), watermark: make(v) };
      const { width, height } = createLayoutEngine().layout(d).pages[0]!.watermark!;
      for (const side of [width, height]) expect(side > 0 && side < 1e6).toBe(true);
      expect(Object.values(unzipSync(writeDocx(d, {}).bytes)).map((b) => strFromU8(b)).join("")).not.toMatch(/NaN|Infinity/);
      expect((await renderPdf(d)).bytes.length).toBeGreaterThan(0);
    }
  }, 30_000);

  it("is cut when its text goes on for ever", () => {
    const d: Document = { ...between({}), watermark: text({ text: "x".repeat(1e6) }) };
    expect(createLayoutEngine().layout(d).pages[0]!.watermark!.text!.text.length).toBeLessThan(1000);
    expect(writeDocx(d, {}).bytes.length).toBeLessThan(100_000);
  });
});

describe("what an editor from before continuous sections and page number formats sends", () => {
  const without = (g: SectionGeometry): SectionGeometry => {
    const { pageNumberFormat: _, ...rest } = g;
    return rest;
  };

  it("keeps them when it changes the page setup of the last section", () => {
    const d: Document = { ...between({}) };
    d.section = { ...d.section, pageNumberFormat: "roman", breakType: "continuous", columns: { count: 2, gapPx: 24 } };
    const { doc, inverse } = applyOp(d, { type: "setSectionProps", geometry: { ...without(sectionGeometryAt(d, 2)), pageColorHex: "#ffeedd" } });
    expect(doc.section).toEqual({ ...d.section, pageColorHex: "#ffeedd" });
    expect(applyOp(doc, inverse).doc.section).toEqual(d.section);
  });
});
