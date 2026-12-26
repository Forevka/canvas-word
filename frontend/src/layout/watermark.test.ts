// Watermarks: where they are on a page, on which pages, and in the PDF.
import "./test-canvas-setup";

import { describe, expect, it } from "vitest";
import { applyOp, transformBoth, type Document, type Op, type TextWatermark } from "@cw/shared";
import { DocumentBuilder } from "../builder";
import { setWatermarkCmd } from "../editor/commands";
import { renderPdf } from "../export/pdf/renderPdf";
import { createLayoutEngine } from "./engine";
import { PLAIN_WATERMARK, watermarkSize } from "./watermark";

const DRAFT: TextWatermark = { kind: "text", text: "DRAFT", ...PLAIN_WATERMARK };
const LETTER = { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } };
const pages = (n: number): Document => {
  const b = DocumentBuilder.create();
  for (let i = 0; i < n; i++) i ? b.pageBreak().paragraph(`Page ${i + 1}`) : b.paragraph("Page 1");
  return b.build();
};
const marks = (doc: Document) => createLayoutEngine().layout(doc).pages.map((p) => p.watermark ?? null);

describe("watermarkSize", () => {
  const pt = (px: number): number => px * 0.75;
  it.each([
    ["DRAFT", 412.4, 247.45],
    ["CONFIDENTIAL", 527.85, 131.95],
  ])("is the one Word gives %s", (text, width, height) => {
    const size = watermarkSize({ ...DRAFT, text }, LETTER);
    expect(Math.abs(pt(size.width) - width) / width).toBeLessThan(0.02);
    expect(Math.abs(pt(size.height) - height) / height).toBeLessThan(0.02);
  });

  it("stays between the margins, diagonal or not", () => {
    for (const text of ["A", "DRAFT", "A rather long sentence to put behind a text"]) {
      const flat = watermarkSize({ ...DRAFT, text, diagonal: false }, LETTER);
      expect(flat.width).toBeLessThanOrEqual(624.001);
      expect(flat.height).toBeLessThanOrEqual(864.001);
      const up = watermarkSize({ ...DRAFT, text }, LETTER);
      expect((up.width + up.height) / Math.SQRT2).toBeLessThanOrEqual(624.001);
    }
  });
});

describe("watermarks on pages", () => {
  it("stand in the middle of every page and move nothing", () => {
    const doc = pages(3);
    const plain = createLayoutEngine().layout(doc);
    const marked = createLayoutEngine().layout({ ...doc, watermark: DRAFT });
    expect(marked.pages.map((p) => p.watermark)).toHaveLength(3);
    for (const p of marked.pages) expect(p.watermark).toMatchObject({ x: 408, y: 528, angle: -45, opacity: 0.5, text: { text: "DRAFT" } });
    expect(marked.pages.map(({ watermark: _, ...p }) => p)).toEqual(plain.pages);
  });

  it("take the size of their own page", () => {
    const doc = DocumentBuilder.create().paragraph("Tall").sectionBreak().paragraph("Wide").build();
    doc.section = { ...doc.section, pageWidthPx: 1056, pageHeightPx: 400 };
    const first = doc.blocks[0]!;
    if (first.kind === "paragraph") first.style = { ...first.style, sectionBreak: { type: "nextPage", props: { ...LETTER } } };
    const [tall, wide] = marks({ ...doc, watermark: DRAFT });
    expect([tall!.x, tall!.y]).toEqual([408, 528]);
    expect([wide!.x, wide!.y]).toEqual([528, 200]);
    expect(wide!.width).toBeLessThan(tall!.width);
  });

  it("leave out a first page with a header of its own when they are to", () => {
    const doc = pages(2);
    doc.section.header = DocumentBuilder.create().paragraph("Usual").build().blocks;
    doc.section.headerFirst = DocumentBuilder.create().paragraph("First").build().blocks;
    expect(marks({ ...doc, watermark: { ...DRAFT, notOnFirst: true } }).map(Boolean)).toEqual([false, true]);
    expect(marks({ ...doc, watermark: DRAFT }).map(Boolean)).toEqual([true, true]);
  });

  it("appear and go with the document laid out already", () => {
    const engine = createLayoutEngine();
    const doc = pages(2);
    expect(engine.layout(doc).pages.some((p) => p.watermark)).toBe(false);
    expect(engine.layout({ ...doc, watermark: DRAFT }).pages.every((p) => p.watermark)).toBe(true);
    expect(engine.layout(doc).pages.some((p) => p.watermark)).toBe(false);
  });
});

describe("setting a watermark", () => {
  it("is one step to undo, and nothing when it is there already", () => {
    const state = { doc: pages(1), selection: null };
    const tr = setWatermarkCmd(DRAFT)(state)!;
    expect(tr.ops).toHaveLength(1);
    const { doc, inverse } = applyOp(state.doc, tr.ops[0]!);
    expect(doc.watermark).toEqual(DRAFT);
    expect(setWatermarkCmd(DRAFT)({ ...state, doc })).toBeNull();
    expect(setWatermarkCmd(null)(state)).toBeNull();
    expect(applyOp(doc, inverse).doc).toEqual(state.doc);
  });

  it("ends up the same for two people who set one at once", () => {
    const doc = pages(1);
    const mine: Op[] = [{ type: "setWatermark", watermark: DRAFT }];
    const theirs: Op[] = [{ type: "setWatermark", watermark: { ...DRAFT, text: "COPY" } }];
    const run = (d: Document, ops: Op[]): Document => ops.reduce((x, op) => applyOp(x, op).doc, d);
    const [mineAfter, theirsAfter] = transformBoth(mine, theirs, "left");
    expect(run(run(doc, mine), theirsAfter)).toEqual(run(run(doc, theirs), mineAfter));
  });
});

describe("watermarks in a PDF", () => {
  it("are drawn on every page", async () => {
    const doc = pages(3);
    const plain = await renderPdf(doc);
    const marked = await renderPdf({ ...doc, watermark: DRAFT });
    expect(marked.warnings).toEqual(plain.warnings);
    const states = (b: Uint8Array): number => new TextDecoder("latin1").decode(b).match(/\/Type \/ExtGState/g)?.length ?? 0;
    expect(states(marked.bytes)).toBeGreaterThan(states(plain.bytes));
  });

  it("say so when their picture cannot be had", async () => {
    const { warnings } = await renderPdf({ ...pages(1), watermark: { kind: "picture", src: "blob:gone", widthPx: 40, heightPx: 20 } });
    expect(warnings.map((w) => w.code)).toContain("image-unresolved");
  });
});
