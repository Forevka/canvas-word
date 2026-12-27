// @vitest-environment node
// The text of a page begins below that page's own header and ends above its own footer, and both
// are half an inch from the paper's edge if they don't say otherwise: as in Word.
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, type Document, type Paragraph } from "@cw/shared";
import { beforeAll, describe, expect, it } from "vitest";
import { installMeasureHost } from "../export/shared/measureHost";
import { DocumentBuilder } from "../builder";
import { createLayoutEngine } from "./engine";

beforeAll(() => installMeasureHost());

let n = 0;
const lines = (count: number): Paragraph[] => Array.from({ length: count }, (_, i) => ({ kind: "paragraph", id: `h${n++}`, revision: 0, style: { ...DEFAULT_PARA_STYLE, spaceAfterPx: 0 }, runs: [{ text: `Line ${i}`, style: { ...DEFAULT_CHAR_STYLE } }] }));
const letter = (section: Partial<Document["section"]>, paragraphs = 120): Document => {
  const b = DocumentBuilder.create({ idSeed: `own${n++}` });
  for (let i = 0; i < paragraphs; i++) b.paragraph(`Paragraph ${i} of the letter`);
  const doc = b.build();
  return { ...doc, section: { ...doc.section, ...section } };
};
const pages = (doc: Document) => createLayoutEngine().layout(doc).pages;
const heightOf = (count: number): number => {
  const header = pages(letter({ header: lines(count) }, 1))[0]!.header!;
  const last = header.at(-1)!;
  return last.y + last.lines.reduce((h, l) => h + l.height, 0) - header[0]!.y;
};

describe("a page", () => {
  it("has its header half an inch below the edge, however tall it is", () => {
    for (const count of [1, 5, 9]) expect(pages(letter({ header: lines(count) }))[0]!.header![0]!.y).toBe(48);
    const page = pages(letter({ footer: lines(5) }))[0]!;
    const last = page.footer!.at(-1)!;
    expect(last.y + last.lines.reduce((h, l) => h + l.height, 0)).toBeCloseTo(page.heightPx - 48, 1);
  });

  it("begins its text below its own header", () => {
    const [first, second, third] = pages(letter({ headerFirst: lines(9), header: lines(1) }));
    expect(first!.contentTopPx).toBeGreaterThan(48 + heightOf(8));
    expect(first!.blocks[0]!.y).toBeCloseTo(first!.contentTopPx, 1);
    expect([second!.contentTopPx, third!.contentTopPx]).toEqual([second!.marginPx.top, third!.marginPx.top]);
    expect(second!.blocks[0]!.y).toBeCloseTo(second!.marginPx.top, 1);
  });

  it("begins at the margin where it has none, though the next ones have a tall one", () => {
    const [first, second] = pages(letter({ headerFirst: lines(1), header: lines(9) }));
    expect(first!.contentTopPx).toBe(first!.marginPx.top);
    expect(second!.contentTopPx).toBeGreaterThan(second!.marginPx.top + 40);
  });

  it("goes by even and odd pages, and by its own footer", () => {
    const [one, two, three] = pages(letter({ footer: lines(1), footerEven: lines(9) }));
    expect(one!.contentBottomPx).toBe(three!.contentBottomPx);
    expect(two!.contentBottomPx).toBeLessThan(one!.contentBottomPx - 40);
    for (const p of [one!, two!, three!]) for (const b of p.blocks) expect(b.y).toBeLessThan(p.contentBottomPx);
  });

  it("has every paragraph once and in order", () => {
    const doc = letter({ headerFirst: lines(9), header: lines(2), headerEven: lines(6), footerFirst: lines(5), footer: lines(1) }, 200);
    const placed = pages(doc).flatMap((p) => p.blocks.map((b) => b.blockId));
    expect(placed).toEqual(doc.blocks.map((b) => b.id));
  });
});
