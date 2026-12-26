// w:defaultTabStop (settings.xml) drives the tab interval a `\t` advances by when
// it runs past the last explicit tab stop. The canvas stub makes glyph width =
// chars × ½ font-size, so the geometry is exact: "a" (one 16px char) is 8px wide,
// and the first default stop strictly past 8px is the interval itself.
import "./test-canvas-setup";

import { describe, it, expect } from "vitest";
import type { CharStyle, Document, Paragraph, ParaStyle, SectionProps } from "@cw/shared";
import { createLayoutEngine } from "./engine";
import type { InlineFragment } from "./layoutTree";

const CHAR: CharStyle = {
  fontFamily: "Georgia, serif", fontSizePx: 16, bold: false, italic: false,
  underline: false, strikethrough: false, color: "#000000",
};
const PARA: ParaStyle = { align: "left", lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };
const SECTION: SectionProps = { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } };

const tabbedDoc = (defaultTabStopPx?: number): Document => {
  const p: Paragraph = { kind: "paragraph", id: "p0", revision: 0, runs: [{ text: "a\tb", style: { ...CHAR } }], style: { ...PARA } };
  return { section: SECTION, blocks: [p], ...(defaultTabStopPx !== undefined ? { defaultTabStopPx } : {}) };
};

/** The x (block-relative) of the fragment whose text is "b" — i.e. where the tab landed. */
const tabbedX = (doc: Document): number => {
  const tree = createLayoutEngine().layout(doc);
  const frags = tree.pages[0]!.blocks[0]!.lines.flatMap((l) => l.fragments) as InlineFragment[];
  const b = frags.find((f) => f.text === "b");
  expect(b, "expected a fragment for the text after the tab").toBeTruthy();
  return b!.x;
};

describe("layout — w:defaultTabStop interval", () => {
  it("falls back to Word's 0.5in (48px) default when the doc sets none", () => {
    expect(tabbedX(tabbedDoc())).toBeCloseTo(48, 1);
  });

  it("honors a custom default tab interval (a \\t past the last stop advances by it)", () => {
    expect(tabbedX(tabbedDoc(96))).toBeCloseTo(96, 1);
    expect(tabbedX(tabbedDoc(72))).toBeCloseTo(72, 1);
  });

  it("a non-positive override is ignored (keeps the 48px fallback)", () => {
    expect(tabbedX(tabbedDoc(0))).toBeCloseTo(48, 1);
  });
});

// Where Word puts them, measured there: x from the margin, a character is 8 px wide.
describe("layout — tab stops count from the margin", () => {
  const xs = (text: string, style: Partial<ParaStyle>, lists?: Document["lists"]): number[] => {
    const p: Paragraph = { kind: "paragraph", id: "p0", revision: 0, runs: [{ text, style: { ...CHAR } }], style: { ...PARA, ...style } };
    const placed = createLayoutEngine().layout({ section: SECTION, blocks: [p], ...(lists ? { lists } : {}) }).pages[0]!.blocks[0]!;
    return placed.lines[0]!.fragments.map((f) => placed.x + f.x - 96);
  };

  it("whatever the paragraph's indent", () => {
    expect(xs("a\tb", { indentLeftPx: 30, tabStops: [{ posPx: 200 }] })).toEqual([30, 200]);
    expect(xs("a\tb", { indentLeftPx: 30, indentFirstLinePx: 20, tabStops: [{ posPx: 200 }] })).toEqual([50, 200]);
    expect(xs("a\tb", { indentLeftPx: 30, tabStops: [{ posPx: 300, align: "center" }] })).toEqual([30, 296]);
    expect(xs("a\tb", { indentLeftPx: 40, tabStops: [{ posPx: 624, align: "right" }] })).toEqual([40, 616]);
    // One that lies before the text is passed over; the default ones count from the margin too.
    expect(xs("a\tb", { indentLeftPx: 96, tabStops: [{ posPx: 60 }] })).toEqual([96, 144]);
    expect(xs("a\tb", { indentLeftPx: 30 })).toEqual([30, 48]);
    expect(xs("a\tb", { indentLeftPx: -30 })).toEqual([-30, 0]);
  });

  it("with a stop where the other lines start, if the first one starts before", () => {
    const hanging = { indentLeftPx: 96, indentFirstLinePx: -96 };
    expect(xs("a\tb\tc", hanging)).toEqual([0, 96, 144]);
    expect(xs("a\tb\tc", { ...hanging, tabStops: [{ posPx: 96 }] })).toEqual([0, 96, 144]);
    expect(xs("a\tb\tc", { ...hanging, tabStops: [{ posPx: 60 }] })).toEqual([0, 60, 96]);
    expect(xs("a\tb\tc", { ...hanging, tabStops: [{ posPx: 150 }] })).toEqual([0, 96, 150]);
  });

  it("in a list too", () => {
    const lists: Document["lists"] = { l: { id: "l", levels: [{ format: "decimal", text: "%1.", indentLeftPx: 48, hangingPx: 24, start: 1 }] } };
    const list = { listId: "l", level: 0 };
    expect(xs("a\tb", { list, tabStops: [{ posPx: 200 }] }, lists)).toEqual([48, 200]);
    expect(xs("a\tb", { list }, lists)).toEqual([48, 96]);
  });

  it("and what aligns to the right stays within the margin, but may pass the indent", () => {
    expect(xs("a\tb", { tabStops: [{ posPx: 700, align: "right" }] })).toEqual([0, 616]);
    expect(xs("a\tb", { indentRightPx: 60, tabStops: [{ posPx: 624, align: "right" }] })).toEqual([0, 616]);
  });

  it("and one between the right indent and the margin is used", () => {
    expect(xs("a\tb", { indentRightPx: 60, tabStops: [{ posPx: 590, align: "left" }] })).toEqual([0, 590]);
  });
});
