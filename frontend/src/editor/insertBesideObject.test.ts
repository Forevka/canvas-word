// With a picture or another object selected: a new picture takes its place, and everything else that
// is inserted goes behind it.
import { describe, expect, it } from "vitest";
import { applyOps, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, type Block, type Document, type ImageBlock, type Paragraph, type TableBlock } from "@cw/shared";
import { caretBehindObject, insertImage, insertImageInCell, insertPageBreak, insertTable, replaceImage } from "./commands";
import type { Command } from "./state";

const para = (id: string, text: string, namedStyle?: string): Paragraph => ({
  kind: "paragraph", id, revision: 0, runs: [{ text, style: { ...DEFAULT_CHAR_STYLE } }], style: { ...DEFAULT_PARA_STYLE, ...(namedStyle ? { namedStyle } : {}) },
});
const picture: ImageBlock = {
  kind: "image", id: "pic", revision: 0, src: "old", mediaId: "m-old", widthPx: 200, heightPx: 100, align: "left", wrap: "square", alt: "Grey box", crop: { left: 0.1, top: 0, right: 0, bottom: 0 },
};
const doc = (...blocks: Block[]): Document => ({ section: { pageWidthPx: 800, pageHeightPx: 1000, marginPx: { top: 90, right: 90, bottom: 90, left: 90 } }, blocks });
const table = (...blocks: Block[]): TableBlock => ({ kind: "table", id: "t", revision: 0, rows: [{ cells: [{ id: "c", blocks }] }] });

/** The document and the caret after a command with no caret, as when an object is selected. */
function run(d: Document, command: Command): { doc: Document; at: string | undefined; steps: number } {
  const t = command({ doc: d, selection: null } as never)!;
  return { doc: applyOps(d, t.ops), at: t.selectionAfter?.focus.blockId, steps: t.ops.length };
}
const ids = (blocks: Block[]): string[] => blocks.map((b) => b.id);

describe("Insert image with a picture selected", () => {
  const next = replaceImage("pic", "new", 400, 300, "m-new");

  it("puts the new picture in its place, as wide, with the same wrapping, the caption still under it", () => {
    const after = run(doc(para("a", "x"), picture, para("cap", "Figure 1", "Caption")), next).doc;
    const image = after.blocks[1] as ImageBlock;
    expect(image).toEqual({ kind: "image", id: image.id, revision: 0, src: "new", mediaId: "m-new", widthPx: 200, heightPx: 150, align: "left", wrap: "square" });
    expect(image.id).not.toBe("pic");
    expect(ids(after.blocks)).toEqual(["a", image.id, "cap"]);
  });

  it("does so in a table cell", () => {
    const after = run(doc(table(picture, para("p", ""))), next).doc;
    expect((after.blocks[0] as TableBlock).rows[0]!.cells[0]!.blocks.map((b) => (b.kind === "image" ? b.src : b.id))).toEqual(["new", "p"]);
  });
});

describe("a caret behind a selected object", () => {
  it("goes to the paragraph that follows", () => {
    expect(run(doc(picture, para("p", "text")), caretBehindObject("pic"))).toMatchObject({ at: "p", steps: 0 });
  });

  it("goes behind the object's caption", () => {
    expect(run(doc(picture, para("cap", "Figure 1", "Caption"), para("p", "text")), caretBehindObject("pic"))).toMatchObject({ at: "p", steps: 0 });
  });

  it("gets a paragraph of its own where none follows, also in a cell", () => {
    const end = run(doc(picture), caretBehindObject("pic"));
    expect(ids(end.doc.blocks)).toEqual(["pic", end.at]);
    const inCell = run(doc(table(picture)), caretBehindObject("pic"));
    expect(ids((inCell.doc.blocks[0] as TableBlock).rows[0]!.cells[0]!.blocks)).toEqual(["pic", inCell.at]);
  });

  it("takes a page break", () => {
    const behind = run(doc(picture, para("p", "text")), caretBehindObject("pic"));
    const t = insertPageBreak()({ doc: behind.doc, selection: { anchor: { blockId: "p", offset: 0 }, focus: { blockId: "p", offset: 0 } } } as never);
    expect(t).not.toBeNull();
  });
});

describe("a picture inserted at the start of a paragraph", () => {
  const at = (d: Document, id: string, command: Command): Document => {
    const t = command({ doc: d, selection: { anchor: { blockId: id, offset: 0 }, focus: { blockId: id, offset: 0 } } } as never)!;
    return applyOps(d, t.ops);
  };
  const shown = (blocks: Block[]): string[] => blocks.map((b) => (b.kind === "paragraph" ? b.id : b.kind));

  it("goes in front of the text, without an empty line", () => {
    expect(shown(at(doc(para("a", "x"), para("p", "text")), "p", insertImage("s", 10, 10)).blocks)).toEqual(["a", "image", "p"]);
  });

  it("takes the place of an empty paragraph, but leaves one after it where nothing else follows", () => {
    expect(shown(at(doc(para("e", ""), para("p", "text")), "e", insertImage("s", 10, 10)).blocks)).toEqual(["image", "p"]);
    expect(shown(at(doc(para("e", "")), "e", insertImage("s", 10, 10)).blocks)).toEqual(["image", "e"]);
  });

  it("goes in front in a table cell, where an empty paragraph stays below it", () => {
    const cellOf = (d: Document): Block[] => (d.blocks[0] as TableBlock).rows[0]!.cells[0]!.blocks;
    expect(shown(cellOf(at(doc(table(para("p", "text"))), "p", insertImageInCell("s", 10, 10))))).toEqual(["image", "p"]);
    expect(shown(cellOf(at(doc(table(para("e", ""), para("p", "text"))), "e", insertImageInCell("s", 10, 10))))).toEqual(["image", "e", "p"]);
  });
});

describe("a table inserted at the start of a paragraph", () => {
  const shown = (d: Document, id: string): string[] => {
    const t = insertTable(1, 1)({ doc: d, selection: { anchor: { blockId: id, offset: 0 }, focus: { blockId: id, offset: 0 } } } as never)!;
    return applyOps(d, t.ops).blocks.map((b) => (b.kind === "paragraph" ? (b.id === id || d.blocks.some((x) => x.id === b.id) ? b.id : "new") : b.kind));
  };

  it("takes the place of an empty line, and goes in front of text without one", () => {
    expect(shown(doc(para("a", "x"), para("e", ""), para("p", "text")), "e")).toEqual(["a", "table", "p"]);
    expect(shown(doc(para("a", "x"), para("p", "text")), "p")).toEqual(["a", "table", "p"]);
    expect(shown(doc(para("a", "x"), para("e", "")), "e")).toEqual(["a", "table", "e"]);
  });

  it("keeps a line above it at the start of the document and behind another table", () => {
    expect(shown(doc(para("e", ""), para("p", "text")), "e")).toEqual(["e", "table", "new", "p"]);
    expect(shown(doc(para("a", "x"), table(para("c", "")), para("e", ""), para("p", "text")), "e")).toEqual(["a", "table", "e", "table", "new", "p"]);
  });
});
