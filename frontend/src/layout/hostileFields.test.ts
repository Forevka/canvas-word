// Whatever is in a field, a list or a bookmark, the document is laid out: one that can't be
// would be lost to everybody who opens it.
import "./test-canvas-setup";

import { describe, expect, it } from "vitest";
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, makeDefaultStylesheet, type Document, type Paragraph } from "@cw/shared";
import { createLayoutEngine } from "./engine";
import type { LayoutTree } from "./layoutTree";

const para = (id: string, fieldId: string | undefined, style: object = {}): Paragraph => ({
  kind: "paragraph", id, revision: 0, style: { ...DEFAULT_PARA_STYLE, ...style },
  runs: [{ text: "See ", style: DEFAULT_CHAR_STYLE }, { text: "stored", style: { ...DEFAULT_CHAR_STYLE, ...(fieldId ? { fieldId } : {}) } }],
});
const document = (spec: unknown, more: object = {}, style: object = {}): Document => ({
  section: { pageWidthPx: 816, pageHeightPx: 1056, marginPx: { top: 96, right: 96, bottom: 96, left: 96 } },
  blocks: [para("a", "f", style), para("b", undefined, { namedStyle: "Heading1" })], stylesheet: makeDefaultStylesheet(),
  fields: { f: { id: "f", name: "X", kind: "builtin", instruction: "", spec } as never }, ...more,
});
const textOf = (tree: LayoutTree): string =>
  tree.pages.flatMap((p) => p.blocks.flatMap((b) => (b.blockId === "a" ? b.lines.flatMap((l) => l.fragments.map((f) => f.text)) : []))).join("");

const VALUES = [undefined, null, NaN, -1, 1.5, 1e10, "", "x", "constructor", "__proto__", {}, []];
const TYPES = ["SEQ", "STYLEREF", "REF", "NOTEREF", "PAGEREF", "PAGE", "NUMPAGES", "MERGEFIELD", "CITATION", "constructor", undefined, null];

describe("a document with a malformed field", () => {
  it("is laid out", () => {
    const start = performance.now();
    for (const type of TYPES) {
      for (const v of VALUES) {
        for (const spec of [v, { type }, { type, label: v, bookmark: v, level: v, name: v, items: v }, { type, items: [v, { tag: v }, { tag: "A", locator: v, prefix: v }] }, { type, label: "Figure", bookmark: "_Ref1", level: 1, resetLevel: v, start: v, numFmt: v, show: v }]) {
          for (const bookmark of [undefined, null, {}, { start: v, end: v }, { start: { blockId: v, offset: v }, end: { blockId: "b", offset: v }, whole: v }]) {
            const doc = document(spec, { bookmarks: { _Ref1: bookmark, x: bookmark }, sources: { A: { tag: "A", type: "book", title: "T" }, x: v } });
            expect(() => createLayoutEngine().layout(doc), JSON.stringify([spec, bookmark])).not.toThrow();
          }
        }
      }
    }
    expect(performance.now() - start).toBeLessThan(30_000);
  });

  it("shows what the field has stored", () => {
    for (const spec of [{ type: "SEQ" }, { type: "STYLEREF" }, { type: "REF" }, { type: "CITATION" }, { type: "CITATION", items: [{ tag: "" }] }, { type: "SEQ", label: "Figure", resetLevel: 1e9 }, { type: "SEQ", label: "Figure", start: 1e10, numFmt: "roman" }]) {
      expect(textOf(createLayoutEngine().layout(document(spec))), JSON.stringify(spec)).toBe("Seestored"); // the space between them is no fragment
    }
  });
});

describe("a document with a malformed list", () => {
  it("is laid out", () => {
    const start = performance.now();
    for (const v of VALUES) {
      const level = { format: "lowerRoman", text: "%1.", indentLeftPx: 0, hangingPx: 20, start: 1 };
      for (const levels of [v, [], [{ ...level, start: v }], [{ ...level, text: v }], [{ ...level, format: v }], [{ ...level, format: "bullet", bulletChar: v }]]) {
        for (const list of [{ listId: "l", level: 0 }, { listId: "l", level: v }, { listId: "l", level: 1e9 }, { listId: v, level: 0 }]) {
          const doc = document({ type: "PAGE" }, { lists: { l: { id: "l", levels } } }, { list });
          expect(() => createLayoutEngine().layout(doc), JSON.stringify([levels, list])).not.toThrow();
        }
      }
    }
    expect(performance.now() - start).toBeLessThan(30_000);
  });
});
