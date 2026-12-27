// Something malformed in any place of a stored document must not keep people from opening it,
// saving it or taking it out as a file. EVERY_PLACE=all goes through all of them (some
// minutes), EVERY_PLACE=1/3 through the first of three shares, otherwise a few are.
import "./layout/test-canvas-setup";
import { createHash } from "node:crypto";
import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import {
  bakeSuggestions, blankDocument, collectMediaIds, compareDocuments, documentText, fillDocument, generateTocIntoDoc, mergeDocuments, resolveReferences, serializeDocument, soundDocument, soundReview,
  tryApplyEdit, type Document, type ReviewLayer,
} from "@cw/shared";
import { emitBuilderCode } from "./codegen/emit";
import { everyPlace, everyReview, places, withAt } from "./everyPlace";
import { renderPdf } from "./export/pdf/renderPdf";
import { documentToHtml } from "./export/text/html";
import { documentToMarkdown } from "./export/text/markdown";
import { documentToText } from "./export/text/plain";
import { writeDocx } from "./export/docx/writeDocx";
import { createLayoutEngine } from "./layout/engine";
import { getPages } from "./layout/pages";
import { recalcToc } from "./recalc/recalcToc";
import { runExport } from "./review/ooxml/exportReview";

const [, SHARE, SHARES] = /^(\d+)\/(\d+)$/.exec((process.env.EVERY_PLACE ?? "").replace("all", "1/1")) ?? [];
const WRONG = [undefined, null, true, "constructor", "", {}, [], [null], 1e12, -1, 0, 0.5];

/** What goes wrong or takes long with each kind of wrong value in each place, or in one of `part` of them. */
async function problems<T>(whole: T, sound: (v: T) => T, part: number, steps: Record<string, (v: T) => unknown>): Promise<string[]> {
  const found: string[] = [];
  const seen = new Set<string>();
  const step = async (name: string, f: () => unknown): Promise<void> => {
    const start = performance.now();
    try {
      await f();
    } catch (e) {
      found.push(`${name}: ${(e as Error).message}`);
    }
    if (performance.now() - start > 3000) found.push(`${name}: too long`);
  };
  let n = 0;
  for (const at of places(whole)) {
    for (const v of WRONG) {
      if (n++ % Number(SHARES ?? part) !== Number(SHARE ?? 1) - 1) continue;
      const malformed = withAt(whole, at, v);
      const name = `${at.join(".")} = ${JSON.stringify(v)}`;
      const good = sound(malformed);
      const same = createHash("sha1").update(JSON.stringify(good)).digest("base64"); // all of them as text don't fit in memory
      if (seen.has(same)) continue;
      seen.add(same);
      if (sound(good) !== good) found.push(`${name}: not put right at once`);
      await new Promise((r) => setImmediate(r)); // the test runner gives up on a worker that is silent for a minute
      for (const [what, f] of Object.entries(steps)) await step(`${name}: ${what}`, () => f(malformed));
    }
  }
  return found;
}

describe("a document with something malformed in it", () => {
  const typed = { type: "insertText", at: { blockId: "last", offset: 0 }, text: "New" } as const;

  it("is nothing special when all is well", () => {
    const doc = everyPlace();
    expect(soundDocument(doc)).toBe(doc);
    const review = everyReview();
    expect(soundReview(review)).toBe(review);
  });

  // A test for each, as all of them together take longer than one may on a busy computer.
  const uses: Record<string, (doc: Document) => unknown> = {
    layout: (doc) => createLayoutEngine().layout(doc),
    docx: (doc) => writeDocx(doc, {}),
    text: (doc) => {
      const shown = resolveReferences(doc).doc;
      return [documentToHtml(shown, { title: "" }), documentToMarkdown(shown), documentToText(shown), documentText(doc)];
    },
    host: (doc) => [
      getPages(doc), recalcToc(doc), generateTocIntoDoc(doc), emitBuilderCode(doc), mergeDocuments(doc, blankDocument()), mergeDocuments(blankDocument(), doc), fillDocument(doc, ["City"], ["Oslo"]),
      compareDocuments(doc, everyPlace()),
    ],
    store: (doc) => [serializeDocument(doc), collectMediaIds(doc)],
  };
  it.each(Object.entries(uses))("can be used all the same: %s", async (name, use) => {
    expect(await problems(everyPlace(), soundDocument, 61, { [name]: use })).toEqual([]);
  }, SHARE ? 3_000_000 : 60_000);

  it("can be made into a PDF", async () => {
    expect(await problems(everyPlace(), soundDocument, 797, { pdf: (doc) => renderPdf(doc) })).toEqual([]);
  }, SHARE ? 3_000_000 : 60_000);

  it("can be edited when that is in the way of every edit", () => {
    for (const [at, v] of [[["bookmarks", "_Ref1"], null], [["footnotes", "fn"], null], [["blocks", 5, "text"], {}], [["blocks", 6, "rows"], null], [["blocks", 2], null]] as const) {
      const after = tryApplyEdit(withAt(everyPlace(), [...at], v), typed)?.doc;
      expect(JSON.stringify(after?.blocks), at.join(".")).toContain("NewLast words");
    }
  });

  it("can have malformed comments and suggestions", async () => {
    const doc = everyPlace();
    const steps: Record<string, (review: ReviewLayer) => unknown> = {
      accept: (review) => bakeSuggestions(doc, review, "accept"),
      reject: (review) => bakeSuggestions(doc, review, "reject"),
      docx: (review) => runExport(doc, "docx", {}, undefined, undefined, review),
    };
    expect(await problems(everyReview(), soundReview, 29, steps)).toEqual([]);
  }, SHARE ? 3_000_000 : 60_000);

  it.each([
    ["a deleted table with nothing in a cell", ["suggestions", 4, "structural", "inverse", "block", "rows", 0, "cells", 0, "blocks"], []],
    ["a row suggestion that doesn't say which row", ["suggestions", 8, "structural", "op", "change", "row", "index"], "constructor"],
  ])("can be taken out as a Word file with %s", async (_, at, v) => {
    const { bytes } = await runExport(everyPlace(), "docx", {}, undefined, undefined, withAt(everyReview(), at, v));
    const xml = strFromU8(unzipSync(bytes)["word/document.xml"]!);
    expect(xml).not.toMatch(/<\/w:tcPr>\s*<\/w:tc>|<w:tc\/>|<w:tc><\/w:tc>/); // Word wants a paragraph in every cell
  });
});
