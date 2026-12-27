// Comments are moved through every edit since they were made. What is kept of an edit for that
// must not hold the document it was made on: with thousands of edits the server would run out
// of memory.
import { setFlagsFromString } from "node:v8";
import { runInNewContext } from "node:vm";
import { mappersOn, type Document, type Op } from "@cw/shared";
import { expect, it } from "vitest";

const style = { fontFamily: "Arial", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
const para = (id: string): object => ({ kind: "paragraph", id, revision: 0, runs: [{ text: "Hello there", style }], style: {} });

it("doesn't keep the document of every edit", async () => {
  setFlagsFromString("--expose-gc");
  const gc = runInNewContext("gc") as () => void;
  let doc = { section: {}, blocks: [para("a"), para("b")] } as unknown as Document;
  const ops = [
    { type: "insertText", at: { blockId: "a", offset: 1 }, text: "x" },
    { type: "deleteRange", blockId: "a", start: 0, end: 1 },
    { type: "splitParagraph", at: { blockId: "a", offset: 3 }, newBlockId: "c" },
    { type: "setParaStyle", blockId: "b", patch: { align: "center" } },
    { type: "removeBlock", blockId: "c" },
  ] as Op[];
  const [kept, documents]: [unknown[], WeakRef<Document>[]] = [[], []];
  for (const op of ops) {
    const next = mappersOn(doc, [op]);
    kept.push(...next.mappers);
    doc = next.doc;
    documents.push(new WeakRef(doc));
  }
  await new Promise((done) => setImmediate(done)); // until then a WeakRef holds what it was made for
  gc();
  expect(kept).toHaveLength(ops.length);
  // The last one is in use.
  expect(documents.map((d) => d.deref() !== undefined)).toEqual([false, false, false, false, true]);
});
