// Round-trips the server-side import and export pipelines in Node (no DB):
//   build a doc -> writeDocx -> parseAndStore (backend import) -> exportDoc.
// Proves the pure frontend pipelines run headless on the backend, that PDF
// layout works (installMeasureHost), and that embedded media survives the
// content-address bridge (bytes -> mediaId -> bytes).

import { runExport } from "@forevka/wordcanvas/export";
import { installMeasureHost } from "@forevka/wordcanvas/export/measure";
import {
  blankDocument,
  reconstruct,
  textOfRuns,
  type Block,
  type Document,
  type ImageBlock,
  type Paragraph,
  type SectionProps,
  type TableBlock,
} from "@cw/shared";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { beforeAll, describe, expect, it } from "vitest";
import { parseAndStore } from "../import/serverImport";
import { files } from "../isolate/pool";
import { loadWithReview } from "../store/history";
import { MemoryChangeStore } from "../store/memoryStore";
import { exportDoc } from "./serverExport";

const section = (): SectionProps => ({
  pageWidthPx: 816,
  pageHeightPx: 1056,
  marginPx: { top: 96, right: 96, bottom: 96, left: 96 },
});
const CHAR = {
  fontFamily: "Georgia",
  fontSizePx: 16,
  bold: false,
  italic: false,
  underline: false,
  strikethrough: false,
  color: "#000",
};
const PARA = {
  align: "left" as const,
  lineHeight: 1.2,
  spaceBeforePx: 0,
  spaceAfterPx: 0,
  indentFirstLinePx: 0,
  indentLeftPx: 0,
};
const para = (id: string, text: string): Paragraph => ({
  kind: "paragraph",
  id,
  revision: 0,
  runs: [{ text, style: CHAR }],
  style: PARA,
});
const image = (id: string, src: string): ImageBlock => ({
  kind: "image",
  id,
  revision: 0,
  src,
  widthPx: 120,
  heightPx: 60,
  align: "center",
});

/** Flattened text across every paragraph (body + table cells). */
function allText(doc: Document): string {
  const out: string[] = [];
  const walk = (blocks: Block[] | undefined): void => {
    for (const b of blocks ?? []) {
      if (b.kind === "paragraph") out.push(textOfRuns(b.runs));
      else if (b.kind === "table") for (const row of b.rows) for (const cell of row.cells) walk(cell.blocks);
    }
  };
  walk(doc.blocks);
  return out.join("\n");
}

const PNG = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 1, 2, 3, 4, 5]);

describe("server import/export round-trip", () => {
  beforeAll(async () => {
    await installMeasureHost();
  });

  it("parses an uploaded docx, stores it, and exports docx + pdf", async () => {
    const store = new MemoryChangeStore();

    // Build a .docx with text + an embedded image using the export pipeline.
    const source: Document = {
      section: section(),
      blocks: [para("p1", "Hello round trip"), image("i1", "img1")],
    };
    const { bytes: docxBytes } = await runExport(source, "docx", { img1: PNG });
    expect(docxBytes[0]).toBe(0x50); // "PK" — a real zip/docx
    expect(docxBytes[1]).toBe(0x4b);

    // Backend import: parse, content-address media, persist.
    const uploaded = await parseAndStore(docxBytes, "sample.docx", store, {
      id: "u1",
      firstName: "Up",
      lastName: "Loader",
    });
    expect(uploaded.docId).toBeTruthy();

    // The title is the filename without extension; creator attributed.
    expect(await store.getDocumentTitle(uploaded.docId)).toBe("sample");
    const docs = await store.listDocuments();
    expect(docs[0]?.createdBy).toBe("u1");

    // Reconstruct the stored doc: text preserved, image carries a mediaId, and
    // the bytes are retrievable from the media store.
    const snap = await store.getSnapshot(uploaded.docId);
    const stored = reconstruct(snap!.snapshot, await store.getChanges(uploaded.docId, 0));
    expect(allText(stored)).toContain("Hello round trip");

    const img = stored.blocks.find((b): b is ImageBlock => b.kind === "image");
    expect(img?.mediaId).toBeTruthy();
    const media = await store.getMedia(img!.mediaId!);
    expect(media).not.toBeNull();
    expect([...media!.bytes]).toEqual([...PNG]);

    // Server-side export to both formats.
    const docx = await exportDoc(uploaded.docId, "docx", store);
    expect(docx).not.toBeNull();
    expect(docx!.title).toBe("sample");
    expect(docx!.bytes[0]).toBe(0x50); // PK
    expect(docx!.bytes[1]).toBe(0x4b);

    const pdf = await exportDoc(uploaded.docId, "pdf", store);
    expect(pdf).not.toBeNull();
    // "%PDF" magic.
    expect(String.fromCharCode(...pdf!.bytes.slice(0, 4))).toBe("%PDF");
  });

  it("returns what was typed after a footnote's number, which older editors kept in it", async () => {
    const note = { ...CHAR, verticalAlign: "super" as const, footnoteRef: "fn1" };
    const p: Paragraph = { ...para("p", ""), runs: [{ text: "A claim", style: CHAR }, { text: "1 and more", style: note }] };
    const store = new MemoryChangeStore();
    const { docId } = await store.createDocument({ version: 1, doc: { section: section(), blocks: [p], footnotes: { fn1: [para("n", "A source")] } } });
    // And one of them is open still.
    await store.appendChange(docId, { id: "c", docId, baseVersion: 0, siteId: "s", origin: "typing", ts: 1, ops: [{ type: "insertText", at: { blockId: "p", offset: 17 }, text: "!", style: { ...note, bold: true } }] });
    const before = JSON.stringify([await store.getSnapshot(docId), await store.getChanges(docId, 0)]);

    const { doc } = (await loadWithReview(store, docId))!;
    expect((doc.blocks[0] as Paragraph).runs).toEqual([{ text: "A claim", style: CHAR }, { text: "1", style: note }, { text: " and more", style: CHAR }, { text: "!", style: { ...CHAR, bold: true } }]);
    const { doc: back } = await files.import((await exportDoc(docId, "docx", store))!.bytes);
    expect((back.blocks[0] as Paragraph).runs.map((r) => [r.text, !!r.style.footnoteRef])).toEqual([["A claim", false], ["1", true], [" and more", false], ["!", false]]);
    expect(JSON.stringify([await store.getSnapshot(docId), await store.getChanges(docId, 0)])).toBe(before);
  });

  it("returns null when exporting a missing document", async () => {
    const store = new MemoryChangeStore();
    expect(await exportDoc("does-not-exist", "docx", store)).toBeNull();
  });
});

describe("a reviewed Word document", () => {
  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  const by = 'w:id="1" w:author="Ada Lovelace" w:date="2026-03-01T10:00:00Z"';
  const file = (): Uint8Array =>
    zipSync(Object.fromEntries(Object.entries({
      "[Content_Types].xml": '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
      "word/document.xml": `<w:document ${W}><w:body><w:p><w:r><w:t xml:space="preserve">The </w:t></w:r><w:del ${by}><w:r><w:delText xml:space="preserve">old </w:delText></w:r></w:del><w:ins ${by}><w:r><w:t xml:space="preserve">new </w:t></w:r></w:ins><w:commentRangeStart w:id="7"/><w:r><w:t>text</w:t></w:r><w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r></w:p></w:body></w:document>`,
      "word/comments.xml": `<w:comments ${W}><w:comment w:id="7" w:author="Bob" w:date="2026-03-02T10:00:00Z"><w:p><w:r><w:t>Really?</w:t></w:r></w:p></w:comment></w:comments>`,
    }).map(([k, v]) => [k, strToU8(v)])));
  const text = (d: Document): string => d.blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : "")).join("|");

  it("arrives with its suggestions and comments, and leaves with them if wanted", async () => {
    const store = new MemoryChangeStore();
    const { docId, warnings } = await parseAndStore(file(), "r.docx", store);
    expect(warnings).toEqual([]);
    const { review } = (await loadWithReview(store, docId))!;
    expect(review.suggestions.map((s) => `${s.kind} by ${s.author.lastName}`)).toEqual(["delete by Lovelace", "insert by Lovelace"]);
    expect(review.threads[0]!.comments[0]).toMatchObject({ author: { firstName: "Bob" } });

    const exported = async (how?: "accept" | "reject" | "keep") => files.import((await exportDoc(docId, "docx", store, how))!.bytes, true);
    expect(text((await exported()).doc as Document)).toBe("The old text");
    expect(text((await exported("accept")).doc as Document)).toBe("The new text");
    const kept = await exported("keep");
    expect(text(kept.doc as Document)).toBe("The old new text");
    expect([kept.review!.suggestions.length, kept.review!.threads.length]).toEqual([2, 1]);
    expect((await exportDoc(docId, "pdf", store, "keep"))!.bytes.length).toBeGreaterThan(500);
  });

  it("keeps the images in a table row that was removed", async () => {
    const image = { kind: "image", id: "i", revision: 0, src: "img1", widthPx: 40, heightPx: 40, align: "left" } as const;
    const style = { fontFamily: "Georgia", fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: "#000" };
    const words = (id: string): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text: id, style }], style: { align: "left", lineHeight: 1.2, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 } });
    const table = { kind: "table", id: "t", revision: 0, rows: [{ cells: [{ blocks: [words("kept")] }] }, { cells: [{ blocks: [words("gone"), image, words("also")] }] }] } as unknown as TableBlock;
    const source = { ...blankDocument(), blocks: [table, words("after")] } as Document;
    const parts = unzipSync((await runExport(source, "docx", { img1: PNG })).bytes);
    let n = 0; // the second row
    parts["word/document.xml"] = strToU8(strFromU8(parts["word/document.xml"]!).replace(/<w:tr>(?:<w:trPr>.*?<\/w:trPr>|<w:trPr\/>)?/g, (tr) => (n++ === 1 ? `<w:tr><w:trPr><w:del ${by}/></w:trPr>` : tr)));

    const store = new MemoryChangeStore();
    const { docId } = await parseAndStore(zipSync(parts), "r.docx", store);
    const { doc: now, review } = (await loadWithReview(store, docId))!;
    expect((now.blocks[0] as TableBlock).rows).toHaveLength(1);
    expect(JSON.stringify(review)).not.toContain("cw-media:");
    const back = await files.import((await exportDoc(docId, "docx", store, "keep"))!.bytes);
    expect(back.warnings.map((w) => w.code)).not.toContain("image-unresolved");
    const kept = await files.import((await exportDoc(docId, "docx", store, "reject"))!.bytes);
    expect(kept.media.map((m) => [...m.bytes])).toEqual([[...PNG]]);
    expect(Object.keys(unzipSync((await exportDoc(docId, "docx", store, "keep"))!.bytes)).filter((f) => f.startsWith("word/media/"))).toHaveLength(1);
  });

  it("can be taken as if everything was accepted", async () => {
    const store = new MemoryChangeStore();
    const { docId, warnings } = await parseAndStore(file(), "r.docx", store, undefined, undefined, "accept");
    const now = (await loadWithReview(store, docId))!;
    expect(text(now.doc)).toBe("The new text");
    expect(now.review.suggestions).toEqual([]);
    expect(warnings.map((w) => w.code)).toEqual(expect.arrayContaining(["tracked-changes", "comments"]));
  });
});
