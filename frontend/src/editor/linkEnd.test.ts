// A link ends where its text does, and looks in a Word file as it does here. A picture in a cell
// is as large in the file as one sees it.
import { strFromU8, unzipSync } from "fflate";
import { applyOps, textOfRuns, type Document, type ImageBlock, type Paragraph, type TableBlock } from "@cw/shared";
import { describe, expect, it } from "vitest";
import { DocumentBuilder } from "../builder";
import { simpleDocx, styledDocx, stylesPartXml } from "../import/docx/fixture";
import { runImport } from "../import/docx/pipeline";
import { runExport } from "../review/ooxml/exportReview";
import { cellRoomPx, insertImageInCell, insertText, setLinkCmd, splitParagraph } from "./commands";
import type { Command, EditorState } from "./state";

const run = (doc: Document, command: Command, blockId: string, from: number, to = from): Document =>
  applyOps(doc, command({ doc, selection: { anchor: { blockId, offset: from }, focus: { blockId, offset: to } }, pendingStyle: null } as unknown as EditorState)!.ops);
const links = (doc: Document): [string, string | undefined][] => doc.blocks.flatMap((b) => (b as Paragraph).runs.map((r): [string, string | undefined] => [r.text, r.style.link]));
const xml = async (doc: Document, images: Record<string, Uint8Array> = {}): Promise<string> => strFromU8(unzipSync((await runExport(doc, "docx", images)).bytes)["word/document.xml"]!);
const written = (): Document => {
  const b = DocumentBuilder.create({ idSeed: "link" });
  b.paragraph("Write to office");
  const doc = b.build();
  return run(doc, setLinkCmd("https://x.example"), doc.blocks[0]!.id, 9, 15);
};

describe("a link", () => {
  it("doesn't take in what is typed after it, in the next paragraph or before it", () => {
    let doc = written();
    const id = doc.blocks[0]!.id;
    expect(links(run(doc, insertText("Dear "), id, 0))[0]![0]).toBe("Dear Write to ");
    expect(links(run(doc, insertText("ial"), id, 12))[1]).toEqual(["offialice", "https://x.example"]);
    doc = run(doc, splitParagraph(), id, 15);
    doc = run(doc, insertText("Second"), doc.blocks[1]!.id, 0);
    expect(links(run(doc, insertText(" if you like."), id, 15))).toEqual([["Write to ", undefined], ["office", "https://x.example"], [" if you like.", undefined], ["Second", undefined]]);
  });

  it("at the start of a paragraph stays as it is when something is typed before it", () => {
    const doc = written();
    const only = run(doc, setLinkCmd("https://x.example"), doc.blocks[0]!.id, 0, 15);
    expect(links(run(only, insertText("See "), doc.blocks[0]!.id, 0))).toEqual([["See ", undefined], ["Write to office", "https://x.example"]]);
  });

  it("is blue and underlined in a Word file, and what is typed after it there isn't", async () => {
    const made = await runExport(written(), "docx");
    expect(strFromU8(unzipSync(made.bytes)["word/document.xml"]!)).toMatch(/<w:hyperlink[^>]*><w:r><w:rPr>(?:(?!<\/w:rPr>).)*<w:color w:val="0B57D0"\/>(?:(?!<\/w:rPr>).)*<w:u w:val="single"/i);
    const { doc } = runImport(made.bytes);
    const after = run(doc, insertText(" now"), doc.blocks[0]!.id, 15);
    const last = (after.blocks[0] as Paragraph).runs.at(-1)!;
    expect([last.text, last.style.link, last.style.underline]).toEqual([" now", undefined, false]);
    expect(last.style.color.toLowerCase()).not.toBe("#0b57d0");
  });

  it("of a file whose styles have no colour is followed by text like that around it", () => {
    const styles = stylesPartXml('<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>');
    const link = '<w:p><w:r><w:t xml:space="preserve">See </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>HYPERLINK "https://x.example"</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>site</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>';
    const { doc } = runImport(styledDocx(link, styles));
    const after = run(doc, insertText(" now"), doc.blocks[0]!.id, 8).blocks[0] as Paragraph;
    expect(after.runs.at(-1)!.style.color).toBe(after.runs[0]!.style.color);
    expect(after.runs.at(-1)!.style.charStyleId).toBeUndefined();
  });

  it("that isn't underlined in its file is saved as it was", async () => {
    const field = '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>HYPERLINK "https://x.example"</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:rPr><w:color w:val="333333"/></w:rPr><w:t>office</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>';
    const { doc } = runImport(simpleDocx(field));
    expect(links(doc)[0]).toEqual(["office", "https://x.example"]);
    const saved = await xml(doc);
    expect(saved).toContain('w:val="333333"');
    expect(saved.toLowerCase()).not.toContain("0b57d0");
  });
});

describe("a picture in a table cell", () => {
  const PNG = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";
  const withTable = (): { doc: Document; cell: string } => {
    const b = DocumentBuilder.create({ idSeed: "cell" });
    b.table([["", "Address"]]);
    b.paragraph("After");
    const doc = b.build();
    return { doc, cell: ((doc.blocks[0] as TableBlock).rows[0]!.cells[0]!.blocks[0] as Paragraph).id };
  };
  const pictureOf = (doc: Document): ImageBlock => (doc.blocks[0] as TableBlock).rows[0]!.cells[0]!.blocks.find((x) => x.kind === "image") as ImageBlock;

  it("is made to fit it", () => {
    const { doc, cell } = withTable();
    const room = cellRoomPx(doc, cell)!;
    const { pageWidthPx, marginPx } = doc.section;
    expect(room).toBeCloseTo((pageWidthPx - marginPx.left - marginPx.right) / 2 - 14.4, 1);
    const picture = pictureOf(run(doc, insertImageInCell(PNG, 480, 160), cell, 0));
    expect([picture.widthPx, picture.heightPx]).toEqual([room, room / 3]);
    expect(pictureOf(run(doc, insertImageInCell(PNG, 90, 30), cell, 0)).widthPx).toBe(90);
    expect(cellRoomPx(doc, doc.blocks[1]!.id)).toBeNull();
  });

  it("can take the place of a template's placeholder", () => {
    const { doc, cell } = withTable();
    const style = { ...(doc.blocks[1] as Paragraph).runs[0]!.style, sdtPath: ["ph"] };
    const paragraph = (doc.blocks[0] as TableBlock).rows[0]!.cells[0]!.blocks[0] as Paragraph;
    paragraph.runs = [{ text: "[Logo]", style }];
    const made = run({ ...doc, sdts: { ph: { type: "richText", placeholder: true, temporary: true } } }, insertImageInCell(PNG, 90, 30), cell, 0, 6);
    expect((made.blocks[0] as TableBlock).rows[0]!.cells[0]!.blocks.map((b) => (b.kind === "paragraph" ? textOfRuns(b.runs) : b.kind))).toEqual(["image", ""]);
  });

  it("that is wider than it is as large in a Word file as one sees it", async () => {
    const { doc, cell } = withTable();
    const small = run(doc, insertImageInCell(PNG, 90, 30), cell, 0);
    Object.assign(pictureOf(small), { widthPx: 480, heightPx: 160 });
    const [, cx, cy] = /<wp:extent cx="(\d+)" cy="(\d+)"/.exec(await xml(small, { [PNG]: Uint8Array.from(atob(PNG.split(",")[1]!), (c) => c.charCodeAt(0)) }))!;
    expect(Math.abs(Number(cx) / 9525 - cellRoomPx(doc, cell)!)).toBeLessThan(1);
    expect(Math.abs(Number(cx) / Number(cy) - 3)).toBeLessThan(0.01);
  });
});

it("keeps the text of what is typed beside a link", () => {
  const doc = written();
  expect(textOfRuns((run(doc, insertText("!"), doc.blocks[0]!.id, 15).blocks[0] as Paragraph).runs)).toBe("Write to office!");
});
