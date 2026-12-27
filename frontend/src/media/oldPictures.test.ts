// Pictures that only Word can show: a box here, and the same picture in the file that is saved.
import "../layout/test-canvas-setup";
import { gzipSync, strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import type { Document, ImageBlock } from "@cw/shared";
import { runExport } from "../export/pipeline";
import { documentToHtml } from "../export/text/html";
import { CONTENT_TYPES_XML, documentXml, drawingXml, headerPartXml, makeDocx, PNG_1PX, REL_TYPES, relsXml } from "../import/docx/fixture";
import { runImport } from "../import/docx/pipeline";
import { oldPicture } from "./oldPictures";

const bytes = (start: number[], more: Record<number, number[]> = {}): Uint8Array => {
  const b = Uint8Array.from({ length: 200 }, (_, i) => (i * 7) % 251);
  b.set(start);
  for (const [at, x] of Object.entries(more)) b.set(x, Number(at));
  return b;
};
const EMF = bytes([1, 0, 0, 0], { 40: [0x20, 0x45, 0x4d, 0x46] });
const WMF = bytes([0xd7, 0xcd, 0xc6, 0x9a]);
const KINDS: [string, string, string, Uint8Array][] = [
  ["Picture (EMF)", "emf", "image/x-emf", EMF],
  ["Picture (WMF)", "wmf", "image/x-wmf", WMF],
  ["Picture (WMF)", "wmf", "image/x-wmf", bytes([1, 0, 9, 0, 0, 3])],
  ["Picture (TIFF)", "tiff", "image/tiff", bytes([0x49, 0x49, 0x2a, 0])],
  ["Picture (TIFF)", "tiff", "image/tiff", bytes([0x4d, 0x4d, 0, 0x2a])],
  ["Picture (JPEG XR)", "wdp", "image/vnd.ms-photo", bytes([0x49, 0x49, 0xbc, 1])],
  ["Picture (EMF)", "emz", "image/x-emz", gzipSync(EMF)],
  ["Picture (WMF)", "wmz", "image/x-wmz", gzipSync(WMF)],
];

const t = (s: string): string => `<w:r><w:t>${s}</w:t></w:r>`;
const p = (s: string): string => `<w:p>${s}</w:p>`;
const inLine = p(t("before") + `<w:r>${drawingXml("rId10", 914400, 457200)}</w:r>` + t("after"));
const floating = p(`<w:r><w:drawing><wp:anchor simplePos="0" relativeHeight="3" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:align>right</wp:align></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="914400" cy="457200"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="4" name="P"/>${drawingXml("rId10", 914400, 457200).match(/<a:graphic[ >].*<\/a:graphic>/s)![0]}</wp:anchor></w:drawing></w:r>` + t("text beside it"));
const vml = p(`<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:72pt;height:36pt"><v:imagedata r:id="rId10"/></v:shape></w:pict></w:r>`);
const file = (body: string, picture: Uint8Array, name: string, header = ""): Uint8Array => makeDocx({
  "[Content_Types].xml": CONTENT_TYPES_XML,
  "word/document.xml": documentXml(body + (header ? `<w:sectPr><w:headerReference w:type="default" r:id="rId11"/></w:sectPr>` : "")),
  "word/_rels/document.xml.rels": relsXml([{ id: "rId10", type: REL_TYPES.image, target: `media/${name}` }, ...(header ? [{ id: "rId11", type: REL_TYPES.header, target: "header1.xml" }] : [])]),
  ...(header ? { "word/header1.xml": headerPartXml(header), "word/_rels/header1.xml.rels": relsXml([{ id: "rId10", type: REL_TYPES.image, target: `media/${name}` }]) } : {}),
  [`word/media/${name}`]: picture,
});
const read = (docx: Uint8Array) => {
  const { doc, media, warnings } = runImport(docx, undefined, { collectMediaBytes: true });
  return { doc, images: Object.fromEntries(media.map((m) => [m.src, m.bytes])), mimes: media.map((m) => m.mime), codes: warnings.map((w) => w.code) };
};
const pictures = (doc: Document): ImageBlock[] => [...doc.blocks, ...(doc.section.header ?? [])].filter((b): b is ImageBlock => b.kind === "image");

describe("a picture that no browser shows", () => {
  it("is known by what it begins with", () => {
    for (const [label, ext, contentType, b] of KINDS) expect(oldPicture(b)).toEqual({ label, ext, contentType });
    for (const b of [PNG_1PX, new Uint8Array(0), gzipSync(PNG_1PX), bytes([1, 0, 0, 0]), bytes([0xff, 0xd8]), new TextEncoder().encode("<svg/>")]) expect(oldPicture(b)).toBeUndefined();
  });

  it.each(KINDS)("%s (.%s) is the same in the file that is saved, again and again", async (_label, ext, contentType, b) => {
    let docx = file(inLine, b, `image1.${ext}`);
    for (let i = 0; i < 3; i++) {
      const { doc, images, mimes, codes } = read(docx);
      expect(doc.blocks.map((x) => x.kind)).toEqual(["paragraph", "image", "paragraph"]);
      expect([pictures(doc)[0]!.widthPx, pictures(doc)[0]!.heightPx, mimes, codes]).toEqual([96, 48, [contentType], ["media-kept"]]);
      const saved = await runExport(doc, "docx", images);
      expect(saved.warnings).toEqual([]);
      const parts = unzipSync(saved.bytes);
      const path = Object.keys(parts).find((x) => x.startsWith("word/media/"))!;
      expect(path.endsWith(`.${ext}`)).toBe(true);
      expect(parts[path]).toEqual(b);
      expect(strFromU8(parts["[Content_Types].xml"]!)).toContain(`Extension="${ext}" ContentType="${contentType}"`);
      docx = saved.bytes;
    }
  });

  it.each([["beside the text", floating, ""], ["of Word's older kind", vml, ""], ["in a header", p(t("body")), inLine], ["that is called .png", inLine, "", "image1.png"]])("is kept %s", async (_what, body, header, name = "image1.emf") => {
    const first = read(file(body, EMF, name, header));
    const again = read((await runExport(first.doc, "docx", first.images)).bytes);
    const what = ({ id: _id, src: _src, ...rest }: ImageBlock): object => rest;
    expect(pictures(again.doc).map((x) => again.images[x.src])).toEqual([EMF]);
    expect(pictures(again.doc).map(what)).toEqual(pictures(first.doc).map(what));
  });

  it("has a box with its kind in the PDF, and in HTML its text", async () => {
    const { doc, images } = read(file(inLine, EMF, "image1.emf"));
    const pdf = await runExport(doc, "pdf", images);
    expect(pdf.warnings.map((w) => w.code)).toEqual(["image-format-unsupported"]);
    const plain = await runExport({ ...doc, blocks: doc.blocks.map((b) => (b.kind === "image" ? { ...b, src: "none" } : b)) }, "pdf", {});
    expect(pdf.bytes.length).toBeGreaterThan(plain.bytes.length + 50);
    expect(documentToHtml(doc, { title: "T", images })).toContain("<p>[Picture (EMF)]</p>");
  });
});
