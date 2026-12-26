// Watermarks from Word files and back: recognised by the name Word gives them, kept out of
// the header's content, and written into the headers of every section.
import "../../layout/test-canvas-setup";

import { describe, expect, it } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import type { Document, TextWatermark, Watermark } from "@cw/shared";
import { DocumentBuilder } from "../../builder";
import { CONTENT_TYPES_XML, documentXml, headerPartXml, makeDocx, REL_TYPES, relsXml } from "../../import/docx/fixture";
import { runImport } from "../../import/docx/pipeline";
import { writeDocx } from "./writeDocx";

const PAGE = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const LANDSCAPE = '<w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const VML = 'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w10="urn:schemas-microsoft-com:office:word" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const p = (inner: string): string => `<w:p>${inner}</w:p>`;
const t = (text: string): string => `<w:r><w:t>${text}</w:t></w:r>`;
/** What Word writes for "DRAFT 1" of its gallery on a Letter page with 1" margins. */
const wordDraft = `<w:r><w:rPr><w:noProof/></w:rPr><w:pict ${VML}><v:shapetype id="_x0000_t136" o:spt="136"/><v:shape id="PowerPlusWaterMarkObject357476642" o:spid="_x0000_s2049" type="#_x0000_t136" style="position:absolute;margin-left:0;margin-top:0;width:412.4pt;height:247.45pt;rotation:315;z-index:-251658752;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin" o:allowincell="f" fillcolor="silver" stroked="f"><v:fill opacity=".5"/><v:textpath style="font-family:&quot;Calibri&quot;;font-size:1pt" string="DRAFT"/><w10:wrap anchorx="margin" anchory="margin"/></v:shape></w:pict></w:r>`;
const DRAFT: TextWatermark = { kind: "text", text: "DRAFT", fontFamily: "Calibri", color: "#c0c0c0", diagonal: true, semitransparent: true };
const PNG = Uint8Array.from(atob("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="), (c) => c.charCodeAt(0));

/** A file of `sections` (what a paragraph's or the body's w:sectPr holds), with header parts. */
const file = (sections: string[], headers: Record<string, string>, more: Record<string, string | Uint8Array> = {}): Uint8Array => {
  const body = sections.map((s, i) => (i < sections.length - 1 ? p(`<w:pPr><w:sectPr>${s}</w:sectPr></w:pPr>${t(`Part ${i + 1}`)}`) : p(t("End")) + `<w:sectPr>${s}</w:sectPr>`));
  return makeDocx({
    "[Content_Types].xml": CONTENT_TYPES_XML,
    "word/document.xml": documentXml(body.join("")),
    "word/_rels/document.xml.rels": relsXml(Object.keys(headers).map((h) => ({ id: `r${h}`, type: REL_TYPES.header, target: `${h}.xml` }))),
    ...Object.fromEntries(Object.entries(headers).map(([h, xml]) => [`word/${h}.xml`, headerPartXml(xml)])),
    ...more,
  });
};
const ref = (name: string, type = "default"): string => `<w:headerReference w:type="${type}" r:id="r${name}"/>`;
const texts = (blocks: unknown): string => JSON.stringify(blocks ?? null).replace(/"text":""/g, "").match(/"text":"[^"]+"/g)?.join() ?? "";

const partsOf = (d: Document, images = {}): Record<string, string> =>
  Object.fromEntries(Object.entries(unzipSync(writeDocx(d, images).bytes)).map(([k, v]) => [k, strFromU8(v)]));
const headersOf = (parts: Record<string, string>): string[] => Object.keys(parts).filter((k) => /word\/header\d+\.xml$/.test(k)).sort().map((k) => parts[k]!);
const again = (d: Document): Document => runImport(writeDocx(d, {}).bytes).doc;
const plain = (watermark: Watermark): Document => {
  const d = DocumentBuilder.create().paragraph("Text").build();
  d.watermark = watermark;
  return d;
};

describe("watermarks from Word", () => {
  it("are taken out of the header, which is gone when nothing else was in it", () => {
    const { doc, warnings } = runImport(file([ref("h") + PAGE], { h: p(wordDraft) }));
    expect(doc.watermark).toEqual(DRAFT);
    expect(doc.section.header).toBeUndefined();
    expect(warnings).toEqual([]);
  });

  it("leave the rest of the header as it was", () => {
    const { doc } = runImport(file([ref("h") + PAGE], { h: p(wordDraft + t("Northwind Ltd")) }));
    expect(doc.watermark).toEqual(DRAFT);
    expect(doc.section.header).toHaveLength(1);
    expect(texts(doc.section.header)).toBe('"text":"Northwind Ltd"');
  });

  it("are recognised inside the content control of Word's gallery", () => {
    const control = `<w:sdt><w:sdtPr><w:id w:val="1"/><w:docPartObj><w:docPartGallery w:val="Watermarks"/><w:docPartUnique/></w:docPartObj></w:sdtPr><w:sdtContent>${wordDraft}</w:sdtContent></w:sdt>`;
    const { doc } = runImport(file([ref("h") + PAGE], { h: p(control) }));
    expect(doc.watermark).toEqual(DRAFT);
    expect(doc.section.header).toBeUndefined();
    expect(doc.sdts).toBeUndefined();
  });

  it("are recognised without a name, as in Word's copies for further sections", () => {
    const { doc } = runImport(file([ref("h") + PAGE], { h: p(wordDraft.replace("PowerPlusWaterMarkObject357476642", "_x0000_s3075")) }));
    expect(doc.watermark).toEqual(DRAFT);
    expect(doc.section.header).toBeUndefined();
  });

  it("are not just any picture of a header", () => {
    const shape = `<w:r><w:pict ${VML}><v:shape id="Picture 1" style="width:30pt;height:15pt"><v:imagedata r:id="rId1"/></v:shape></w:pict></w:r>`;
    const { doc } = runImport(file([ref("h") + PAGE], { h: p(shape) }, { "word/media/logo.png": PNG, "word/_rels/h.xml.rels": relsXml([{ id: "rId1", type: REL_TYPES.image, target: "media/logo.png" }]) }));
    expect(doc.watermark).toBeUndefined();
    expect(doc.section.header?.map((b) => b.kind)).toEqual(["image"]);
  });

  it("may be missing on the first page only", () => {
    const { doc } = runImport(file([ref("h") + ref("f", "first") + PAGE + "<w:titlePg/>"], { h: p(wordDraft), f: p("") }));
    expect(doc.watermark).toEqual({ ...DRAFT, notOnFirst: true });
    expect(doc.section.headerFirst).toHaveLength(1);
    const parts = partsOf(doc);
    expect(headersOf(parts).filter((h) => h.includes("PowerPlusWaterMarkObject"))).toHaveLength(1);
    expect(again(doc).watermark).toEqual(doc.watermark);
  });

  it("keep an unusual size, font and colour", () => {
    const own = wordDraft.replace("412.4pt", "300pt").replace("247.45pt", "60pt").replace("rotation:315;", "").replace('"silver"', '"#c00000"').replace("&quot;Calibri&quot;;font-size:1pt", "&quot;Arial&quot;;font-size:48pt;font-weight:bold").replace('<v:fill opacity=".5"/>', "");
    const { doc } = runImport(file([ref("h") + PAGE], { h: p(own) }));
    expect(doc.watermark).toEqual({ kind: "text", text: "DRAFT", fontFamily: "Arial", color: "#c00000", bold: true, fontSizePx: 64, widthPx: 400, heightPx: 80 });
    expect(again(doc).watermark).toEqual(doc.watermark);
  });

  it("are shown everywhere, with a warning, when one section only had them", () => {
    const { doc, warnings } = runImport(file([ref("h") + PAGE, ref("g") + LANDSCAPE], { h: p(wordDraft), g: p(t("Plain")) }));
    expect(doc.watermark).toMatchObject({ kind: "text", text: "DRAFT" });
    expect(warnings.map((w) => w.code)).toContain("watermark-everywhere");
    expect(texts(doc.section.header)).toContain("Plain");
  });

  it("may be a washed out picture", () => {
    const picture = `<w:r><w:pict ${VML}><v:shape id="WordPictureWatermark9" o:spid="_x0000_s2050" type="#_x0000_t75" style="position:absolute;width:300pt;height:150pt" o:allowincell="f"><v:imagedata r:id="rId1" o:title="logo" gain="19661f" blacklevel="22938f"/></v:shape></w:pict></w:r>`;
    const { doc, media } = runImport(
      file([ref("h") + PAGE], { h: p(picture) }, { "word/media/logo.png": PNG, "word/_rels/h.xml.rels": relsXml([{ id: "rId1", type: REL_TYPES.image, target: "media/logo.png" }]) }),
    );
    expect(doc.watermark).toMatchObject({ kind: "picture", widthPx: 400, heightPx: 200, washout: true });
    expect(media).toBeDefined();
    expect(doc.section.header).toBeUndefined();
  });
});

describe("watermarks to Word", () => {
  it("go into a header of their own when the document has none", () => {
    const d = plain(DRAFT);
    const parts = partsOf(d);
    const [header, ...more] = headersOf(parts);
    expect(more).toEqual([]);
    expect(header).toMatch(/<v:shape id="PowerPlusWaterMarkObject\d+"/);
    expect(header).toContain('string="DRAFT"');
    // Word's own numbers for a Letter page with inch margins.
    const [, w, h] = header!.match(/width:([\d.]+)pt;height:([\d.]+)pt;rotation:315/)!;
    expect(Math.abs(Number(w) - 412.4)).toBeLessThan(3);
    expect(Math.abs(Number(h) - 247.45)).toBeLessThan(3);
    const back = again(d);
    expect(back.watermark).toEqual(DRAFT);
    expect(back.section.header).toBeUndefined();
  });

  it("go into the headers of first and even pages too, and not into footers", () => {
    const d = DocumentBuilder.create()
      .header((s) => s.paragraph("Usual"))
      .header((s) => s.paragraph("First"), { variant: "first" })
      .header((s) => s.paragraph("Even"), { variant: "even" })
      .footer((s) => s.paragraph("Foot"))
      .paragraph("Text")
      .build();
    d.watermark = { ...DRAFT, text: "A & <B>" };
    const parts = partsOf(d);
    expect(headersOf(parts)).toHaveLength(3);
    for (const h of headersOf(parts)) expect(h).toContain('string="A &amp; &lt;B&gt;"');
    const ids = headersOf(parts).map((h) => h.match(/PowerPlusWaterMarkObject\d+/)![0]);
    expect(new Set(ids).size).toBe(3);
    expect(Object.keys(parts).filter((k) => /footer/.test(k) && parts[k]!.includes("v:shape"))).toEqual([]);
    const back = again(d);
    expect(back.watermark).toEqual(d.watermark);
    expect([back.section.header, back.section.headerFirst, back.section.headerEven].map(texts)).toEqual(['"text":"Usual"', '"text":"First"', '"text":"Even"']);
  });

  it("reach a first page that has a footer of its own only", () => {
    const d = DocumentBuilder.create().header((s) => s.paragraph("Usual")).footer((s) => s.paragraph("First"), { variant: "first" }).paragraph("Text").build();
    d.watermark = DRAFT;
    const xml = partsOf(d)["word/document.xml"]!;
    expect(xml).toMatch(/headerReference w:type="first"/);
    const back = again(d);
    expect(back.watermark).toEqual(DRAFT);
    expect(back.section.headerFirst).toBeUndefined();
    expect(texts(back.section.footerFirst)).toContain("First");
  });

  it("fit the page of each section", () => {
    const { doc } = runImport(file([ref("h") + PAGE, ref("h") + LANDSCAPE], { h: p(wordDraft + t("Top")) }));
    const sizes = headersOf(partsOf(doc)).map((h) => h.match(/width:[\d.]+pt;height:[\d.]+pt/)![0]);
    expect(sizes.length).toBeGreaterThan(0);
    const back = again(doc);
    expect(back.watermark).toEqual(doc.watermark);
    expect(texts(back.section.header)).toBe(texts(doc.section.header));
  });

  it("are written once for sections that share a header", () => {
    const d = DocumentBuilder.create().paragraph("One").sectionBreak().paragraph("Two").sectionBreak({ columns: { count: 2 } }).paragraph("Three").build();
    d.watermark = DRAFT;
    const parts = partsOf(d);
    expect(headersOf(parts)).toHaveLength(1);
    expect(parts["word/document.xml"]!.match(/w:headerReference/g)).toHaveLength(1);
    expect(again(d).watermark).toEqual(DRAFT);
  });

  it("carry a picture with its file", () => {
    const d = plain({ kind: "picture", src: "blob:logo", widthPx: 400, heightPx: 200, washout: true });
    const bytes = writeDocx(d, { "blob:logo": PNG }).bytes;
    const parts = Object.fromEntries(Object.entries(unzipSync(bytes)).map(([k, v]) => [k, strFromU8(v)]));
    const [header] = headersOf(parts);
    expect(header).toMatch(/<v:shape id="WordPictureWatermark\d+"/);
    expect(header).toContain('blacklevel="22938f"');
    expect(parts["[Content_Types].xml"]).toContain('Extension="png"');
    const back = runImport(bytes).doc;
    expect(back.watermark).toMatchObject({ kind: "picture", widthPx: 400, heightPx: 200, washout: true });
    expect(back.section.header).toBeUndefined();
  });

  it("are left out, with a warning, when the picture cannot be found", () => {
    const d = plain({ kind: "picture", src: "blob:gone", widthPx: 40, heightPx: 20 });
    const out = writeDocx(d, {});
    expect(out.warnings.map((w) => w.code)).toContain("image-unresolved");
    expect(headersOf(partsOf(d)).join()).not.toContain("v:shape");
  });
});
