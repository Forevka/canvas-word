// Objects of other programs, such as formulas of MathType: a box here, and the same object in
// the file that is saved.
import "../../layout/test-canvas-setup";
import { strFromU8, unzipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { applyEdit, applyOps, applyReviewOp, bakeReview, blankDocument, definitionOps, emptyReview, mathToPlainText, mergeDocuments, soundDocument, withoutLeftovers, type Document, type Op, type Paragraph, type Run } from "@cw/shared";
import { deleteBackward } from "../../editor/commands";
import { runExport } from "../../export/pipeline";
import { documentToHtml } from "../../export/text/html";
import { equationBox } from "../../layout/math/equationLayout";
import { intercept } from "../../review/intercept";
import { runExport as exportReviewed } from "../../review/ooxml/exportReview";
import { runImport as runReviewedImport } from "../../review/ooxml/importReview";
import { settle } from "../../review/ooxml/word";
import { documentXml, headerPartXml, makeDocx, REL_TYPES, relsXml } from "./fixture";
import { runImport } from "./pipeline";

const OLE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject";
const NS = 'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"';
const TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="wmf" ContentType="image/x-wmf"/><Default Extension="bin" ContentType="application/vnd.openxmlformats-officedocument.oleObject"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`;
const wmf = (n: number): Uint8Array => Uint8Array.from({ length: 80 }, (_, i) => [0xd7, 0xcd, 0xc6, 0x9a][i] ?? (i * n) % 251);
const ole = (n: number): Uint8Array => Uint8Array.from({ length: 300 }, (_, i) => [0xd0, 0xcf, 0x11, 0xe0][i] ?? (i * n) % 253);

const FRAME = '<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" path="m,l" filled="f" stroked="f"/>';
const object = (n: number, { program = "Equation.DSMT4", inside = "" } = {}): string =>
  `<w:object w:dxaOrig="960" w:dyaOrig="620">${n === 1 ? FRAME : ""}<v:shape id="_x0000_i102${n}" type="#_x0000_t75" style="width:48pt;height:30.75pt" o:ole=""><v:imagedata r:id="rId${n}0" o:title=""/>${inside}</v:shape><o:OLEObject Type="Embed" ProgID="${program}" ShapeID="_x0000_i102${n}" DrawAspect="Content" ObjectID="_149951258${n}" r:id="rId${n}1"/></w:object>`;
const r = (inside: string, rPr = ""): string => `<w:r>${rPr && `<w:rPr>${rPr}</w:rPr>`}${inside}</w:r>`;
const t = (s: string): string => r(`<w:t xml:space="preserve">${s}</w:t>`);
const p = (...inside: string[]): string => `<w:p>${inside.join("")}</w:p>`;
const LOW = '<w:position w:val="-24"/>';

const rels = (more: { id: string; type: string; target: string }[] = [], without = ""): string =>
  relsXml([...[1, 2].flatMap((n) => [{ id: `rId${n}0`, type: REL_TYPES.image, target: `media/image${n}.wmf` }, { id: `rId${n}1`, type: OLE, target: `embeddings/oleObject${n}.bin` }]), ...more].filter((x) => x.target !== without));
const file = (body: string, { header = "", without = "" } = {}): Uint8Array => makeDocx({
  "[Content_Types].xml": TYPES,
  "word/document.xml": documentXml(body + (header ? '<w:sectPr><w:headerReference w:type="default" r:id="rId99"/></w:sectPr>' : "")).replace("<w:document ", `<w:document ${NS} `),
  "word/_rels/document.xml.rels": rels(header ? [{ id: "rId99", type: REL_TYPES.header, target: "header1.xml" }] : [], without),
  ...(header ? { "word/header1.xml": headerPartXml(header).replace("<w:hdr ", `<w:hdr ${NS} `), "word/_rels/header1.xml.rels": rels() } : {}),
  "word/media/image1.wmf": wmf(3), "word/media/image2.wmf": wmf(5), "word/embeddings/oleObject1.bin": ole(7), "word/embeddings/oleObject2.bin": ole(11),
});
const read = (docx: Uint8Array, review = false) => {
  const { doc, warnings, review: found } = runImport(docx, undefined, { collectMediaBytes: true, ...(review ? { review: true } : {}) } as Parameters<typeof runImport>[2]);
  return { doc, review: found, codes: warnings.map((w) => w.code) };
};
/** What stands in the document, with what each object in it leads to. */
const found = (docx: Uint8Array, part = "document") => {
  const z = unzipSync(docx);
  const xml = strFromU8(z[`word/${part}.xml`]!);
  const targets = new Map([...strFromU8(z[`word/_rels/${part}.xml.rels`]!).matchAll(/<Relationship [^>]*>/g)].map(([x]) => [/ Id="([^"]*)"/.exec(x)![1]!, / Target="\/?([^"]*)"/.exec(x)![1]!]));
  const at = (id: string): Uint8Array | undefined => z[targets.get(id)!] ?? z[`word/${targets.get(id)}`];
  const objects = [...xml.matchAll(/<w:object\b.*?<\/w:object>/gs)].map(([x]) => ({ picture: at(/<v:imagedata r:id="([^"]*)"/.exec(x)![1]!), data: at(/<o:OLEObject [^>]*r:id="([^"]*)"/.exec(x)![1]!), shape: /<v:shape id="([^"]*)"/.exec(x)![1], ofShape: /ShapeID="([^"]*)"/.exec(x)![1] }));
  return { xml, objects };
};
const save = async (doc: Document) => {
  const { bytes, warnings } = await runExport(doc, "docx", {});
  return { bytes, codes: warnings.map((w) => w.code), ...found(bytes) };
};
const para = (doc: Document, i = 0): Paragraph => doc.blocks[i] as Paragraph;
const shown = (runs: Run[]): string => runs.map((x) => (x.style.equation ? `[${mathToPlainText(x.style.equation.root)}]` : x.text)).join("");
const both = p(t("Let "), r(object(1), LOW), t(" be, and "), r(object(2)), t("."));
const [ONE, TWO] = [{ picture: wmf(3), data: ole(7) }, { picture: wmf(5), data: ole(11) }];

describe("an object of another program", () => {
  it("stays in the line and is the same in the file that is saved, again and again", async () => {
    let docx = file(both);
    for (let i = 0; i < 3; i++) {
      const { doc, codes } = read(docx);
      expect(doc.blocks).toHaveLength(1);
      expect(shown(para(doc).runs)).toBe("Let [Formula (MathType)] be, and [Formula (MathType)].");
      expect(codes).toEqual(["embedded-kept"]);
      const [a, b] = para(doc).runs.flatMap((x) => x.style.equation?.object ?? []);
      expect(a).toMatchObject({ widthPx: 64, heightPx: 41, raisePx: -16 });
      expect(b!.raisePx).toBeUndefined();
      expect(soundDocument(doc)).toBe(doc);
      const saved = await save(doc);
      expect(saved.codes).toEqual([]);
      expect(saved.objects).toMatchObject([ONE, TWO]);
      expect(saved.xml.match(/<v:shapetype /g)).toHaveLength(1);
      expect(saved.xml.match(/<w:position w:val="-24"\/>/g)).toHaveLength(1);
      docx = saved.bytes;
    }
  });

  it("has the frame that all of them share also when the first is gone", async () => {
    const { doc } = read(file(both));
    const { doc: without } = applyEdit(doc, { type: "deleteRange", blockId: para(doc).id, start: 4, end: 5 });
    const saved = await save(without);
    expect(saved.objects).toMatchObject([TWO]);
    expect(saved.xml.indexOf('<v:shapetype id="_x0000_t75"')).toBeGreaterThan(saved.xml.indexOf("<w:object "));
  });

  it("can be there twice, each with a shape of its own", async () => {
    const { doc } = read(file(both));
    const copy = para(doc).runs.find((x) => x.style.equation)!;
    const { doc: twice } = applyEdit(doc, { type: "insertRuns", at: { blockId: para(doc).id, offset: 0 }, runs: [copy] });
    const { objects } = await save(twice);
    expect(objects).toMatchObject([ONE, ONE, TWO]);
    expect(new Set(objects.map((o) => o.shape)).size).toBe(3);
    for (const o of objects) expect(o.ofShape).toBe(o.shape);
  });

  it("is kept in a header, and in a table", async () => {
    const { doc } = read(file(`<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${p(r(object(1)))}</w:tc></w:tr></w:tbl>${p(t("x"))}`, { header: p(r(object(2))) }));
    const { bytes, objects } = await save(doc);
    expect(objects).toMatchObject([ONE]);
    const header = Object.keys(unzipSync(bytes)).find((x) => /^word\/header\d+\.xml$/.test(x) && strFromU8(unzipSync(bytes)[x]!).includes("<w:object"))!;
    expect(found(bytes, header.slice(5, -4)).objects).toMatchObject([TWO]);
  });

  it.each([["Excel.Sheet.12", "Table (Excel)"], ["Equation.3", "Formula (Equation Editor)"], ["ChemDraw.Document.6.0", "Formula (ChemDraw)"], ["Own.Thing.1", "Object (Own)"]])("says what it is: %s", (program, label) => {
    expect(shown(para(read(file(p(r(object(1, { program }))))).doc).runs)).toBe(`[${label}]`);
  });

  it("leaves its picture when it can't be kept itself, and says so", () => {
    const { doc, codes } = read(file(both, { without: "embeddings/oleObject1.bin" }));
    expect(codes).toContain("embedded-skipped");
    expect(doc.blocks.map((b) => b.kind)).toEqual(["paragraph", "image", "paragraph"]);
    expect(shown(para(doc, 2).runs)).toContain("[Formula (MathType)]");
  });

  it("has a box of its size, with what it is in it where there is room", () => {
    const { runs } = para(read(file(both)).doc);
    const eq = runs.find((x) => x.style.equation)!.style.equation!;
    const box = equationBox(eq, "serif", 16);
    expect([box.width, box.ascent, box.descent]).toEqual([64, 25, 16]);
    for (const g of box.glyphs) expect(g.y > -25 && g.y < 16 && g.x >= 0 && g.x < 64).toBe(true);
    const wide = equationBox({ ...eq, object: { ...eq.object!, widthPx: 300 } }, "serif", 16);
    expect(wide.glyphs.map((g) => g.text).join("").replace(/\s/g, "")).toBe("Formula(MathType)");
    expect(equationBox({ ...eq, object: { ...eq.object!, widthPx: 8 } }, "serif", 16).glyphs).toEqual([]);
  });

  it("is in the PDF, and in HTML its name", async () => {
    const { doc } = read(file(both));
    expect((await runExport(doc, "pdf", {})).bytes.length).toBeGreaterThan(500);
    expect(documentToHtml(doc, { title: "T" })).toContain("Formula (MathType)");
  });

  it("goes along when documents are put together", async () => {
    const { doc } = read(file(p(r(object(1)))));
    const { doc: other } = read(file(p(r(object(2)))));
    const merged = mergeDocuments(mergeDocuments(blankDocument(), doc).doc, other).doc;
    expect((await save(merged)).objects).toMatchObject([ONE, TWO]);
  });

  const BY = 'w:id="7" w:author="Ann" w:date="2026-03-01T10:00:00Z"';
  const body = p(t("Let "), `<w:del ${BY}>${r(object(1), LOW)}</w:del>`, `<w:ins ${BY}>${r(object(2))}</w:ins>`, t(" be."));
  it("that came or went with changes tracked is a suggestion, and is one again in Word", async () => {
    const { doc, review } = runReviewedImport(file(body), undefined, { tracked: true, collectMediaBytes: true });
    expect(shown(para(doc).runs)).toBe("Let [Formula (MathType)][Formula (MathType)] be.");
    expect(review!.suggestions.map((s) => s.kind).sort()).toEqual(["delete", "insert"]);
    const { bytes, warnings } = await exportReviewed(doc, "docx", {}, undefined, undefined, review);
    expect(warnings).toEqual([]);
    const { xml, objects } = found(bytes);
    expect(objects).toMatchObject([ONE, TWO]);
    expect(xml).not.toContain("cwWent");
    expect(xml).toMatch(/<w:del [^>]*>(?:(?!<\/w:del>).)*<w:object/s);
    expect(xml).toMatch(/<w:ins [^>]*>(?:(?!<\/w:ins>).)*<w:object/s);
    for (const [how, left] of [["accept", TWO], ["reject", ONE]] as const) {
      expect(found(settle(bytes, how)).objects, how).toMatchObject([left]);
      expect((await save(bakeReview(doc, review!, how))).objects, how).toMatchObject([left]);
    }
  });

  it("that came or went with the field that Word has around it is a suggestion too, without a warning", async () => {
    const mark = (type: string): string => r(`<w:fldChar w:fldCharType="${type}"/>`);
    const embed = (n: number): string => mark("begin") + r(`<w:instrText xml:space="preserve"> EMBED Equation.DSMT4 </w:instrText>`) + mark("separate") + r(object(n)) + mark("end");
    const { doc, review, warnings } = runReviewedImport(file(p(t("Let "), `<w:del ${BY}>${embed(1)}</w:del>`, `<w:ins ${BY}>${embed(2)}</w:ins>`, t(" be."))), undefined, { tracked: true, collectMediaBytes: true });
    expect(warnings.map((x) => x.code)).toEqual(["embedded-kept"]);
    expect(review!.suggestions.map((s) => s.kind).sort()).toEqual(["delete", "insert"]);
    const { bytes } = await exportReviewed(doc, "docx", {}, undefined, undefined, review);
    expect(found(settle(bytes, "accept")).objects).toMatchObject([TWO]);
    expect(found(settle(bytes, "reject")).objects).toMatchObject([ONE]);
  });

  it("that was deleted and can't be kept doesn't leave its picture", async () => {
    const { doc, review, warnings } = runReviewedImport(file(body, { without: "embeddings/oleObject1.bin" }), undefined, { tracked: true, collectMediaBytes: true });
    expect(warnings.map((x) => x.code)).toContain("embedded-skipped");
    expect(doc.blocks.map((b) => b.kind)).toEqual(["paragraph"]);
    expect(shown(para(doc).runs)).toBe("Let [Formula (MathType)] be.");
    expect(review!.suggestions.map((s) => s.kind)).toEqual(["insert"]);
    const { bytes } = await exportReviewed(doc, "docx", {}, undefined, undefined, review);
    expect(found(bytes).objects).toMatchObject([TWO]);
    expect(found(bytes).xml).not.toContain("cwWent");
  });

  it("can be deleted here as a suggestion", async () => {
    const { doc } = read(file(both));
    const { id } = para(doc);
    const edit = deleteBackward()({ doc, selection: { anchor: { blockId: id, offset: 4 }, focus: { blockId: id, offset: 5 } } } as never)!;
    const { core, reviewOps } = intercept(edit, emptyReview("d"), doc, { id: "ann", firstName: "Ann", lastName: "" }, 1)!;
    const review = reviewOps.reduce((l, op) => applyReviewOp(l, op).layer, emptyReview("d"));
    const { bytes, warnings } = await exportReviewed(applyOps(doc, core.ops), "docx", {}, undefined, undefined, review);
    expect(warnings).toEqual([]);
    expect(found(settle(bytes, "reject")).objects).toMatchObject([ONE, TWO]);
    expect(found(settle(bytes, "accept")).objects).toMatchObject([TWO]);
  });

  it("is sent again with an undo only when nobody has it any more", () => {
    const { doc } = read(file(both));
    const del: Op = { type: "deleteRange", blockId: para(doc).id, start: 4, end: 5 };
    const { doc: without, inverse } = applyEdit(doc, del);
    const { objectRef } = para(doc).runs.find((x) => x.style.equation)!.style.equation!.object!;
    expect(withoutLeftovers(doc).sdts).toEqual(doc.sdts);
    expect(Object.keys(withoutLeftovers(without).sdts!)).toHaveLength(1);
    expect(definitionOps(without, [inverse])).toEqual([{ type: "setSdtProps", id: objectRef, props: doc.sdts![objectRef] }]);
    expect(definitionOps(doc, [del])).toEqual([]);
    expect(JSON.stringify(para(doc)).length).toBeLessThan(2500); // what an edit of the paragraph carries
  });
});
