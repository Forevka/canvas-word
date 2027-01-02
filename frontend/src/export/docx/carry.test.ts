import { mergeDocuments, blankDocument, CARRIED_OBJECT, DEFAULT_CHAR_STYLE, resolveStyle, type CarriedObject, type CustomBlock, type Document, type Paragraph } from "@cw/shared";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { CORPUS } from "../../fidelity/corpus";
import { drawingXml, makeDocx, PNG_1PX, REL_TYPES, relsXml, documentXml, CONTENT_TYPES_XML, simpleDocx, styledDocx, stylesPartXml } from "../../import/docx/fixture";
import { runImport } from "../../import/docx/pipeline";
import { runExport } from "../pipeline";
import { isWellFormed } from "./carry";

const open = (name: string): ReturnType<typeof runImport> => runImport(CORPUS[Object.keys(CORPUS).find((k) => k.startsWith(name))!]!(), undefined, { collectMediaBytes: true });
const save = async (doc: Document): Promise<{ files: Record<string, Uint8Array>; text: (f: string) => string; warnings: string[] }> => {
  const res = await runExport(doc, "docx");
  const files = unzipSync(res.bytes);
  return { files, text: (f) => strFromU8(files[f] ?? new Uint8Array()), warnings: res.warnings.map((w) => w.code) };
};
const isObject = (b: Document["blocks"][number]): b is CustomBlock => b.kind === "custom" && b.customType === CARRIED_OBJECT;

describe("what the editor doesn't understand", () => {
  it("a chart is a labelled box here, and a chart again in Word, with its numbers", async () => {
    const { doc, warnings } = open("figures");
    const chart = doc.blocks.find(isObject)!;
    expect(chart.data).toMatchObject({ label: "Chart", alt: "Sales rise every year", widthPx: 576, heightPx: 336 });
    expect(warnings.map((w) => w.code)).toContain("object-kept");
    const { files, text } = await save(doc);
    expect(Object.keys(files)).toEqual(expect.arrayContaining(["word/charts/chart1.xml", "word/charts/_rels/chart1.xml.rels", "word/embeddings/Sheet1.xlsx"]));
    expect(text("[Content_Types].xml")).toContain('PartName="/word/embeddings/Sheet1.xlsx"');
    // Its indent isn't known here: that of its style stays, and isn't taken for none.
    expect(text("word/document.xml").split("<w:p>").find((x) => x.includes("<c:chart "))).not.toContain("<w:ind");
    // The reference in the text leads to the part.
    const id = /<c:chart [^>]*r:id="([^"]+)"/.exec(text("word/document.xml"))![1]!;
    expect(text("word/_rels/document.xml.rels")).toMatch(new RegExp(`Id="${id}"[^>]*Target="/word/charts/chart1.xml"`));
    // And a copy of it gets parts of its own.
    const twice = await save({ ...doc, blocks: [...doc.blocks, { ...chart, id: "copy", data: structuredClone(chart.data) }] });
    expect(Object.keys(twice.files).filter((f) => /charts\/chart\w*\.xml$/.test(f))).toHaveLength(2);
  });

  it("different headers on even pages apply, and are written so that Word knows them", async () => {
    const { doc } = open("report");
    expect(JSON.stringify(doc.section.headerEven)).toContain("Even pages");
    expect((await save(doc)).text("word/settings.xml")).toContain("<w:evenAndOddHeaders/>");
  });

  it("a note shows its number", async () => {
    expect((await save(open("report").doc)).text("word/footnotes.xml")).toMatch(/<w:footnoteRef\/><\/w:r><w:r>/);
  });

  it("Arabic and Hebrew text is bold when the rest is", async () => {
    const { doc } = open("text");
    expect((await save(doc)).text("word/document.xml")).toContain('<w:b w:val="1"/><w:bCs w:val="1"/>');
  });

  it("a chart whose prefix is declared for the whole document is kept too", async () => {
    const files = unzipSync(CORPUS[Object.keys(CORPUS).find((k) => k.startsWith("figures"))!]!());
    let xml = strFromU8(files["word/document.xml"]!);
    const declared = / xmlns:c="[^"]*"/.exec(xml)![0];
    xml = xml.replaceAll(declared, "").replace("<w:document", `<w:document${declared}`);
    const { doc } = runImport(zipSync({ ...files, "word/document.xml": strToU8(xml) }));
    expect(doc.blocks.find(isObject)!.data).toMatchObject({ label: "Chart" });
    const out = (await save(doc)).text("word/document.xml");
    expect(out).toContain("<c:chart");
    expect(out.slice(0, out.indexOf("<c:chart"))).toContain(declared.trim());
  });

  it("every drawing has a number of its own, also a copied chart", async () => {
    const { doc, media } = open("figures");
    const chart = doc.blocks.find(isObject)!;
    const res = await runExport({ ...doc, blocks: [...doc.blocks, { ...chart, id: "copy" }] }, "docx", Object.fromEntries(media.map((m) => [m.src, m.bytes])));
    const xml = strFromU8(unzipSync(res.bytes)["word/document.xml"]!);
    const ids = [...xml.matchAll(/<wp:docPr\b[^>]*?\sid="(\d+)"/g)].map((m) => m[1]);
    expect(ids).toHaveLength(3);
    expect(new Set(ids).size).toBe(3);
  });

  it("a picture of the text doesn't replace one that belongs to a chart", async () => {
    const { doc, media } = open("figures");
    const chart = doc.blocks.find(isObject)!;
    const data = structuredClone(chart.data) as CarriedObject;
    const part = Object.values(data.parts)[0]!;
    part.parts = { ...part.parts, rIdPic: { path: "word/media/image1.png", contentType: "image/png", relType: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", base64: "AQIDBA==" } };
    const res = await runExport({ ...doc, blocks: [doc.blocks.find((b) => b.kind === "image")!, { ...chart, data }] }, "docx", Object.fromEntries(media.map((m) => [m.src, m.bytes])));
    const pictures = Object.entries(unzipSync(res.bytes)).filter(([f]) => f.startsWith("word/media/")).map(([, d]) => d.byteLength);
    expect(pictures).toHaveLength(2);
    expect(pictures).toContain(4);
  });

  it("the limit is for the whole file, and what is left out takes no room", () => {
    const files = unzipSync(CORPUS[Object.keys(CORPUS).find((k) => k.startsWith("form"))!]!());
    const big = strToU8(`<x>${"a".repeat(3_000_000)}</x>`);
    const { doc, warnings } = runImport(zipSync({ ...files, "docProps/app.xml": big }));
    expect(warnings.map((w) => w.code)).toContain("parts-dropped");
    expect(doc.parts!.map((p) => p.path)).toEqual(expect.arrayContaining(["docProps/core.xml", "customXml/item1.xml"]));
    expect(doc.parts!.map((p) => p.path)).not.toContain("docProps/app.xml");
  });

  it("survives putting another document at the end", () => {
    const { doc } = open("form");
    const both = mergeDocuments(doc, blankDocument()).doc;
    expect(both.parts).toEqual(doc.parts);
    expect(both.carried).toEqual(doc.carried);
    expect(both.stylesheet?.carried).toEqual(doc.stylesheet?.carried);

    // What the first document's pages had stays with them.
    const centred = { ...blankDocument().section, carried: { "w:vAlign": '<w:vAlign w:val="center"/>' } };
    const pages = mergeDocuments({ ...blankDocument(), section: centred }, blankDocument()).doc;
    expect(JSON.stringify(pages.blocks)).toContain("w:vAlign");
  });

  it("a page number to start from is written once", async () => {
    const section = { ...blankDocument().section, pageNumberStart: 3, carried: { "w:pgNumType": '<w:pgNumType w:fmt="lowerRoman" w:start="9"/>' } };
    expect((await save({ ...blankDocument(), section })).text("word/document.xml")).toContain('<w:pgNumType w:start="3" w:fmt="lowerRoman"/>');
  });

  it("text that is made visible, or loses its shading, against its style stays so", async () => {
    const files = unzipSync(CORPUS[Object.keys(CORPUS).find((k) => k.startsWith("text"))!]!());
    const xml = strFromU8(files["word/document.xml"]!).replace("<w:body>", '<w:body><w:p><w:r><w:rPr><w:vanish w:val="0"/><w:shd w:val="clear" w:color="auto" w:fill="auto"/></w:rPr><w:t>seen</w:t></w:r></w:p>');
    const { doc } = runImport(zipSync({ ...files, "word/document.xml": strToU8(xml) }));
    const first = doc.blocks[0]!;
    expect(first.kind === "paragraph" && first.runs[0]!.style).toMatchObject({ hidden: false, highlightCleared: true });
    const run = /<w:r>(?:(?!<\/w:r>).)*seen/s.exec((await save(doc)).text("word/document.xml"))![0];
    expect(run).toContain('<w:vanish w:val="0"/>');
    expect(run).toMatch(/<w:shd [^>]*w:fill="auto"/);
  });

  it("follows a paragraph that is edited, but only where it makes sense", async () => {
    const { doc } = open("brochure");
    const framed = doc.blocks.find((b) => b.kind === "paragraph" && b.style.carried)!;
    expect(framed.kind === "paragraph" && framed.style.carried).toEqual({ "w:framePr": expect.stringContaining('w:dropCap="drop"') });
  });
});

describe("what is linked in Word", () => {
  const run = (inner: string): string => `<w:r>${inner}</w:r>`;
  const text = (t: string): string => run(`<w:t>${t}</w:t>`);
  const begin = (instruction: string): string => run('<w:fldChar w:fldCharType="begin"/>') + run(`<w:instrText xml:space="preserve">${instruction}</w:instrText>`) + run('<w:fldChar w:fldCharType="separate"/>');
  const END = run('<w:fldChar w:fldCharType="end"/>');
  const table = (cell: string): string => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${cell}</w:tc></w:tr></w:tbl>`;
  const SHEET = ' LINK Excel.Sheet.12 "C:\\\\sales\\\\2026.xlsx" "Q1!R1C1:R4C3" \\a \\f 5 \\h ';
  /** The text, tables and field marks of a file, in their order. */
  const inShort = (bytes: Uint8Array): string => {
    const said = strFromU8(unzipSync(bytes)["word/document.xml"]!).matchAll(/<(\/?w:tbl|\/?w:p)[ >]|fldCharType="(\w+)"|<w:(?:t|instrText)(?: [^>]*)?>([^<]*)|<(w:drawing)>/g);
    return [...said].map(([, tag, mark, t, picture]) => (tag ?? picture)?.replace("w:", "").replace("/p", ";") ?? mark ?? t).join("|");
  };
  const thrice = async (file: Uint8Array): Promise<void> => {
    let bytes = file;
    for (let i = 0; i < 3; i++) {
      const { doc, media } = runImport(bytes, undefined, { collectMediaBytes: true });
      const res = await runExport(doc, "docx", Object.fromEntries(media.map((m) => [m.src, m.bytes])));
      expect(res.warnings).toEqual([]);
      bytes = res.bytes;
      expect(inShort(bytes)).toBe(inShort(file));
    }
  };

  it("is linked still after opening and saving three times", async () => {
    const linked = (instruction: string): string => `<w:p>${begin(instruction)}</w:p>${table(`<w:p>${text("12")}</w:p>`)}<w:p>${END}</w:p>`;
    await thrice(simpleDocx(`<w:p>${text("before")}</w:p>${linked(SHEET)}<w:p>${text("after")}</w:p>`));
    await thrice(simpleDocx(`<w:p>${begin(SHEET)}</w:p>${table(`<w:p>${text("12")}</w:p>`)}<w:p>${END}${text("after")}</w:p>`));
    await thrice(simpleDocx(table(linked(SHEET))));
    await thrice(simpleDocx(linked(' DATABASE \\d "C:\\\\a.mdb" ')));
    await thrice(simpleDocx(linked(" MYTABLE sales ")));
    await thrice(simpleDocx(`<w:p>${text("a ")}${begin(' INCLUDETEXT "C:\\\\a.docx" ')}${text("one")}${END}${text(" b")}</w:p><w:p>${begin(' INCLUDETEXT "C:\\\\b.docx" ')}${text("two")}</w:p><w:p>${text("three")}${END}</w:p>`));
  });

  it("has its picture, linked if that is on the computer", async () => {
    const picture = (instruction: string): Uint8Array => makeDocx({
      "[Content_Types].xml": CONTENT_TYPES_XML, "word/media/a.png": PNG_1PX, "word/document.xml": documentXml(`<w:p>${begin(instruction)}${run(drawingXml("rId1", 9525, 9525))}${END}</w:p><w:p>${text("after")}</w:p>`),
      "word/_rels/document.xml.rels": relsXml([{ id: "rId1", type: REL_TYPES.image, target: "media/a.png" }]),
    });
    await thrice(picture(' INCLUDEPICTURE "C:\\\\a.png" \\* MERGEFORMATINET '));
    const { doc, media, warnings } = runImport(picture(' INCLUDEPICTURE "http://example.com/a.png" \\* MERGEFORMATINET '), undefined, { collectMediaBytes: true });
    expect(warnings.map((w) => w.code)).toContain("field-as-text");
    expect(inShort((await runExport(doc, "docx", { [media[0]!.src]: media[0]!.bytes })).bytes)).toBe("p|drawing|;|p|after|;");
  });
});

describe("a document that somebody has tampered with", () => {
  const p = blankDocument().blocks[0]!;
  const withStyle = (carried: Record<string, string>): Document => ({ ...blankDocument(), blocks: [{ ...p, style: { ...(p as { style: object }).style, carried } }] }) as Document;

  it("gets nothing into the file that doesn't belong there", async () => {
    for (const carried of [
      { "w:framePr": '<w:framePr/></w:pPr></w:p><w:p><w:r><w:t>smuggled</w:t></w:r></w:p>' },
      { "w:framePr": '<w:r><w:t>smuggled</w:t></w:r>' },
      { "w:framePr": '<w:framePr r:id="smuggled"/>' },
      { "w:t": "<w:t>smuggled</w:t>" },
      { "w:framePr": "<w:framePr" }, { "w:framePr": 7 as never },
    ]) expect((await save(withStyle(carried))).text("word/document.xml")).not.toContain("smuggled");
  });

  it("can't choose where parts go, or bring macros", async () => {
    const part = (path: string, contentType = "application/xml") => ({ path, contentType, relType: "x", text: "<smuggled/>" });
    for (const evil of [part("word/document.xml"), part("../evil.xml"), part("word/../../evil.xml"), part("/etc/x"), part("word/vbaProject.bin", "application/vnd.ms-office.vbaProject"), part("[Content_Types].xml"), { ...part("word/a.xml"), text: "<a" }]) {
      const { files, warnings } = await save({ ...blankDocument(), parts: [evil] });
      expect(strFromU8(files["word/document.xml"]!)).toContain("<w:document");
      expect(Object.keys(files).filter((f) => /evil|etc|vba/.test(f))).toEqual([]);
      if (evil.path !== "word/document.xml") expect(warnings, evil.path).toContain("part-dropped");
    }
  });

  it("is checked in either form", async () => {
    const part = { path: "customXml/item1.xml", contentType: "application/xml", relType: "x", base64: "PGE=" };
    const { files, warnings } = await save({ ...blankDocument(), parts: [part] });
    expect(files["customXml/item1.xml"]).toBeUndefined();
    expect(warnings).toContain("part-dropped");
  });

  it("has no field that acts by itself when Word opens it, wherever it is", async () => {
    const say = (instruction: string, kind: "builtin" | "custom" = "builtin") => ({ id: "f", instruction, name: "X", kind });
    const style = { ...DEFAULT_CHAR_STYLE, fieldId: "f" };
    const cell: Paragraph = { ...(p as Paragraph), id: "q", fieldId: "f", runs: [{ text: "result", style }] };
    const evil = [' DDEAUTO c:\\\\cmd.exe "/k calc" ', " dde x ", ' "DDEAUTO" x ', " IF { DDE x } = 1 a b ", " \u0001DDE x ", ' {INCLUDEPICTURE "http://example.com/a.png"} ', ' MYCHART { QUOTE { includepicture \\d "https://example.com/a.png" } } ',
      ' INCLUDEPICTURE "\\\\\\\\server\\\\share\\\\a.png" ', " INCLUDEPICTURE //server/a.png ", ' INCLUDEPICTURE "file://server/a.png" ', ' INCLUDEPICTURE "{ DOCVARIABLE x }" ', ' IMPORT "ftp://example.com/a" '];
    for (const instruction of evil) for (const kind of ["builtin", "custom"] as const) {
      const { doc } = open("report");
      const { files, warnings } = await save({ ...doc, section: { ...doc.section, header: [{ ...cell, id: "h" }] }, blocks: [cell, ...doc.blocks], fields: { ...doc.fields, f: say(instruction, kind) }, tocInstruction: instruction });
      const xml = Object.entries(files).filter(([f]) => f.endsWith(".xml")).map(([, bytes]) => strFromU8(bytes)).join("");
      expect(xml, instruction).not.toMatch(/instrText[^>]*>[^<]*(?:DDE|INCLUDE|IMPORT)/i);
      expect(xml.split("result").length, instruction).toBe(3);
      expect(warnings).toContain("field-as-text");
    }
    for (const instruction of [' ADDIN ZOTERO_ITEM {"link":"x"} ', " LINKED x ", " MYCHART DDE ", ' LINK Excel.Sheet.12 "\\\\\\\\server\\\\a.xlsx" "Q1!R1C1:R4C3" \\a \\f 5 \\h ', ' INCLUDETEXT "http://example.com/a.docx" ', ' DATABASE \\d "C:\\\\a.mdb" ',
      ' INCLUDEPICTURE "C:\\\\my pictures\\\\a.png" \\* MERGEFORMAT \\d ', ' INCLUDEPICTURE "file:///C:/a.png" ', ' INCLUDEPICTURE "C:\\\\staff\\\\{ MERGEFIELD "Name" }.jpg" ', " INCLUDEPICTURE a/b.png "]) expect((await save({ ...blankDocument(), blocks: [cell], fields: { f: say(instruction) } })).text("word/document.xml")).toContain(instruction.split("{")[0]);

    const run = (inner: string): string => `<w:r>${inner}</w:r>`;
    const field = (...says: string[]): string => run('<w:fldChar w:fldCharType="begin"/>') + says.map((s) => run(`<w:instrText>${s}</w:instrText>`)).join("") + run('<w:fldChar w:fldCharType="separate"/>') + run("<w:t>shown</w:t>") + run('<w:fldChar w:fldCharType="end"/>');
    const drawn = async (inner: string): Promise<string> => {
      const xml = `<w:drawing><wp:inline><a:graphic><a:graphicData uri="x"><w:txbxContent><w:p>${inner}</w:p></w:txbxContent></a:graphicData></a:graphic></wp:inline></w:drawing>`;
      const data: CarriedObject = { label: "Chart", widthPx: 10, heightPx: 10, align: "left", parts: {}, xml };
      return (await save({ ...blankDocument(), blocks: [{ kind: "custom", id: "c", revision: 0, customType: CARRIED_OBJECT, data }, p] })).text("word/document.xml");
    };
    for (const inner of [field(" DDE", "AUTO cmd "), field(" PAGE") + field("DDEAUTO cmd"), field(" SEQ a1") + field("DDE cmd"), run('<w:fldChar w:fldCharType="begin"/>') + run("<w:instrText> INCLUDEPICTURE &quot;</w:instrText>") + field(" QUOTE x ") + run("<w:instrText>&quot; </w:instrText>") + run('<w:fldChar w:fldCharType="end"/>'), field(" &#68;DE cmd "), field(" INCLUDEPICTURE ", '"http:', '//example.com"'), `<w:fldSimple w:instr=" DDE x ">${run("<w:t>shown</w:t>")}</w:fldSimple>`]) {
      const xml = await drawn(inner);
      expect(xml).toContain("shown");
      expect(xml).not.toMatch(/fldChar|instrText|fldSimple/);
    }
    for (const kept of [" PAGE ", ' LINK Excel.Sheet.12 "C:\\\\a.xlsx" ']) expect(await drawn(field(kept))).toContain("instrText");

    // The cell of a row that a merged one covers: how its paragraph looks counts, and what stands in it nobody would see here.
    const covered = (inner: string) => ({ cells: [{ id: "c", blocks: [{ ...p, id: "c1" }] }], props: { carried: { "w:tr": `<w:tr><w:tc><w:tcPr/><w:p><w:pPr><w:jc w:val="right"/></w:pPr>${inner}</w:p></w:tc></w:tr>` } } });
    const rows = [{ cells: [{ id: "a", rowSpan: 2, blocks: [p] }, { id: "b", blocks: [{ ...p, id: "b1" }] }] }, covered(field(" DDEAUTO cmd "))];
    const { text } = await save({ ...blankDocument(), blocks: [{ kind: "table", id: "t", revision: 0, rows }, { ...p, id: "end" }] });
    expect(text("word/document.xml")).toMatch(/<w:vMerge w:val="continue"\/>(?:(?!<w:p>).)*<w:p><w:pPr><w:jc w:val="right"\/><\/w:pPr><\/w:p><\/w:tc>/);
    expect(text("word/document.xml")).not.toMatch(/instrText|shown/);

    // A formula's part that only a host or somebody who writes to the server can have given.
    const formula = (omml: string) => ({ kind: "equation" as const, id: "e", revision: 0, align: "center" as const, equation: { root: { type: "row" as const, children: [{ type: "unknown" as const, omml }] }, display: true } });
    const math = async (omml: string) => (await save({ ...blankDocument(), blocks: [formula(omml), p] })).text("word/document.xml");
    for (const omml of [`<m:r>${field(" DDEAUTO cmd ")}</m:r>`, field(" &#68;&#68;EAUTO cmd "), field("<![CDATA[ DDEAUTO cmd ]]>"), field(" DD<!-- -->EAUTO cmd "), "<w:fldSimple w:instr=' DDEAUTO cmd '/>",
      '<w:fldSimple w:instr = " DDEAUTO cmd "/>', `</m:oMath></m:oMathPara></w:p><w:p>${field(" DDEAUTO cmd ")}</w:p><w:p>`, '<w:altChunk r:id="rId1"/>']) {
      const xml = await math(omml);
      expect(xml, omml).not.toMatch(/EAUTO|instrText|fldSimple|altChunk/);
      expect(xml, omml).toMatch(/<m:oMath><m:r>.*\?<\/m:t><\/m:r><\/m:oMath>/);
    }
  });

  it("has no other document or web page that Word would read into it", async () => {
    const chunk = (type: string) => ({ path: "word/chunk.html", contentType: "text/html", relType: `http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}`, base64: "PGI+eDwvYj4=" });
    for (const [inner, type] of [['<w:altChunk r:id="rId5"/>', "aFChunk"], ['<w:altChunk r:id="rId5"/>', "image"], ['<w:p r:id="rId5"/>', "aFChunk"]]) {
      const parts = { rId5: chunk(type!) };
      const data: CarriedObject = { label: "Chart", widthPx: 10, heightPx: 10, align: "left", parts, xml: `<w:drawing><wp:inline><w:txbxContent>${inner}</w:txbxContent></wp:inline></w:drawing>` };
      const equation = { root: { type: "row" as const, children: [{ type: "text" as const, text: "Object" }] }, display: false, object: { objectRef: "o", widthPx: 10, heightPx: 10 } };
      const { files, text, warnings } = await save({
        ...blankDocument(), sdts: { o: { type: "richText", object: { parts, xml: `<w:object><v:shape><v:textbox><w:txbxContent>${inner}</w:txbxContent></v:textbox></v:shape><o:OLEObject/></w:object>` } } },
        blocks: [{ kind: "custom", id: "c", revision: 0, customType: CARRIED_OBJECT, data }, { ...(p as Paragraph), id: "q", runs: [{ text: "\uFFFC", style: { ...DEFAULT_CHAR_STYLE, equation } }] }],
      });
      expect(warnings).toContain("object-dropped");
      expect(text("word/document.xml")).not.toMatch(/altChunk|OLEObject|w:drawing/);
      expect(Object.keys(files).join()).not.toContain("chunk");
    }
  });

  it("is told apart from XML that is only unusual", () => {
    for (const ok of ['<?xml version="1.0"?>\n<a:b c="1 > 0" d=\'x\'><!-- < --><e/>&amp; &#233;<![CDATA[<x>]]></a:b>\n', "\ufeff<a/>", "<größe é='1'/>"]) expect(isWellFormed(ok), ok).toBe(true);
    for (const bad of ["", "text", "<a", "<a>", "<a></b>", "<a/><b/>", "<a>&</a>", "<a b=c/>", '<!DOCTYPE a [<!ENTITY x "y">]><a>&x;</a>', "<a/>rest", '<a b="&nope;"/>', '<a b="1" b="2"/>', "<!-- a -- b --><a/>", "<1a/>", "</a>"]) expect(isWellFormed(bad), bad).toBe(false);
  });

  it("loses an object whose parts are missing, not the whole file", async () => {
    const data: CarriedObject = { label: "Chart", widthPx: 10, heightPx: 10, align: "left", parts: {}, xml: '<w:drawing><wp:inline><a:graphic><a:graphicData uri="x" r:id="rId9"/></a:graphic></wp:inline></w:drawing>' };
    const { text, warnings } = await save({ ...blankDocument(), blocks: [{ kind: "custom", id: "c", revision: 0, customType: CARRIED_OBJECT, data }, p] });
    expect(warnings).toContain("object-dropped");
    expect(text("word/document.xml")).not.toContain("w:drawing");
  });
});

it("a file with defaults but no style keeps them, and has the headings that every document has", async () => {
  const defaults = `<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Garamond" w:hAnsi="Garamond"/><w:sz w:val="30"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="200"/></w:pPr></w:pPrDefault></w:docDefaults>`;
  let bytes = styledDocx("<w:p><w:r><w:t>a</w:t></w:r></w:p>", stylesPartXml("", defaults));
  for (let i = 0; i < 2; i++) {
    const { doc } = runImport(bytes);
    expect(doc.stylesheet!.styles.map((s) => s.id)).toEqual(expect.arrayContaining(["Normal", "Heading1"]));
    expect(resolveStyle(doc.stylesheet!, "Normal").char).toMatchObject({ fontSizePx: 20 });
    bytes = (await runExport(doc, "docx")).bytes;
    const styles = strFromU8(unzipSync(bytes)["word/styles.xml"]!);
    expect(styles).toContain('<w:rFonts w:ascii="Garamond" w:hAnsi="Garamond"/>');
    expect(styles).toContain('<w:spacing w:after="200"/>');
  }
});

it("a file without styles gets none by being saved, and looks the same each time it is opened", async () => {
  let bytes = simpleDocx(`<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>a</w:t></w:r></w:p>`);
  const looks: string[] = [];
  for (let i = 0; i < 4; i++) {
    const { doc } = runImport(bytes);
    expect(doc.stylesheet).toBeUndefined();
    looks.push(JSON.stringify((doc.blocks[0] as Paragraph).style));
    bytes = (await runExport(doc, "docx")).bytes;
  }
  expect(new Set(looks).size).toBe(1);
});
