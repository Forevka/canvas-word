// Files, clipboard content and documents of other people that are made to take long, or to
// fill the memory. Each of these took many seconds or ended the page when time grew faster
// than the text, or a number in it was believed.
import { strToU8, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { blankDocument, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, type Block, type Document, type Paragraph, type ParaStyle, type TableBlock } from "@cw/shared";
import { addressAtEnd } from "./editor/links";
import { insertPasted, plainTable } from "./editor/paste";
import { documentToHtml } from "./export/text/html";
import { documentToMarkdown } from "./export/text/markdown";
import { documentToText } from "./export/text/plain";
import { CONTENT_TYPES_XML, documentXml, drawingXml, makeDocx, pngHeader, REL_TYPES, relsXml, simpleDocx } from "./import/docx/fixture";
import { runImport } from "./import/docx/pipeline";
import { rangeToClipboard } from "./input/clipboard";
import { readPasted, type Pasted } from "./input/pasteHtml";
import { pasteCells, listOf } from "./mailMerge/list";
import { toShown } from "./mailMerge/ruleDialog";
import { readXlsx } from "./mailMerge/xlsx";
import { runImport as runReviewed } from "./review/ooxml/importReview";

/** What it gives, if that takes no more than three seconds. */
const quick = <T>(f: () => T): T => {
  const start = performance.now();
  const out = f();
  expect(performance.now() - start).toBeLessThan(3000);
  return out;
};
const times = <T>(n: number, f: (i: number) => T): T[] => Array.from({ length: n }, (_, i) => f(i));
const p = (id: string, text: string, style: Partial<ParaStyle> = {}): Paragraph => ({
  kind: "paragraph", id, revision: 0, runs: [{ text, style: DEFAULT_CHAR_STYLE }], style: { ...DEFAULT_PARA_STYLE, ...style },
});
const doc = (blocks: Block[], more: Partial<Document> = {}): Document => ({ ...blankDocument(), blocks, ...more });

describe("a Word document", () => {
  const read = (body: string): Block[] => {
    const file = zipSync({
      "[Content_Types].xml": strToU8("<Types/>"),
      "word/document.xml": strToU8(`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}</w:body></w:document>`),
    });
    return quick(() => runImport(file)).doc.blocks;
  };
  const cells = (b: Block): number[] => (b as TableBlock).rows.map((r) => r.cells.length);

  it("may leave a quotation mark open in front of merge fields", () => {
    const [first] = read(`<w:p><w:fldSimple w:instr=' IF &quot;${"{MERGEFIELD a}".repeat(27)}'><w:r><w:t>x</w:t></w:r></w:fldSimple></w:p>`);
    expect((first as Paragraph).runs[0]!.text).toBe("x");
  });

  it("may have many fields in a paragraph, and a long table of contents", () => {
    expect((read(`<w:p>${`<w:fldSimple w:instr=" MERGEFIELD a "/>`.repeat(40_000)}</w:p>`)[0] as Paragraph).runs[0]!.text).toContain("«a»");
    const field = (type: string): string => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
    const line = "<w:p><w:r><w:t>a</w:t></w:r></w:p>";
    expect(read(`<w:p>${field("begin")}<w:r><w:instrText> TOC \\h </w:instrText></w:r>${field("separate")}</w:p>${line.repeat(40_000)}`).length).toBeGreaterThanOrEqual(40_000);
  });

  it("may say that a cell covers a billion columns", () => {
    const cell = (props = ""): string => `<w:tc>${props}<w:p/></w:tc>`;
    const [table] = read(`<w:tbl><w:tr>${cell('<w:tcPr><w:gridSpan w:val="1000000000"/></w:tcPr>')}</w:tr></w:tbl><w:p/>`);
    expect((table as TableBlock).rows[0]!.cells[0]!.colSpan).toBe(1000);
    const [ragged] = read(`<w:tbl><w:tr>${cell().repeat(500)}</w:tr>${`<w:tr>${cell()}</w:tr>`.repeat(2000)}</w:tbl><w:p/>`);
    expect(cells(ragged!).slice(0, 3)).toEqual([500, 2, 2]);
    const [short] = read(`<w:tbl><w:tr>${cell().repeat(4)}</w:tr><w:tr>${cell()}</w:tr></w:tbl><w:p/>`);
    expect(cells(short!)).toEqual([4, 2]);
  });

  it("may have rows that are very wide together, without losing a cell", () => {
    const wide = (text: string, columns = 1e9): string => `<w:tc><w:tcPr><w:gridSpan w:val="${columns}"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
    const many = Array.from({ length: 1200 }, (_, i) => `t${i}`);
    const [table] = read(`<w:tbl>
      <w:tr>${wide("a")}${wide("b")}${wide("c")}</w:tr>
      <w:tr><w:trPr><w:gridBefore w:val="1000000000"/><w:gridAfter w:val="1000000000"/></w:trPr>${wide("d")}${wide("e", 1)}</w:tr>
      <w:tr>${many.map((t) => wide(t, 1)).join("")}</w:tr></w:tbl><w:p/>`) as [TableBlock];
    const texts = table.rows.map((r) => r.cells.flatMap((c) => c.blocks).flatMap((b) => (b.kind === "paragraph" ? b.runs.map((x) => x.text) : [])).filter(Boolean));
    expect(texts).toEqual([["a", "b", "c"], ["d", "e"], many]);
    expect(table.rows.map((r) => r.cells.reduce((n, c) => n + (c.colSpan ?? 1), 0))).toEqual([1000, 1000, 1000]);
  });

  it("may have very many blocks, and empty sections", () => {
    expect(read(`<w:p><w:r>${"<w:br/>".repeat(200_000)}</w:r></w:p>`).length).toBeGreaterThan(0);
    expect(read("<w:p><w:pPr><w:sectPr/></w:pPr></w:p>".repeat(40_000))).toHaveLength(40_000);
  });

  it("is refused when it would fill the memory", () => {
    // 100 kB in a file.
    const paragraphs = "<w:p/>".repeat(5_000_000);
    expect(() => read(paragraphs)).toThrow("too much in it");
    // Tracked changes are read once more, next to the document.
    const reviewed = `${"<w:p/>".repeat(100_000)}<w:p><w:ins w:id="1" w:author="A"><w:r><w:t>x</w:t></w:r></w:ins></w:p>`;
    const file = simpleDocx(reviewed);
    expect(runImport(file, undefined, { limits: { heap: 100_000_000 } }).doc.blocks.length).toBeGreaterThan(100_000);
    expect(() => runReviewed(file, undefined, { limits: { heap: 100_000_000 } })).toThrow("too much in it");
    expect(runReviewed(file, undefined, { limits: { heap: 200_000_000 } }).doc.blocks.length).toBeGreaterThan(100_000);
  });

  it("is opened without a picture that would fill the memory", () => {
    const file = makeDocx({
      "[Content_Types].xml": CONTENT_TYPES_XML,
      "word/document.xml": documentXml(`<w:p><w:r>${drawingXml("rId1", 100, 100)}</w:r></w:p><w:p><w:r>${drawingXml("rId2", 100, 100)}</w:r></w:p>`),
      "word/_rels/document.xml.rels": relsXml([{ id: "rId1", type: REL_TYPES.image, target: "media/a.png" }, { id: "rId2", type: REL_TYPES.image, target: "media/b.png" }]),
      "word/media/a.png": pngHeader(60_000, 60_000),
      "word/media/b.png": pngHeader(16_320, 12_240),
    });
    const { media, warnings } = runImport(file, undefined, { collectMediaBytes: true });
    expect(media.map((m) => m.bytes)).toEqual([pngHeader(16_320, 12_240)]);
    expect(warnings.map((w) => w.code)).toContain("media-too-large");
  });
});

describe("an Excel workbook", () => {
  const book = (sheet: string, more: Record<string, string | Uint8Array> = {}): Uint8Array =>
    zipSync(Object.fromEntries(Object.entries({
      "xl/workbook.xml": `<workbook><sheets><sheet name="A" r:id="r"/></sheets></workbook>`,
      "xl/_rels/workbook.xml.rels": `<Relationships><Relationship Id="r" Target="s.xml"/></Relationships>`,
      "xl/s.xml": `<worksheet><sheetData>${sheet}</sheetData></worksheet>`,
      ...more,
    }).map(([name, data]) => [name, typeof data === "string" ? strToU8(data) : data])));
  const format = (code: string): Record<string, string> => ({ "xl/styles.xml": `<styleSheet><numFmts><numFmt numFmtId="200" formatCode="${code}"/></numFmts><cellXfs><xf numFmtId="200"/></cellXfs></styleSheet>` });
  const cell = (value: number): string => `<c s="0"><v>${value}</v></c>`;

  it("is refused when it would fill the memory", () => {
    const text = book(`<row>${`<c t="s"><v>0</v></c>`.repeat(100)}</row>`.repeat(1000), { "xl/sharedStrings.xml": `<sst><si><t>${"ab ".repeat(330_000)}</t></si></sst>` });
    expect(text.length).toBeLessThan(20_000);
    expect(() => quick(() => readXlsx(text))).toThrow("too large");
    const sheet = book(" ".repeat(70_000_000));
    expect(() => quick(() => readXlsx(sheet))).toThrow("too large");
  });

  it("is read without the parts that hold no cells", () => {
    const bytes = book(`<row>${cell(1)}</row>`, { "xl/media/a.bin": new Uint8Array(100_000_000) });
    expect(quick(() => readXlsx(bytes))).toEqual([["1"]]);
  });

  it("may have any format", () => {
    const brackets = book(`<row>${cell(1).repeat(20)}</row>`, format("0" + "[".repeat(50_000)));
    expect(quick(() => readXlsx(brackets))[0]).toHaveLength(20);
    const decimals = book(`<row>${cell(1)}</row>`, format("0." + "0".repeat(200)));
    expect(readXlsx(decimals)[0]![0]).toMatch(/^1\.0+$/);
    const late = book(`<row>${cell(2958465)}${cell(2958466)}</row>`, format("yyyy"));
    expect(readXlsx(late, "en-US")).toEqual([["9999", "2958466"]]);
  });
});

describe("what is pasted", () => {
  const text = (textContent: string): object => ({ nodeType: 3, nodeName: "#text", textContent, childNodes: [] });
  const el = (nodeName: string, attrs: Record<string, string>, ...childNodes: object[]): object => ({
    nodeType: 1, nodeName, childNodes, textContent: childNodes.map((c) => (c as Node).textContent).join(""), getAttribute: (n: string) => attrs[n] ?? null,
  });
  const read = (body: object[], sheet = ""): Pasted => {
    const root = el("HTML", {}, el("STYLE", {}, text(sheet)), el("BODY", {}, ...body)) as Node;
    return quick(() => readPasted(root, "class=Mso"))!;
  };

  it.each([
    ["open brackets in a style", "color:red;" + "(".repeat(150_000), ""],
    ["a length of many digits", `margin-left:${"1".repeat(60_000)}x`, ""],
    ["a style sheet without rules", "", "a".repeat(200_000)],
    ["open comments in a style sheet", "", "/*".repeat(50_000)],
    ["semicolons only", ";".repeat(1_000_000), `p{${";".repeat(1_000_000)}}`],
  ])("is read in time with %s", (_, style, sheet) => {
    expect(read([el("P", { style }, text("a"))], sheet).blocks).toMatchObject([{ kind: "text", runs: [{ text: "a" }] }]);
  });

  it("may have a long rule for many paragraphs, and many pieces of text in one", () => {
    expect(read(times(2000, () => el("P", { class: "a" }, text("a"))), `p.a{${"b:c;".repeat(25_000)}color:#ff0000}`).blocks[0]).toMatchObject({ runs: [{ style: { color: "#ff0000" } }] });
    expect(read([el("P", {}, ...times(100_000, () => text("ab")))]).blocks).toHaveLength(1);
    expect(read([el("PRE", {}, text("a" + " ".repeat(60_000) + "b"))]).blocks).toHaveLength(1);
  });

  it("may have thousands of lists", () => {
    const lists = read(times(5000, (i) => el(i % 2 ? "P" : "OL", {}, i % 2 ? text("a") : el("LI", {}, text("b")))));
    expect([lists.blocks.length, lists.lists.length]).toEqual([5000, 1000]);
    const target = blankDocument();
    const caret = { blockId: target.blocks[0]!.id, offset: 0 };
    expect(quick(() => insertPasted(lists)({ doc: target, selection: { anchor: caret, focus: caret } }))).not.toBeNull();
  });

  it("may speak of a billion columns and tabs", () => {
    const table = el("TABLE", {}, el("COL", { span: "1000000000" }), el("TR", {}, el("TD", { colspan: "1000000000" }, text("a"))));
    expect(read([table, el("P", {}, el("SPAN", { style: "mso-tab-count:1000000000" }, text(" ")), text("b"))]).blocks).toHaveLength(2);
  });

  it("may speak of endless widths", () => {
    const target = blankDocument();
    const caret = { blockId: target.blocks[0]!.id, offset: 0 };
    const row = (...widths: string[]): ReturnType<typeof el> => el("TR", {}, ...widths.map((width) => el("TD", { width }, text("a"))));
    for (const widths of [["1e999", "Infinity"], ["1e999%", "20%"], ["9".repeat(400), "50"]]) {
      const pasted = read([el("TABLE", {}, row(...widths)), el("IMG", { src: "data:image/png;base64,AAAA", width: "1e999", height: "1e999" })]);
      const blocks = pasted.blocks.map((b) => (b.kind === "image" ? { ...b, mediaId: "m" } : b));
      const { ops } = insertPasted({ ...pasted, blocks })({ doc: target, selection: { anchor: caret, focus: caret } })!;
      expect(JSON.stringify(ops)).not.toContain("null");
      expect(JSON.stringify(ops)).toContain("colFractions");
    }
  });

  it("goes in as lines when a table would be nearly all gaps", () => {
    const target = blankDocument();
    const caret = { blockId: target.blocks[0]!.id, offset: 0 };
    const insert = (t: string): Block[] => {
      const { ops } = quick(() => insertPasted({ blocks: [plainTable(t)!], lists: [], inline: false, missingImages: 0 })({ doc: target, selection: { anchor: caret, focus: caret } }))!;
      return ops.flatMap((op) => (op.type === "insertBlock" ? [op.block] : []));
    };
    expect(insert("a\t".repeat(2000) + "\n" + "b\t\n".repeat(2000)).some((b) => b.kind === "table")).toBe(false);
    expect(insert("a\tb\tc\nd\te\n")).toMatchObject([{ kind: "table", rows: [{}, { cells: [{}, {}, {}] }] }]);
  });

  it("takes cells into the list of recipients up to its width", () => {
    const list = listOf({ fields: ["a"], rows: [["1"]] });
    quick(() => pasteCells(list, [times(200_000, () => "x"), ["y"]], -1, 0));
    expect([list.fields.length, list.rows[0]!.length]).toEqual([255, 255]);
  });
});

describe("a document", () => {
  const blanks = " ".repeat(100_000);
  const contents = { tocEntry: { targetId: "", level: 1 } };
  const inCell = (text: string, colSpan = 1): Block => ({ kind: "table", id: "t", revision: 0, rows: [{ cells: [{ id: "c", colSpan, blocks: [p("p", text)] }] }] });

  it("becomes text in time", () => {
    expect(quick(() => documentToText(doc([inCell(blanks + "a")])))).toContain("a");
    expect(quick(() => documentToText(doc([p("p", "\v".repeat(100_000) + "a")])))).toContain("a");
    expect(quick(() => documentToText(doc([inCell("a", 1e9)]))).length).toBeLessThan(2000);
    expect(quick(() => documentToMarkdown(doc([p("p", `a${blanks}b`)])))).toMatch(/^a +b/);
    expect(quick(() => documentToMarkdown(doc([p("p", "\t".repeat(60_000) + "b", contents)])))).toContain("b");
  });

  it("may have many bookmarks", () => {
    const at = { blockId: "p", offset: 0 };
    const many = doc([p("p", "b")], { bookmarks: Object.fromEntries(times(60_000, (i) => [`b${i}`, { start: at, end: at }])) });
    expect(quick(() => documentToHtml(many, { title: "x" }))).toContain('id="b59999"');
    const blocks = times(5000, (i) => p(`p${i}`, "abc"));
    const targets = doc(blocks, { bookmarks: Object.fromEntries(times(5000, (i) => [`_Ref${i}`, { start: { blockId: `p${i}`, offset: 0 }, end: { blockId: `p${i}`, offset: 3 } }])) });
    expect(quick(() => rangeToClipboard(targets, blocks, { blockId: "p0", offset: 0 }, { blockId: "p4999", offset: 3 })).html).toContain("_Ref4999");
  });

  it("is looked through for addresses only as far as one can be long", () => {
    expect(addressAtEnd("see (www.example.org/a_(b))")).toMatchObject({ start: 5, end: 26 });
    quick(() => addressAtEnd("a".repeat(200_000) + " b"));
    quick(() => addressAtEnd("www.example.org/" + ")".repeat(100_000)));
  });

  it("may have a rule with fields that never end", () => {
    expect(toShown('Dear {MERGEFIELD "First name"}')).toBe("Dear «First name»");
    quick(() => toShown('{MERGEFIELD "a '.repeat(30_000)));
    quick(() => toShown("{MERGEFIELD " + "a".repeat(100_000)));
  });
});
