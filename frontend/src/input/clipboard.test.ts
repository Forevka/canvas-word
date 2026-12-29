// What copying gives to other programs.
import { describe, it, expect } from "vitest";
import { blankDocument, defaultListDefinition, defaultStylesheet, emptyReview, multilevelListDefinition, numberListDefinition, type Block, type CharStyle, type Document, type ParaStyle, type Paragraph, type TableBlock, type TableCell } from "@cw/shared";
import { deleteBackward, insertText } from "../editor/commands";
import type { Command } from "../editor/state";
import { registerMediaBytes } from "../media/store";
import { Suggesting } from "../review/test-suggesting";
import { copyCells, copyRange, rangeToClipboard, tableRectToClipboard } from "./clipboard";
import { readPasted } from "./pasteHtml";
import { dom } from "./test-dom";

const CHAR: CharStyle = {
  fontFamily: "Georgia, serif",
  fontSizePx: 16,
  bold: false,
  italic: false,
  underline: false,
  strikethrough: false,
  color: "#000000",
};
const PARA: ParaStyle = { align: "left", lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0 };

let n = 0;
const fresh = (): string => `t${n++}`;
const para = (text: string): Paragraph => ({ kind: "paragraph", id: fresh(), revision: 0, runs: [{ text, style: CHAR }], style: PARA });
const cell = (text: string, extra: Partial<TableCell> = {}): TableCell => ({ id: fresh(), blocks: [para(text)], ...extra });
const table = (rows: TableCell[][]): TableBlock => ({ kind: "table", id: "tbl", revision: 0, rows: rows.map((cells) => ({ cells })) });

describe("tableRectToClipboard", () => {
  it("serializes a 2x2 rectangle to tab/newline text and an HTML table", () => {
    const t = table([[cell("A"), cell("B")], [cell("C"), cell("D")]]);
    const { html, text } = tableRectToClipboard(t, { r0: 0, c0: 0, r1: 1, c1: 1 }, blankDocument());
    expect(text).toBe("A\tB\nC\tD");
    expect(html.startsWith("<table ")).toBe(true);
    expect((html.match(/<tr>/g) ?? []).length).toBe(2);
    expect((html.match(/<td/g) ?? []).length).toBe(4);
    expect(html).toContain("A");
    expect(html).toContain("D");
  });

  it("normalizes a partial rectangle to whole merged cells and emits colspan", () => {
    // A full-width title (colSpan 3) above a normal 3-column row. Selecting only a
    // sub-column of the title must pull in the whole merged cell.
    const t = table([[cell("Title", { colSpan: 3 })], [cell("a"), cell("b"), cell("c")]]);
    const { html, text } = tableRectToClipboard(t, { r0: 0, c0: 1, r1: 1, c1: 1 }, blankDocument());
    expect(text.split("\n")[0]).toContain("Title");
    expect(text.split("\n")[1]).toBe("a\tb\tc");
    expect(html).toContain('colspan="3"');
    expect((html.match(/Title/g) ?? []).length).toBe(1); // merged cell emitted once
  });

  it("blanks continuation columns in plain text to keep tab alignment", () => {
    const t = table([[cell("Title", { colSpan: 2 }), cell("X")], [cell("a"), cell("b"), cell("c")]]);
    const { text } = tableRectToClipboard(t, { r0: 0, c0: 0, r1: 1, c1: 2 }, blankDocument());
    expect(text.split("\n")[0]).toBe("Title\t\tX"); // colspan-2 cell, blank continuation, then X
    expect(text.split("\n")[1]).toBe("a\tb\tc");
  });
});

describe("rangeToClipboard", () => {
  const styled = (text: string, style: Partial<ParaStyle>): Paragraph => ({ ...para(text), style: { ...PARA, ...style } });
  const item = (text: string, level: number): Paragraph => styled(text, { list: { listId: "bullets", level } });
  const blocks = [styled("Top", { namedStyle: "Heading1" }), item("a", 0), item("b", 2), item("c", 0), table([[cell("x"), cell("y")]]), para("The end")];
  const doc = { blocks, section: {}, stylesheet: defaultStylesheet(), lists: { bullets: defaultListDefinition("bullet") } } as unknown as Document;
  const paras = blocks.filter((b): b is Paragraph => b.kind === "paragraph");

  it("keeps headings, nested lists and tables", () => {
    const { html, text } = rangeToClipboard(doc, paras, { blockId: paras[0]!.id, offset: 1 }, { blockId: paras.at(-1)!.id, offset: 3 });
    const bare = html.replace(/ style="[^"]*"/g, "").replace(/<\/?span>|<col>/g, "");
    expect(bare).toBe("<h1>op</h1><ul><li>a<ul><ul><li>b</li></ul></ul></li><li>c</li></ul><table><tr><td><p>x</p></td><td><p>y</p></td></tr></table><p>The</p>");
    expect(text).toBe("op\n• a\n    ▪ b\n• c\nx\ty\nThe");
  });

  it("is a piece of a line within one paragraph, also in a heading", () => {
    const at = (offset: number) => ({ blockId: paras[0]!.id, offset });
    expect(rangeToClipboard(doc, paras, at(0), at(2)).html).toMatch(/^<p /);
  });
});

describe("what others read", () => {
  const styled = (text: string, style: Partial<ParaStyle>): Paragraph => ({ ...para(text), style: { ...PARA, ...style } });
  const item = (text: string, listId: string, level = 0): Paragraph => styled(text, { list: { listId, level } });
  const title = (text: string, level: number): Paragraph => styled(text, { namedStyle: `Heading${level + 1}`, list: { listId: "outline", level } });
  const refers = (p: Paragraph, style: Partial<CharStyle>): Paragraph => ({ ...p, runs: [...p.runs, { text: "1", style: { ...CHAR, ...style } }] });
  const lists = { numbers: defaultListDefinition("decimal"), bullets: defaultListDefinition("bullet"), letters: numberListDefinition("letters", "lowerLetter", ")"), outline: multilevelListDefinition() };
  const docOf = (blocks: Block[], more: Partial<Document> = {}): Document => ({ ...blankDocument(), stylesheet: defaultStylesheet(), lists, blocks, ...more });
  const copy = (doc: Document, from: Paragraph, to: Paragraph, start = 0, end = to.runs.map((r) => r.text).join("").length) => {
    const { html, text } = copyRange(doc, emptyReview("d"), { blockId: from.id, offset: start }, { blockId: to.id, offset: end });
    return { html, text, bare: html.replace(/<style>.*?<\/style>/, "").replace(/ (style|href|name|id|align|size|width)="[^"]*"/g, "").replace(/<\/?span>|<col>/g, "").replace(/&nbsp;/g, " ") };
  };

  it("keeps everything when the selection goes on into the notes, which come at the end", () => {
    const [top, a, end] = [styled("Top", { namedStyle: "Heading1" }), refers(item("a", "bullets"), { footnoteRef: "f" }), refers(para("End"), { endnoteRef: "e" })];
    const [foot, last] = [para("A footnote"), para("An endnote")];
    const doc = docOf([top, a, table([[cell("x"), cell("y")]]), end], { footnotes: { f: [foot] }, endnotes: { e: [last] } });
    const { html, text, bare } = copy(doc, top, last);
    expect(bare).toBe(
      "<h1>Top</h1><ul><li>a<a>1</a></li></ul><table><tr><td><p>x</p></td><td><p>y</p></td></tr></table><p>End<a>1</a></p>" +
        "<div><![if !supportFootnotes]><hr><![endif]><div><p><a><sup>1</sup></a> A footnote</p></div></div><div><![if !supportFootnotes]><hr><![endif]><div><p><a><sup>1</sup></a> An endnote</p></div></div>",
    );
    expect(html).toContain('<a style="mso-footnote-id:ftn1;text-decoration:none" href="#_ftn1" name="_ftnref1">');
    expect(html).toContain('<div style="mso-element:footnote" id="ftn1">');
    expect(text).toBe("Top\n• a[1]\nx\ty\nEnd[e1]\n\n[1] A footnote\n[e1] An endnote");
    expect(copy(doc, end, end).text).toBe("End[e1]\n\n[e1] An endnote"); // only those that are copied
    expect(copy(doc, foot, last).text).toBe("A footnote\nAn endnote");
  });

  it("gives headings their numbers, also from the middle on", () => {
    const heads = [title("One", 0), title("Two", 0), title("Two one", 1), title("Two two", 1), title("Three", 0), title("Three one", 1)];
    const { html, text, bare } = copy(docOf(heads), heads[3]!, heads[5]!);
    expect(bare).toBe("<h2>2.2.  Two two</h2><h1>3.  Three</h1><h2>3.1.  Three one</h2>");
    expect(text).toBe("  2.2. Two two\n3. Three\n  3.1. Three one");
    // Word counts on from where a level starts. After 2.2, that would give 3.2 here.
    const starts = [...html.matchAll(/@list (l\d:level\d)\{[^}]*start-at:(\d)/g)].map((m) => `${m[1]} ${m[2]}`);
    expect(starts).toEqual(["l0:level1 2", "l0:level2 2", "l1:level1 3", "l1:level2 1"]);
    expect(html).toContain('mso-level-text:"%1\\002e%2\\002e"');
  });

  it("goes on with the number of a list, and writes what isn't followed by a full stop", () => {
    const items = [item("one", "numbers"), item("two", "numbers"), item("deep", "numbers", 2), para("between"), item("three", "numbers"), item("sub", "numbers", 1), item("first", "letters"), item("second", "letters")];
    const { text, bare } = copy(docOf(items), items[1]!, items[7]!);
    expect(bare).toBe(
      '<ol start="2"><li>two<ol type="a"><ol type="i"><li>deep</li></ol></ol></li></ol><p>between</p><ol start="3"><li>three<ol type="a"><li>sub</li></ol></li></ol>' +
        '<p class="MsoListParagraph">a)  first</p><p class="MsoListParagraph">b)  second</p>',
    );
    expect(text).toBe("2. two\n    i. deep\nbetween\n3. three\n  a. sub\na) first\nb) second");
  });

  it("gives no number where a level has none", () => {
    const [level, ...deeper] = multilevelListDefinition().levels;
    const heads = [title("Preface", 0), title("One", 1)];
    const { text, bare } = copy(docOf(heads, { lists: { outline: { id: "outline", levels: [{ ...level!, text: "" }, ...deeper] } } }), heads[0]!, heads[1]!);
    expect(bare).toBe("<h1>Preface</h1><h2>1.1.  One</h2>");
    expect(text).toBe("Preface\n  1.1. One");
  });

  it("has the rows of a table that it begins or ends in, without the cells outside of it, and the text of one cell", () => {
    const [head, a, b, end] = [item("a", "numbers"), item("b", "numbers"), para("c"), para("End")];
    const t = table([[cell("1"), cell("2")], [{ id: "both", blocks: [head, a] }, cell("3")], [{ id: "last", blocks: [b] }, cell("4")]]);
    const doc = docOf([para("Before"), t, end]);
    expect(copy(doc, b, end).text).toBe("c\t4\nEnd");
    expect(copy(doc, a, b, 1).text).toBe("2.\t3\nc\t");
    expect(copy(doc, (t.rows[0]!.cells[1]!.blocks[0] as Paragraph), head, 0, 0).text).toBe("\t2\n1.\t");
    expect(copy(doc, head, a).bare).toBe("<ol><li>a</li><li>b</li></ol>");
    expect(copy(doc, doc.blocks[0] as Paragraph, a, 3).bare).toBe("<p>ore</p><table><tr><td><p>1</p></td><td><p>2</p></td></tr><tr><td><ol><li>a</li><li>b</li></ol></td><td></td></tr></table>");
  });

  it("has the notes that the text refers to, in its order", () => {
    const [one, gone, two] = [para("One"), para("Deleted"), para("Two")];
    const body = refers(refers(para("Text"), { footnoteRef: "a" }), { footnoteRef: "b" });
    const doc = docOf([body], { footnotes: { b: [two], x: [gone], a: [one] } });
    expect(copy(doc, one, two).text).toBe("One\nTwo");
  });

  it("lets nothing from the document out of an attribute, and no link that runs something", async () => {
    const evil = 'x"><img src=x onerror=alert(1)>';
    const odd = (text: string, style: Partial<CharStyle>, p: Partial<ParaStyle> = {}): Paragraph => ({ ...styled(text, p), runs: [{ text, style: { ...CHAR, ...style } }] });
    const first = odd("a", { fontFamily: evil, color: evil, highlightColor: evil }, { align: evil as never });
    const last = odd("b", { fontFamily: evil }, { list: { listId: "letters", level: 0 } });
    const links = [odd("c", { link: "javascript:alert(1)" }), odd("d", { link: "https://example.com/?a=\"b\"" })];
    const doc = docOf([first, ...links, last]);
    for (const { html } of [copy(doc, first, last), copy(doc, first, first)]) expect(html).not.toMatch(/<img|style="[^"]*"[^ >]/);
    expect(copy(doc, first, last).html.match(/href="[^"]*"/g)).toEqual(['href="https://example.com/?a=&quot;b&quot;"']);
    const image: Block = { kind: "image", id: "i", revision: 0, src: "", mediaId: await registerMediaBytes(new Uint8Array([1]), "image/png"), widthPx: evil as never, heightPx: evil as never, align: "left" };
    const pictures = docOf([first, image, { ...table([[cell("a"), cell("b")]]), align: evil as never }, last]);
    expect(copy(pictures, first, last).html.match(/<(img|div)[^>]*>/g)).toEqual([expect.stringMatching(/^<img src="[^"]*" width="[^"]*" height="[^"]*" alt="">$/), expect.stringMatching(/^<div align="[^"]*">$/)]);
    const named = odd("e", { fontFamily: '"Segoe UI", serif' });
    expect(copy(docOf([named]), named, named).html).toContain("font-family:&quot;Segoe UI&quot;, serif;font-size");
  });

  it("draws a table as it is drawn here", () => {
    const line = { color: "#0f5661", widthPx: 2 };
    const t: TableBlock = {
      ...table([[cell("a", { shading: "#ffdd00", borders: { bottom: line }, margin: { top: 4, right: 8, bottom: 4, left: 0 } }), cell("b", { vAlign: "center" })], [cell("c"), cell("d", { borders: {} })]]),
      align: "center", colFractions: [0.25, 0.75], preferredWidth: { type: "px", value: 400 },
    };
    t.rows[1]!.props = { height: { value: 80, rule: "exact" } };
    const doc = docOf([para("Before"), t, para("End")]);
    const { html } = copy(doc, doc.blocks[0] as Paragraph, doc.blocks[2] as Paragraph);
    const styles = [...html.matchAll(/<(?:table|col|tr|td) style="([^"]*)"/g)].map((m) => m[1]);
    // The table is from a file (a cell says how far its text is from the edge), so the others have no lines.
    const grid = "border-top:none;border-right:none;border-bottom:none;border-left:none";
    expect(html).toContain('<div align="center"><table');
    expect(styles).toEqual([
      "border-collapse:collapse;width:300pt", "width:75pt", "width:225pt",
      "vertical-align:top;background:#ffdd00;border-top:none;border-right:none;border-bottom:1.5pt solid #0f5661;border-left:none;padding:3pt 6pt 3pt 0pt;width:75pt",
      `vertical-align:top;vertical-align:middle;${grid};padding:0pt 5.4pt 0pt 5.4pt;width:225pt`,
      "height:60pt;mso-height-rule:exactly",
      `vertical-align:top;${grid};padding:0pt 5.4pt 0pt 5.4pt;width:75pt`,
      "vertical-align:top;border-top:none;border-right:none;border-bottom:none;border-left:none;padding:0pt 5.4pt 0pt 5.4pt;width:225pt",
    ]);
    const read = readPasted(dom(html), html)!.blocks[1]!;
    expect(read.kind === "table" && read.widthsPx?.map(Math.round)).toEqual([100, 300]);
    // A part of it is as wide as that part, and one that fits its text has no width.
    expect(copyCells(doc, emptyReview("d"), "tbl", { r0: 0, c0: 1, r1: 1, c1: 1 })!.html).toContain('<table style="border-collapse:collapse;width:225pt"><col style="width:225pt"><tr>');
    expect(copyCells({ ...doc, blocks: [{ ...t, widthMode: "autofitContents" }] }, emptyReview("d"), "tbl", { r0: 0, c0: 0, r1: 1, c1: 1 })!.html).not.toMatch(/<col|;width/);
  });

  it("has the page numbers of the contents, and nothing that is hidden", () => {
    const [entry, secret] = [styled("Intro", { tocEntry: { targetId: "x", level: 1 } }), { ...para(""), runs: [{ text: "secret", style: { ...CHAR, hidden: true } }] }];
    const end: Paragraph = { ...para(""), runs: [{ text: "no", style: { ...CHAR, hidden: true } }, { text: "End", style: CHAR }] };
    const { html, text } = copyRange(docOf([entry, secret, end]), emptyReview("d"), { blockId: entry.id, offset: 0 }, { blockId: end.id, offset: 5 }, new Map([[entry.id, "12"]]));
    expect(text).toBe("Intro\t12\nEnd");
    expect(html).not.toMatch(/secret|>no</);
    // So that whoever cuts it can be told.
    expect(copyRange(docOf([end]), emptyReview("d"), { blockId: end.id, offset: 0 }, { blockId: end.id, offset: 5 }).hidden).toBe(true);
    expect(copyRange(docOf([end]), emptyReview("d"), { blockId: end.id, offset: 2 }, { blockId: end.id, offset: 5 }).hidden).toBeUndefined();
    expect(copyCells(docOf([table([[{ id: "h", blocks: [end] }, cell("x")]])]), emptyReview("d"), "tbl", { r0: 0, c0: 0, r1: 0, c1: 0 })!.hidden).toBe(true);
    expect(html).toContain("mso-tab-count:1");
  });

  it("is read back by this editor without the numbers in the text", () => {
    const heads = [title("One", 0), refers(title("One one", 1), { footnoteRef: "f" }), item("a", "letters"), para("End")];
    const { html } = copy(docOf(heads, { footnotes: { f: [para("A note")] } }), heads[0]!, heads[3]!);
    const read = readPasted(dom(html), html)!;
    expect(read.blocks.map((b) => (b.kind === "text" ? b.runs.map((r) => r.text).join("") : b.kind))).toEqual(["One", "One one1", "a", "End"]);
    expect(Object.values(read.notes!).map((n) => [n.kind, n.blocks.map((b) => b.runs.map((r) => r.text).join(""))])).toEqual([["footnote", ["A note"]]]);
    expect(read.blocks.slice(0, 3).map((b) => b.kind === "text" && (b.named ?? b.list))).toEqual(["heading 1", "heading 2", { list: 0, level: 0 }]);
    expect(read.lists).toEqual([[{ format: "lowerLetter", text: "%1)" }]]);
    expect(read.blocks.flatMap((b) => (b.kind === "text" ? b.runs.flatMap((r) => r.style.link ?? []) : []))).toEqual([]);
  });
});

describe("suggestions", () => {
  const suggest = (blocks: Block[], from: [Paragraph, number], to: [Paragraph, number], ...commands: Command[]): Suggesting => {
    const e = new Suggesting({ ...blankDocument(), blocks });
    e.selection = { anchor: { blockId: from[0].id, offset: from[1] }, focus: { blockId: to[0].id, offset: to[1] } };
    for (const c of commands) expect(e.run(c)).toBe(true);
    return e;
  };
  const shown = (html: string): string => html.replace(/<[^>]*>/g, "");

  it("count as made: 1800, never both numbers", () => {
    const [price, end] = [para("It costs 1500 euros."), para("The end")];
    const e = suggest([price, end], [price, 9], [price, 13], deleteBackward(), insertText("1800"));
    expect(shown(e.doc.blocks.flatMap((b) => (b.kind === "paragraph" ? b.runs.map((r) => r.text) : [])).join(""))).toContain("18001500");
    for (const to of [{ blockId: price.id, offset: 24 }, { blockId: end.id, offset: 7 }]) {
      const { html, text } = copyRange(e.doc, e.review, { blockId: price.id, offset: 3 }, to);
      expect(text).toMatch(/^costs 1800 euros\./);
      expect(shown(html)).toMatch(/^costs 1800 euros\./);
    }
  });

  it("also in cells, and over several paragraphs", () => {
    const [a, b, c] = [para("Old one"), para("Old two"), para("Kept")];
    const fee = cell("1500");
    const inside = fee.blocks[0] as Paragraph;
    const e = suggest([table([[cell("Fee"), fee]]), a, b, c], [inside, 0], [inside, 4], deleteBackward(), insertText("1800"));
    expect(copyCells(e.doc, e.review, "tbl", { r0: 0, c0: 0, r1: 0, c1: 1 })?.text).toBe("Fee\t1800");
    e.selection = { anchor: { blockId: a.id, offset: 0 }, focus: { blockId: c.id, offset: 0 } };
    expect(e.run(deleteBackward())).toBe(true);
    const last = e.doc.blocks.at(-1)!;
    expect(copyRange(e.doc, e.review, { blockId: inside.id, offset: 0 }, { blockId: last.id, offset: last.kind === "paragraph" ? last.runs.map((r) => r.text).join("").length : 0 }).text).not.toContain("Old");
  });

  it("gives struck words when nothing else is selected", () => {
    const price = para("It costs 1500 euros.");
    const e = suggest([price], [price, 9], [price, 13], deleteBackward());
    expect(copyRange(e.doc, e.review, { blockId: price.id, offset: 9 }, { blockId: price.id, offset: 13 }).text).toBe("1500");
  });
});
