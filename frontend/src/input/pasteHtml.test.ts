// Clipboard HTML as the programs write it, with invented content.
import { describe, expect, it } from "vitest";
import { parse, type TNode } from "txml/txml";
import { readPasted, type HtmlNode, type Pasted, type PastedTable, type PastedText } from "./pasteHtml";

/** Vitest runs without a DOM, so a small parser stands in for the browser's. */
function dom(html: string): HtmlNode {
  const source = html
    .replace(/<!\[(if|endif)[^>]*>/g, "") // Word's conditions, which a browser reads as comments
    .replace(/<(style)>([\s\S]*?)<\/\1>/g, (_, _t, css: string) => `<style>${css.replace(/<!--|-->/g, "").replace(/</g, "")}</style>`)
    .replace(/<!--[\s\S]*?-->/g, "");
  const nodes = parse(source, { keepWhitespace: true, decodeEntities: true, noChildNodes: ["img", "br", "hr", "meta", "col", "link", "input"] });
  const text = (value: string): HtmlNode => ({ nodeType: 3, nodeName: "#text", textContent: value.replace(/&nbsp;/g, "\u00a0"), childNodes: [] });
  const element = (n: TNode): HtmlNode => {
    const childNodes = n.children.map((c) => (typeof c === "string" ? text(c) : element(c)));
    const attributes = n.attributes as Record<string, string | null>;
    return {
      nodeType: 1,
      nodeName: n.tagName.toUpperCase(),
      childNodes,
      textContent: childNodes.map((c) => c.textContent).join(""),
      getAttribute: (name) => attributes[name] ?? null,
    };
  };
  return { nodeType: 1, nodeName: "HTML", textContent: "", childNodes: nodes.map((n) => (typeof n === "string" ? text(n) : element(n))) };
}
const read = (html: string): Pasted => readPasted(dom(html), html)!;
const texts = (p: Pasted): string[] => p.blocks.map((b) => (b.kind === "text" ? b.runs.map((r) => r.text).join("") : `[${b.kind}]`));
const at = (p: Pasted, i: number): PastedText => p.blocks[i] as PastedText;

describe("Word", () => {
  const word = (body: string): string => `<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word">
<head><style>
<!--
 /* Style Definitions */
 p.MsoNormal, li.MsoNormal, div.MsoNormal
	{mso-style-unhide:no; margin-top:0cm; margin-bottom:8.0pt; line-height:107%; font-size:11.0pt; font-family:"Calibri",sans-serif;}
h1 {font-size:16.0pt; font-family:"Calibri Light",sans-serif; color:#2F5496; font-weight:normal;}
p.MsoListParagraphCxSpFirst {margin-bottom:0cm; margin-left:36.0pt; font-size:11.0pt;}
@list l0 {mso-list-id:123; mso-list-template-ids:-456;}
@list l0:level1 {mso-level-number-format:bullet; mso-level-text:\\F0B7; font-family:Symbol;}
@list l1:level1 {mso-level-text:"%1\\)"; text-indent:-18.0pt;}
@list l1:level2 {mso-level-number-format:alpha-lower; mso-level-start-at:3;}
-->
</style></head>
<body lang=EN-US><!--StartFragment-->${body}<!--EndFragment--></body></html>`.replace(/=(MsoNormal|MsoListParagraph\w*|EN-US|MsoTitle)/g, '="$1"');
  const item = (list: string, marker: string, text: string): string =>
    `<p class=MsoListParagraphCxSpFirst style='text-indent:-18.0pt;mso-list:${list}'><![if !supportLists]><span style='font-family:Symbol'><span style='mso-list:Ignore'>${marker}<span style='font:7.0pt "Times New Roman"'>&nbsp;&nbsp; </span></span></span><![endif]>${text}</p>`;

  it("makes lists of its paragraphs with written-out bullets and numbers", () => {
    const p = read(word(item("l0 level1 lfo1", "·", "Milk") + item("l1 level1 lfo2", "1)", "First") + item("l1 level2 lfo2", "c.", "Below") + item("l1 level1 lfo2", "2)", "Second")));
    expect(texts(p)).toEqual(["Milk", "First", "Below", "Second"]);
    expect(p.blocks.map((b) => (b as PastedText).list)).toEqual([
      { list: 0, level: 0 },
      { list: 1, level: 0 },
      { list: 1, level: 1 },
      { list: 1, level: 0 },
    ]);
    expect(p.lists[0]).toEqual([{ format: "bullet" }]);
    expect(at(p, 0).para).toEqual({ spaceAfterPx: 0 }); // the list has its own indents
    expect(p.lists[1]).toEqual([{ format: "decimal", text: "%1)" }, { format: "lowerLetter", start: 3 }]);
  });

  it("knows a list by its markers when the style sheet is gone", () => {
    const p = read(item("l4 level1 lfo9", "a)", "One"));
    expect(p.lists).toEqual([[{ format: "lowerLetter", text: "%1)" }]]);
  });

  it("maps headings and the title, and leaves their look to the document", () => {
    const p = read(word(`<p class=MsoTitle>Plan</p><h1>Costs <i>now</i></h1><p class=MsoNormal align=center style='text-align:center'>Text</p>`));
    expect([at(p, 0).named, at(p, 1).named, at(p, 2).named]).toEqual(["title", "heading 1", undefined]);
    expect(at(p, 1).runs).toEqual([
      { text: "Costs ", style: {} },
      { text: "now", style: { italic: true } },
    ]);
    expect(at(p, 2).para).toMatchObject({ align: "center", spaceBeforePx: 0 });
    expect(at(p, 2).para.spaceAfterPx).toBeCloseTo(10.67, 1);
    expect(at(p, 2).runs[0]!.style.fontSizePx).toBeCloseTo(14.67, 1);
    expect(at(p, 2).runs[0]!.style.fontFamily).toBe('"Calibri", sans-serif');
  });

  it("keeps empty paragraphs and tabs, and joins the lines of the source", () => {
    const p = read(word(`<p class=MsoNormal>One line\nof text<span style='mso-tab-count:1'>    </span>x</p>\n<p class=MsoNormal><o:p>&nbsp;</o:p></p>\n<p class=MsoNormal>End</p>`));
    expect(texts(p)).toEqual(["One line of text\tx", "", "End"]);
  });

  it("counts pictures that are only on the other computer's disk", () => {
    expect(read(word(`<p class=MsoNormal>A<img width=100 height=80 src="file:///C:/Temp/image001.png">b</p>`)).missingImages).toBe(1);
  });
});

describe("Google Docs", () => {
  const span = (text: string, css = ""): string =>
    `<span style="font-size:11pt;font-family:Arial,sans-serif;color:#000000;background-color:transparent;font-weight:400;font-style:normal;text-decoration:none;vertical-align:baseline;white-space:pre-wrap;${css}">${text}</span>`;
  const docs = (body: string): string => `<meta charset="utf-8"><b style="font-weight:normal;" id="docs-internal-guid-0a1b">${body}</b>`;

  it("isn't bold for the element that wraps everything", () => {
    const p = read(docs(`<p dir="ltr" style="margin-top:0pt;margin-bottom:0pt;">${span("Plain ")}${span("strong", "font-weight:700;")}</p><br><p dir="ltr">${span("Next")}</p>`));
    expect(texts(p)).toEqual(["Plain strong", "", "Next"]);
    expect(at(p, 0).runs.map((r) => r.style.bold)).toEqual([false, true]);
    expect(at(p, 0).runs[0]!.style.highlightColor).toBeUndefined();
  });

  it("nests the lists that stand next to their items", () => {
    const li = (level: number, type: string, text: string): string => `<li dir="ltr" style="list-style-type:${type};" aria-level="${level}"><p dir="ltr" role="presentation">${span(text)}</p></li>`;
    const p = read(docs(`<ol style="margin-top:0;">${li(1, "decimal", "One")}<ol>${li(2, "lower-alpha", "Deeper")}</ol>${li(1, "decimal", "Two")}</ol>`));
    expect(p.blocks.map((b) => (b as PastedText).list)).toEqual([{ list: 0, level: 0 }, { list: 0, level: 1 }, { list: 0, level: 0 }]);
    expect(p.lists).toEqual([[{ format: "decimal" }, { format: "lowerLetter" }]]);
  });

  it("reads superscript from the CSS", () => {
    expect(at(read(span("2", "vertical-align:super;")), 0).runs[0]!.style.verticalAlign).toBe("super");
  });
});

describe("Excel", () => {
  const excel = `<html xmlns:x="urn:schemas-microsoft-com:office:excel"><head><style>
<!--table {mso-displayed-decimal-separator:"\\.";}
td {padding-top:1px; color:black; font-size:11.0pt; font-family:Calibri, sans-serif; text-align:general; vertical-align:bottom;}
.xl65 {font-weight:700; background:#D9E1F2; mso-pattern:black none;}
--></style></head><body><table border="0" width="192" style="border-collapse:collapse;width:144pt"><!--StartFragment-->
 <col width="64" style="width:48pt"><col width="128" style="width:96pt">
 <tr height="20"><td class="xl65" width="64">Item</td><td class="xl65">Price</td></tr>
 <tr><td>Desk</td><td align="right">120.50</td></tr>
 <tr><td colspan="2"></td></tr>
<!--EndFragment--></table></body></html>`;

  it("is a table with its widths, colours and alignment", () => {
    const t = read(excel).blocks[0] as PastedTable;
    expect(t.kind).toBe("table");
    expect(t.widthsPx).toEqual([64, 128]);
    expect(t.rows.map((r) => r.map((c) => c.blocks.map((b) => (b as PastedText).runs.map((x) => x.text).join("")).join("|")))).toEqual([["Item", "Price"], ["Desk", "120.50"], [""]]);
    expect(t.rows[0]![0]).toMatchObject({ shading: "#d9e1f2" });
    expect((t.rows[0]![0]!.blocks[0] as PastedText).runs[0]!.style).toMatchObject({ bold: true, color: "#000000" });
    expect((t.rows[1]![1]!.blocks[0] as PastedText).para.align).toBe("right");
    expect(t.rows[2]![0]!.colSpan).toBe(2);
    expect(t.rows[0]![0]!.vAlign).toBeUndefined();
  });
});

describe("web pages", () => {
  it("takes a piece of a line as a piece of a line", () => {
    const p = read(`<span style="color: rgb(32, 33, 34); font-family: sans-serif; font-size: 16px; background-color: rgb(255, 255, 255); display: inline !important;">a <b>word</b></span>`);
    expect(p.inline).toBe(true);
    expect(at(p, 0).runs).toEqual([
      { text: "a ", style: { color: "#202122", fontSizePx: 16 } },
      { text: "word", style: { color: "#202122", fontSizePx: 16, bold: true } },
    ]);
  });

  it("drops the colours of a dark page, scripts and links that run code", () => {
    const p = read(`<p style="color: rgb(236, 236, 236)">Light <a href="javascript:alert(1)">x</a><script>bad()</script> <a href="https://example.org/a" style="color:#06c">site</a></p>`);
    expect(texts(p)).toEqual(["Light x site"]);
    expect(at(p, 0).runs.map((r) => r.style)).toEqual([{}, {}, {}, { link: "https://example.org/a" }]);
  });

  it("reads lists, quotes, rules and code", () => {
    const p = read(`<ul><li>One<ul><li>In</li></ul></li><li><p>Two</p><p>more</p></li></ul><blockquote><p>Said</p></blockquote><hr><pre>a\n  b</pre>`);
    expect(texts(p)).toEqual(["One", "In", "Two", "more", "Said", "", "a\v  b"]);
    expect(p.blocks.slice(0, 4).map((b) => (b as PastedText).list?.level)).toEqual([0, 1, 0, undefined]);
    expect(at(p, 5).para.borders?.bottom).toBeDefined();
  });

  it("goes on with a list that every item has to itself", () => {
    const p = read(`<ol start="1"><li>A</li></ol><ol start="2"><li>B</li></ol><p>x</p><ol><li>C</li></ol>`);
    expect(p.blocks.map((b) => (b as PastedText).list?.list)).toEqual([0, 0, undefined, 1]);
  });

  it("takes tables that only place things apart, and keeps the pictures that are in the page", () => {
    const p = read(`<table role="presentation"><tr><td>Left</td><td>Right</td></tr></table><img src="data:image/png;base64,AAAA" width="40"><img src="https://example.org/x.png"><img src="https://example.org/count.gif" width="1" height="1">`);
    expect(texts(p)).toEqual(["Left", "Right", "[image]"]);
    expect(p.blocks[2]).toMatchObject({ widthPx: 40 });
    expect(p.missingImages).toBe(1);
  });

  it("has nothing for an empty page", () => {
    expect(readPasted(dom("<div> </div>"), "")).toBeNull();
  });
});
