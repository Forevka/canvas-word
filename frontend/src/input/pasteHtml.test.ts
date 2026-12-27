// Clipboard HTML as the programs write it, with invented content.
import { describe, expect, it } from "vitest";
import { readPasted, type Pasted, type PastedTable, type PastedText } from "./pasteHtml";
import * as pasteMath from "./pasteMath";
import { mathToLatex } from "../mathml/toLatex";
import { dom } from "./test-dom";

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
    expect(at(p, 2).runs[0]!.style.fontFamily).toBe("Calibri, sans-serif");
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

describe("the lines and widths of a table", () => {
  const tableOf = (html: string): PastedTable => read(html).blocks[0] as PastedTable;
  const lines = (html: string): string[] =>
    tableOf(html).rows.flat().map((c) => (c.borders ? (["top", "right", "bottom", "left"] as const).map((s) => {
      const b = c.borders![s];
      return b ? `${b.style ?? "single"} ${Math.round(b.widthPx * 75) / 100} ${b.color}` : "-";
    }).join(", ") : "?"));
  const word = (cells: string, name = "MsoTableGrid"): string => `<html xmlns:o="urn:schemas-microsoft-com:office:office"><body><table class="${name}" border="1" style="border-collapse:collapse;border:none;mso-border-alt:solid windowtext .5pt">${cells}</table></body></html>`;

  it("reads what Word says to itself: how thin a line is, and that the cell beside has it too", () => {
    const html = word(`<tr>
      <td width="76" style="width:2.0cm;border:solid windowtext 1.0pt;mso-border-alt:solid windowtext .5pt">a</td>
      <td width="189" style="width:5.0cm;border:none;border-bottom:double blue 1.5pt;mso-border-left-alt:solid windowtext .5pt">b</td>
      <td width="113" style="width:3.0cm;border-top:dashed #00AA00 1.0pt;border-right:dot-dash red 2.25pt">c</td></tr>`);
    const thin = "single 0.5 #000000";
    expect(lines(html)).toEqual([[thin, thin, thin, thin].join(", "), `-, -, double 0.5 #0000ff, ${thin}`, "dashed 1 #00aa00, dashed 2.25 #ff0000, -, -"]);
  });

  it("knows that a table of Word's has no lines when it says nothing, and leaves it open for others", () => {
    const cells = `<tr><td width="60">a</td><td width="60">b</td></tr>`;
    expect(lines(word(cells, "MsoNormalTable"))).toEqual(["-, -, -, -", "-, -, -, -"]);
    expect(lines(`<table>${cells}</table>`)).toEqual(["?", "?"]);
    expect(lines(`<table><tr><td style="border:none">a</td><td>b</td></tr></table>`)).toEqual(["-, -, -, -", "-, -, -, -"]);
  });

  it("reads lines as browsers, Google Docs, LibreOffice and Excel write them", () => {
    const two = (css: string): string => `<table><tr><td style="${css}">a</td><td>b</td></tr></table>`;
    expect(lines(two("border-width: 0px 0px 1px; border-style: solid; border-color: rgb(1, 2, 3) rgb(4, 5, 6); border-image: initial"))[0]).toBe("-, -, single 0.75 #010203, -");
    expect(lines(two("border-left:solid #000000 1pt;border-right:solid #ff0000 1pt;border-bottom:dotted #000000 1pt;border-top:solid #000000 1pt"))[0]).toBe("single 1 #000000, single 1 #ff0000, dotted 1 #000000, single 1 #000000");
    expect(lines(two("border: 1px solid transparent; border-left: thin solid rgba(0, 0, 0, 0.5); border-right: 90pt solid #123"))[0]).toBe("-, single 6 #112233, -, single 0.75 #000000");
    expect(lines(two("border-width: 0px; border-style: solid; border-image: none"))).toEqual(["?", "?"]);
    const excel = `<html xmlns:x="urn:schemas-microsoft-com:office:excel"><head><style>td {border:none;} .xl65 {border:.5pt solid windowtext; border-left:none;}</style></head><body><table><tr><td class="xl65">a</td><td>b</td></tr></table></body></html>`;
    expect(lines(excel)).toEqual(["single 0.5 #000000, single 0.5 #000000, single 0.5 #000000, -", "-, -, -, -"]);
    expect(lines(excel.replace("xl65", "xl66").replace('class="xl65"', ""))).toEqual(["?", "?"]);
  });

  it("takes the widths of cells that don't line up from the row that Word adds for them", () => {
    const t = tableOf(word(`<tr><td width="200" colspan="2">a</td><td width="100">b</td></tr><tr><td width="80">c</td><td width="220" colspan="2">d</td></tr>
      <tr height="0"><td width="80" style="border:none"></td><td width="120" style="border:none"></td><td width="100" style="border:none"></td></tr>`));
    expect(t.rows).toHaveLength(2);
    expect(t.widthsPx).toEqual([80, 120, 100]);
    const picture = tableOf(`<table><tr><td>a</td><td>b</td></tr><tr height="0"><td><p><img src="data:image/png;base64,AAAA" width="40"></p></td><td></td></tr></table>`);
    expect(picture.rows.map((r) => r[0]!.blocks[0]!.kind)).toEqual(["text", "image"]);
  });

  it("reads where a table stands from its margins and from what is around it, but not from centred text", () => {
    const table = (attrs = ""): string => `<table ${attrs}><tr><td>a</td><td>b</td></tr></table>`;
    const align = (html: string): string | undefined => tableOf(html).align;
    expect(align(`<div align="center">${table()}</div>`)).toBe("center");
    expect(align(`<div align="right"><div>${table()}</div></div>`)).toBe("right");
    expect(align(`<center>${table()}</center>`)).toBe("center");
    expect(align(`<div style="text-align: -webkit-center">${table()}</div>`)).toBe("center");
    expect(align(table('align="center"'))).toBe("center");
    for (const margin of ["margin: 0 auto", "margin: 1em auto 2em", "margin-left: auto; margin-right: auto", "margin: 0; margin-left: auto; margin-right: auto"]) expect(align(table(`style="${margin}"`)), margin).toBe("center");
    for (const margin of ["margin-left: auto", "margin: 0 0 0 auto"]) expect(align(table(`style="${margin}"`)), margin).toBe("right");
    for (const left of [table(), table('style="margin-right: auto"'), `<div style="text-align: center">${table()}</div>`, `<div align="center"><div align="left">${table()}</div></div>`]) expect(align(left), left).toBeUndefined();
    expect((read(`<div align="center">a</div>${table()}`).blocks[1] as PastedTable).align).toBeUndefined();
  });

  it("reads widths in percent, if all are", () => {
    const cells = `<tr><td width="30%" style="width:30.0%">a</td><td style="width:70.0%">b</td></tr>`;
    expect(tableOf(word(cells).replace("<table", '<table width="80%"'))).toMatchObject({ percent: 80, rows: [[{ widthPercent: 30 }, { widthPercent: 70 }]] });
    expect(tableOf(word(cells)).percent).toBe(100);
    const mixed = tableOf(word(cells.replace("70.0%", "70pt")));
    expect(mixed.percent).toBeUndefined();
    expect(mixed.rows[0]!.map((c) => c.widthPx && Math.round(c.widthPx))).toEqual([undefined, 93]);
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

describe("formulas", () => {
  const read = (html: string): Pasted => readPasted(dom(html), html, pasteMath)!;
  /** Each as LaTeX, in $ where it is in a line. */
  const said = (p: Pasted): string[] => p.blocks.map((b) =>
    b.kind === "equation" ? mathToLatex(b.equation.root) : b.kind === "text" ? b.runs.map((r) => (r.style.equation ? `$${mathToLatex(r.style.equation.root)}$` : r.text)).join("") : b.kind);
  const square = "<math><msup><mi>x</mi><mn>2</mn></msup></math>";

  it("are read from what Word writes for itself, and not from its pictures of them", () => {
    const look = `style='font-family:"Cambria Math",serif;font-style:italic'`;
    const r = (text: string): string => `<i style='mso-bidi-font-style:\n normal'><span ${look}><m:r>${text}</m:r></span></i>`;
    const props = (name: string, more = ""): string => `<m:${name}Pr>${more}<span\n   ${look}><m:ctrlPr></m:ctrlPr></span></m:${name}Pr>`;
    const formula =
      `<m:nary>${props("nary", '<m:chr\n    m:val="&#8721;"/>')}<m:sub>${r("i")}</m:sub><m:sup>${r("n")}</m:sup><m:e><m:sSub>${props("sSub")}<m:e>${r("&#945;")}</m:e><m:sub>${r("i")}</m:sub></m:sSub></m:e></m:nary>` +
      `${r("+")}<m:f>${props("f")}<m:num>${r("a")}</m:num><m:den>${r("2")}</m:den></m:f>` +
      `${r("+")}<m:func>${props("func")}<m:fName><span ${look}><m:r><m:rPr><m:scr m:val="roman"/><m:sty\n      m:val="p"/></m:rPr>sin</m:r></span></m:fName><m:e>${r("x")}</m:e></m:func>`;
    const picture = '<![if !msEquation]><span style="font-size:12.0pt"><!--[if gte vml 1]><v:shape id="a"/><![endif]--><![if !vml]><img width=173 height=45 src="file:///C:/image004.png"><![endif]></span><![endif]>';
    const word = (xml: string): string => `<!--[if gte msEquation 12]>${xml}<![endif]-->${picture}`;
    const html = `<html xmlns:m="http://schemas.microsoft.com/office/2004/12/omml"><body><p class="MsoNormal">Let ${word(`<m:oMath>${formula}</m:oMath>`)} be</p><p class="MsoNormal">${word(`<m:oMathPara><m:oMath>${r("y")}</m:oMath></m:oMathPara>`)}</p></body></html>`;
    const p = read(html);
    expect(said(p)).toEqual(["Let $\\sum_{i}^{n} \\alpha_{i} + \\frac{a}{2} + \\mathrm{sin} x$ be", "y"]);
    expect(p.missingImages).toBe(0);
    // Without a picture after it, the text goes on.
    expect(said(read(`<p>a <!--[if gte msEquation 12]><m:oMath>${r("y")}</m:oMath><![endif]--> and b</p><p>c</p>`))).toEqual(["a $y$ and b", "c"]);
    // One that can't be read is its picture, as before.
    expect(read(html.replaceAll("m:oMath", "m:other")).missingImages).toBe(2);
    expect(readPasted(dom(html), html)!.missingImages).toBe(2);
  });

  it("are read from web pages, and only once where a page also writes them for the eye", () => {
    expect(said(read(`<p>So ${square} is</p><p style="text-align:center"><math display="block"><mi>y</mi></math></p><p>there</p>`))).toEqual(["So $x^{2}$ is", "y", "there"]);
    const katex = `<span class="katex"><span class="katex-mathml"><math><semantics><mrow><mi>x</mi></mrow><annotation encoding="application/x-tex">x</annotation></semantics></math></span><span class="katex-html" aria-hidden="true"><span class="mord">x</span></span></span>`;
    expect(said(read(`<p>So ${katex} is</p>`))).toEqual(["So $x$ is"]);
    expect(read(`<p>So <math></math> is</p>`).inline).toBe(true);
    expect(said(read(`<p>a <math></math>b</p>`))).toEqual(["a b"]);
  });

  it("stand in the line in a heading and in a cell", () => {
    expect(said(read(`<h1>The ${square} rule</h1>`))).toEqual(["The $x^{2}$ rule"]);
    const { rows } = read(`<table><tr><td>${square}</td><td><math display="block"><mi>y</mi></math></td></tr></table>`).blocks[0] as PastedTable;
    expect(rows[0]!.map((c) => (c.blocks[0] as PastedText).runs.map((r) => [r.text, r.style.equation?.display]))).toEqual([[["\uFFFC", false]], [["\uFFFC", false]]]);
  });

  it("are never a character that says nothing", () => {
    expect(said(read("<p>See \uFFFC here</p>"))).toEqual(["See here"]);
  });

  it("don't bring in what isn't a formula, however deep it is", () => {
    const deep = "<m:e>".repeat(100_000);
    expect(pasteMath.fromWord(`<m:oMath>${deep}</m:oMath>`)).toBeNull();
    expect(pasteMath.fromWord("<m:oMath></m:oMath>")).toBeNull();
    const start = performance.now();
    expect(pasteMath.fromWord("<m:oMath>".repeat(100_000))).toBeNull(); // slow if each looks for its end
    expect(performance.now() - start).toBeLessThan(5000);
    const field = pasteMath.fromWord('<m:oMath><w:r><w:instrText>DDEAUTO cmd</w:instrText></w:r><m:other a="1"/><m:r>x</m:r></m:oMath>');
    expect(JSON.stringify(field)).not.toMatch(/DDE|other|omml/);
  });
});

describe("our own", () => {
  it("brings fields and what cross-references point at, if they are what they should be", () => {
    const p = read(`<h2 data-cw-targets='[{"name":"_Ref1","start":0,"end":8},{"name":"mine","start":0,"end":3},{"name":"_Ref2","start":5,"end":1}]'>Figure <span data-cw-field="f1| SEQ Figure ">1</span></h2><p data-cw-targets="nonsense">x</p>`);
    expect(p.fields).toEqual({ f1: " SEQ Figure " });
    expect(at(p, 0).runs).toEqual([{ text: "Figure ", style: {} }, { text: "1", style: { fieldId: "f1" } }]);
    expect(at(p, 0).targets).toEqual([{ name: "_Ref1", start: 0, end: 8 }]);
    expect(at(p, 1).targets).toBeUndefined();
  });
});
