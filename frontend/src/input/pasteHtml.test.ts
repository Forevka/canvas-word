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
    const merged = tableOf(word(`${cells}<tr><td colspan="2">c</td></tr>`).replace("<table", '<table width="80%"'));
    expect(merged).toMatchObject({ percent: 80, rows: [[{ widthPercent: 30 }, { widthPercent: 70 }], [{ colSpan: 2 }]] });
  });

  it("reads margins in capitals and with sums", () => {
    const at = (margin: string): PastedTable => tableOf(`<table style="margin: ${margin}"><tr><td>a</td><td>b</td></tr></table>`);
    expect(at("0 AUTO").align).toBe("center");
    expect(at("calc(1px + 2px) auto").align).toBe("center");
    expect(at("0 0 0 calc(1px + 2px)").align).toBeUndefined();
  });

  it("isn't slow with lines that are said at length", () => {
    const long = `1px solid ${"x ".repeat(480)}`;
    const html = `<table>${`<tr>${`<td style="border:${long};border-top:${long};border-color:${long};margin:${long}">a</td>`.repeat(20)}</tr>`.repeat(100)}</table>`;
    const from = performance.now();
    expect(tableOf(html).rows).toHaveLength(100);
    expect(performance.now() - from).toBeLessThan(3000);
  });
});

describe("the look of a table", () => {
  const tableOf = (html: string): PastedTable => read(html).blocks[0] as PastedTable;
  const paddings = (html: string): unknown[] => tableOf(html).rows.flat().map((c) => c.padding && [c.padding.top, c.padding.right, c.padding.bottom, c.padding.left]);

  it("has the padding that its cells say, or the table for all", () => {
    const two = (css: string, attrs = ""): string => `<table ${attrs}><tr><td style="${css}">a</td><td>b</td></tr></table>`;
    expect(paddings(two("padding: 5.0pt 15.0pt 2.5pt 10.0pt"))).toEqual([[6.67, 20, 3.33, 13.33], undefined]);
    expect(paddings(two("padding: 6px 13px"))[0]).toEqual([6, 13, 6, 13]);
    expect(paddings(two("padding: 4px; padding-left: 0"))[0]).toEqual([4, 4, 4, 0]);
    expect(paddings(two("padding: 0.5em 1rem"))[0]).toEqual([8, 16, 8, 16]);
    expect(paddings(two("padding-top: 3px"))[0]).toEqual([3, undefined, undefined, undefined]);
    expect(paddings(two("padding: 900px"))[0]).toEqual([48, 48, 48, 48]);
    expect(paddings(two("padding: 5%"))).toEqual([undefined, undefined]);
    expect(paddings(two("padding: 1px", 'cellpadding="10"'))).toEqual([[1, 1, 1, 1], [10, 10, 10, 10]]);
  });

  it("has the padding of our cells for Excel, which has some only for browsers", () => {
    const html = `<html xmlns:x="urn:schemas-microsoft-com:office:excel"><head><style>td {padding-top:1px; padding-right:1px; padding-left:1px; mso-ignore:padding;}</style></head><body><table><tr><td style="mso-ignore:colspan">a</td><td>b</td></tr></table></body></html>`;
    expect(paddings(html)).toEqual([undefined, undefined]);
    expect(paddings(html.replace("mso-ignore:padding;", ""))).toEqual([[1, 1, undefined, 1], [1, 1, undefined, 1]]);
  });

  it("has the height of its rows, exactly if Word says so", () => {
    const t = tableOf(`<table><tr style="height:30.0pt"><td>a</td><td>b</td></tr><tr style="height:35.0pt;mso-height-rule:exactly"><td>c</td></tr><tr height="20"><td>d</td></tr>
      <tr style="height:0pt"><td>e</td></tr><tr height="50%"><td>f</td></tr><tr style="height:90000px"><td>g</td></tr></table>`);
    expect(t.heights).toEqual([{ value: 40, rule: "atLeast" }, { value: 46.67, rule: "exact" }, { value: 20, rule: "atLeast" }, undefined, undefined, { value: 2112, rule: "atLeast" }]);
    expect(tableOf("<table><tr><td>a</td><td>b</td></tr></table>")).not.toHaveProperty("heights");
    // Without the padding, as Word counts it.
    const padded = (row: string, name = ""): unknown => tableOf(`<table class="${name}"><tr style="${row}"><td style="padding:6px">a</td><td style="padding:2px">b</td></tr></table>`).heights;
    expect(padded("height:48px")).toEqual([{ value: 36, rule: "atLeast" }]);
    expect(padded("height:10px")).toBeUndefined();
    for (const word of [padded("height:36.0pt", "MsoTableGrid"), padded("height:36pt;mso-height-rule:at-least")]) expect(word).toEqual([{ value: 48, rule: "atLeast" }]);
  });

  it("has the colour of a row in all of its cells but those with one of their own", () => {
    const t = tableOf(`<table><tr style="background:#1f3864;color:#ffffff"><td>a</td><td style="background-color:#ffffff">b</td><td bgcolor="#ff0000">c</td><td style="background:transparent">d</td></tr><tr bgcolor="#eeeeee"><td>e</td></tr><tr><td>f</td></tr></table>`);
    expect(t.rows.map((r) => r.map((c) => c.shading))).toEqual([["#1f3864", undefined, "#ff0000", "#1f3864"], ["#eeeeee"], [undefined]]);
  });

  it("keeps light text where the cell is coloured, and not on white", () => {
    const colors = (row: string, cell = ""): unknown[] =>
      tableOf(`<table><tr style="color:#ffffff;${row}"><td style="${cell}">a<b>b</b></td><td>c</td></tr></table>`).rows[0]!.map((c) => (c.blocks[0] as PastedText).runs.map((r) => r.style.color));
    expect(colors("background:#1f3864")).toEqual([["#ffffff", "#ffffff"], ["#ffffff"]]);
    expect(colors("", "background:#1f3864")).toEqual([["#ffffff", "#ffffff"], [undefined]]);
    expect(colors("background:#1f3864", "background:#ffffff")).toEqual([[undefined, undefined], ["#ffffff"]]);
    expect(colors("background:#eeeeee")).toEqual([[undefined, undefined], [undefined]]);
  });

  it("keeps no light text from a table in a cell, whose colour doesn't come along", () => {
    const button = (cell: string, text: string): unknown =>
      (tableOf(`<table><tr><td>Hello</td><td style="${cell}"><table><tr><td style="background:#0078d4;color:#ffffff">${text}</td><td style="color:#ffffff">x</td></tr></table></td></tr></table>`).rows[0]![1]!.blocks[0] as PastedText).runs.map((r) => r.style.color);
    for (const text of ["Open", '<span style="color:#ffffff">Open</span>']) {
      expect(button("", text)).toEqual([undefined]);
      expect(button("background:#eeeeee", text)).toEqual([undefined]);
      expect(button("background:#1f3864", text)).toEqual(["#ffffff"]);
    }
    expect(button("", '<span style="background:#000000">Open</span>')).toEqual(["#ffffff"]);
  });

  it("loses a dark colour behind dark text", () => {
    const cell = (inside: string, fill = "#1f3864"): unknown => {
      const c = tableOf(`<table><tr style="background:${fill}"><td>${inside}</td><td></td></tr></table>`).rows[0]![0]!;
      return [c.shading, ...c.blocks.flatMap((b) => (b.kind === "text" ? b.runs.map((r) => r.style.color) : []))];
    };
    expect(cell("Name")).toEqual([undefined, undefined]);
    expect(cell('<table bgcolor="#ffffff"><tr><td>Box</td></tr></table>')).toEqual([undefined, undefined]);
    expect(cell('<div style="background:#ffffff;color:#333333">Box</div>', "#222222")).toEqual([undefined, "#333333"]);
    expect(cell('<p style="color:#ffffff">Hello</p><p>Box</p>')).toEqual([undefined, undefined, undefined]);
    expect(cell('<p style="color:#ffffff">Hello</p><p><a href="https://example.com">Box</a></p>')).toEqual([undefined, undefined, undefined]);
    expect(cell('<span style="color:#ffffff">Hello</span>')).toEqual(["#1f3864", "#ffffff"]);
    expect(cell('<span style="background:#ffff00">Hello</span>')).toEqual(["#1f3864", undefined]);
    expect(cell("")).toEqual(["#1f3864"]);
    expect(cell("Late", "#ff0000")).toEqual(["#ff0000", undefined]);
  });

  it("has no text that can't be told from what is behind it, whatever that is", () => {
    const [none, dark, grey, light] = ["", "#1f3864", "#222222", "#eeeeee"];
    const isLight = (hex: string): boolean => Number.parseInt(hex.slice(1, 3), 16) > 128;
    let seen = 0;
    for (const row of [none, dark, light]) for (const td of [none, dark, grey, light]) for (const box of [none, dark, "#ffffff"]) for (const mark of [none, "#000000", "#ffff00"]) for (const ink of [none, "#ffffff", "#333333"]) {
      const says = (name: string, value: string): string => (value ? `${name}:${value};` : "");
      const inner = `<span style="${says("background", mark)}${says("color", ink)}">Box</span>`;
      const html = `<table><tr style="${says("background", row)}"><td style="${says("background", td)}"><table><tr><td style="${says("background", box)}">${inner}</td></tr></table></td><td></td></tr></table>`;
      const cell = tableOf(html).rows[0]![0]!;
      const style = (cell.blocks[0] as PastedText).runs[0]!.style;
      expect(isLight(style.color ?? "#202124"), html).toBe(!isLight(style.highlightColor ?? cell.shading ?? "#ffffff"));
      seen++;
    }
    expect(seen).toBe(324);
  });

  it("has formulas that can be read on what is behind them", () => {
    const cell = (style: string): unknown => {
      const html = `<table><tr><td style="${style}"><math><mi>x</mi></math></td><td></td></tr></table>`;
      const c = (readPasted(dom(html), html, pasteMath)!.blocks[0] as PastedTable).rows[0]![0]!;
      const [run] = (c.blocks[0] as PastedText).runs;
      expect(run!.style.equation).toBeDefined();
      return [c.shading, run!.style.color];
    };
    expect(cell("background:#1f3864;color:#ffffff")).toEqual(["#1f3864", "#ffffff"]);
    expect(cell("background:#1f3864")).toEqual([undefined, undefined]);
    expect(cell("color:#ffffff")).toEqual([undefined, undefined]);
  });

  it("stands as far in as it says, and has its first column on the right in Arabic or Hebrew", () => {
    const table = (attrs: string): string => `<table ${attrs}><tr><td>a</td><td>b</td></tr></table>`;
    expect(tableOf(table('style="margin-left:36.0pt"'))).toMatchObject({ indentPx: 48 });
    expect(tableOf(table('style="margin:0 0 0 20px"'))).toMatchObject({ indentPx: 20 });
    expect(tableOf(table('style="margin:0 auto"'))).not.toHaveProperty("indentPx");
    const word = tableOf(`<div align="right">${table('dir="rtl"')}</div>`);
    expect(word).toMatchObject({ rightToLeft: true });
    expect(word.align).toBeUndefined();
    expect(tableOf(table('style="direction:rtl; margin:0 auto"'))).toMatchObject({ rightToLeft: true, align: "center" });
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
    expect(said(p)).toEqual(["Let $\\sum_{i}^{n} \\alpha_{i} + \\frac{a}{2} + \\sin x$ be", "y"]);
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

describe("notes", () => {
  /** As Word puts them on the clipboard; `mark` is what stands for the note. */
  const ref = (kind: "ftn" | "edn", n: number, mark = `[${n}]`): string =>
    `<a style="mso-${kind === "ftn" ? "footnote" : "endnote"}-id:${kind}${n}" href="#_${kind}${n}" name="_${kind}ref${n}" title=""><span class="MsoFootnoteReference"><span style="mso-special-character:footnote"><![if !supportFootnotes]><span class="MsoFootnoteReference"><span style="font-size:11.0pt">${mark}</span></span><![endif]></span></span></a>`;
  const list = (kind: "footnote" | "endnote", ...notes: string[]): string =>
    `<div style="mso-element:${kind}-list"><![if !supportFootnotes]><br clear="all"><hr align="left" size="1" width="33%"><![endif]>${notes.join("")}</div>`;
  const note = (kind: "ftn" | "edn", n: number, body: string, mark = `[${n}]`): string =>
    `<div style="mso-element:${kind === "ftn" ? "footnote" : "endnote"}" id="${kind}${n}"><p class="MsoFootnoteText"><a style="mso-footnote-id:${kind}${n}" href="#_${kind}ref${n}" name="_${kind}${n}" title=""><span class="MsoFootnoteReference">${mark}</span></a> ${body}</p></div>`;
  const said = (p: Pasted): Record<string, string[]> => Object.fromEntries(Object.entries(p.notes ?? {}).map(([key, n]) => [`${n.kind} ${key}`, texts({ ...p, blocks: n.blocks })]));
  const refs = (p: Pasted): unknown[] => p.blocks.flatMap((b) => (b.kind === "text" ? b.runs.flatMap((r) => (r.style.footnoteRef || r.style.endnoteRef ? [[r.text, r.style.footnoteRef ?? r.style.endnoteRef]] : [])) : []));

  it("of Word are notes, and not text at the end", () => {
    const p = read(`<p class="MsoNormal">One${ref("ftn", 1)} two${ref("edn", 1, "[i]")}.</p>${list("footnote", note("ftn", 1, "See <i>there</i>."))}${list("endnote", note("edn", 1, "At the end.", "[i]"))}`);
    expect(texts(p)).toEqual(["One1 twoi."]);
    expect(refs(p)).toEqual([["1", "f1"], ["i", "e1"]]);
    expect(said(p)).toEqual({ "footnote f1": ["See there."], "endnote e1": ["At the end."] });
    expect(p.inline).toBe(true);
    expect(at(p, 0).runs[1]!.style).toMatchObject({ verticalAlign: "super" });
    expect(at(p, 0).runs[1]!.style.link).toBeUndefined();
  });

  it("of LibreOffice as well, and one with a mark of its own keeps that", () => {
    const p = read(`<p>One<a class="sdfootnoteanc" name="sdfootnote1anc" href="#sdfootnote1sym"><sup>1</sup></a> two</p><div id="sdfootnote1"><p class="sdfootnote"><a class="sdfootnotesym" name="sdfootnote1sym" href="#sdfootnote1anc">1</a>A note</p></div>`);
    expect([texts(p), said(p)]).toEqual([["One1 two"], { "footnote f1": ["A note"] }]);
    const own = read(`<p>One${ref("ftn", 1, "*")}</p>${list("footnote", note("ftn", 1, "A note", "*"))}`);
    expect(at(own, 0).runs[1]).toMatchObject({ text: "*", style: { footnoteRef: "f1", noteMark: true } });
    expect(said(own)).toEqual({ "footnote f1": ["* A note"] });
  });

  it("in brackets are the program's, whatever they are numbered with", () => {
    const marks = ["a", "b", "c", "\u2020"];
    const p = read(`<p>One${marks.map((m, i) => ref("ftn", i + 1, `[${m}]`)).join(" ")}</p>${list("footnote", ...marks.map((m, i) => note("ftn", i + 1, `Note ${m}`, `[${m}]`)))}`);
    expect(at(p, 0).runs.filter((r) => r.style.footnoteRef).map((r) => [r.text, r.style.noteMark])).toEqual(marks.map((m) => [m, undefined]));
    expect(Object.values(said(p)).flat()).toEqual(marks.map((m) => `Note ${m}`));
  });

  it("in a heading and a table, and the same one twice", () => {
    const p = read(`<h1>Top${ref("ftn", 1)}</h1><table><tr><td>a${ref("ftn", 2)}</td><td>b${ref("ftn", 1)}</td></tr></table>${list("footnote", note("ftn", 1, "First"), note("ftn", 2, "Second"))}`);
    expect(refs(p)).toEqual([["1", "f1"]]);
    const cells = (p.blocks[1] as PastedTable).rows[0]!.map((c) => (c.blocks[0] as PastedText).runs[1]!.style.footnoteRef);
    expect(cells).toEqual(["f2", "f1"]);
    expect(said(p)).toEqual({ "footnote f1": ["First"], "footnote f2": ["Second"] });
  });

  it("lose nothing: those without a number in the text, without a text, or with a picture stay as they come", () => {
    expect(texts(read(`<p>One</p>${list("footnote", note("ftn", 1, "Alone"))}`)).join("|")).toContain("[1] Alone");
    expect(texts(read(`<p>One${ref("ftn", 1)}</p>`))).toEqual(["One[1]"]);
    const picture = read(`<p>One${ref("ftn", 1)}</p>${list("footnote", note("ftn", 1, 'See <img src="data:image/png;base64,AAAA" width="20" height="20">'))}`);
    expect(picture.notes).toBeUndefined();
    expect(picture.blocks.some((b) => b.kind === "image")).toBe(true);
    const unseen = read(`<p>One</p><p style="display:none">x${ref("ftn", 1)}</p>${list("footnote", note("ftn", 1, "Hidden number"))}`);
    expect(texts(unseen).join("|")).toContain("Hidden number");
    const around = read(`<div id="ftn1"><p>All of it${ref("ftn", 1)}</p></div>`);
    expect(texts(around).join("|")).toContain("All of it");
  });
});

describe("Word's comments", () => {
  const on = (n: number, text: string, more = ""): string => `<a style="mso-comment-reference:AL_${n};mso-comment-date:20240131T1405${more}">${text}</a>`;
  const mark = (n: number): string => `<span class="MsoCommentReference"><span style="font-size:8.0pt"><![if !supportAnnotations]><a class="msocomanchor" id="_anchor_${n}" href="#_msocom_${n}" name="_msoanchor_${n}">[AL${n}]</a><![endif]></span></span>`;
  const comment = (n: number, by: string, body: string): string =>
    `<div style="mso-element:comment"><![if !supportAnnotations]><div id="_com_${n}" class="msocomtxt"><![endif]><span style="mso-comment-author:'${by}'"><![if !supportAnnotations]><a name="_msocom_${n}"></a><![endif]></span><p class="MsoCommentText"><span class="MsoCommentReference"><a href="#_msoanchor_${n}" class="msocomoff">[AL${n}]</a></span>${body}</p></div></div>`;

  it("are read with who wrote them, and what they are about", () => {
    const p = read(`<p class="MsoNormal">One ${on(1, "two <b>three</b>")}${mark(1)}${on(2, "", ";mso-comment-parent:1")}${mark(2)} four</p><div style="mso-element:comment-list"><hr class="msocomoff">${comment(1, "Ada King", "Is that <i>so</i>?")}${comment(2, "Bob", "Yes")}</div>`);
    expect(texts(p)).toEqual(["One two three four"]);
    expect(at(p, 0).comments).toEqual([{ key: "1", start: 4, end: 13 }, { key: "2", start: 13, end: 13 }]);
    expect(p.comments).toEqual({
      1: { author: "Ada King", createdAt: new Date(2024, 0, 31, 14, 5).getTime(), text: "Is that so?" },
      2: { author: "Bob", createdAt: new Date(2024, 0, 31, 14, 5).getTime(), text: "Yes", parent: "1" },
    });
  });

  const picture = '<img src="data:image/png;base64,AAAA" width="20" height="20">';
  /** What there is, and the pieces that comment 1 is about. */
  const about = (html: string): string[] => {
    const p = read(`${html}<div style="mso-element:comment-list">${comment(1, "Ada", "This")}</div>`);
    expect(Object.keys(p.comments ?? {})).toEqual(["1"]);
    return p.blocks.map((b) => (b.kind === "text" ? [b.runs.map((r) => r.text).join(""), ...(b.comments ?? []).map((c) => `${c.start}-${c.end}`)].join(" ") : b.kind));
  };

  it("before a picture aren't about what comes after it", () => {
    expect(about(`<p>${on(1, "One")} two ${picture}three four</p>`)).toEqual(["One two 0-3", "image", "three four"]);
  });

  it("around a picture are about the text on both sides", () => {
    expect(about(`<p>One ${on(1, `two ${picture} three`)} four</p>`)).toEqual(["One two 4-8", "image", "three four 0-5"]);
  });

  it("on nothing but a picture go to the text beside it, or else the nearest", () => {
    expect(about(`<p>One ${on(1, picture)} two</p>`)).toEqual(["One 4-4", "image", "two 0-0"]);
    expect(about(`<p>One</p><p>${on(1, picture)}</p><p>two</p>`)).toEqual(["One 3-3", "image", "two"]);
    expect(about(`<p>${on(1, picture)}</p><p>two</p>`)).toEqual(["image", "two 0-0"]);
    expect(about(`<p>One</p><p>${on(1, '<img src="file:///a.png" width="20" height="20">')}</p>`)).toEqual(["One 3-3"]);
    expect(about(`<p>${on(1, picture)}</p>`)).toEqual(["image", " 0-0"]);
  });

  describe("as Word 16 writes them", () => {
    const body = `<div class=WordSection1>

<p class=MsoNormal>A note <a style='mso-footnote-id:ftn1'
href="#_ftn1" name="_ftnref1" title=""><span class=MsoFootnoteReference><span
style='mso-special-character:footnote'><![if !supportFootnotes]><span
class=MsoFootnoteReference><span style='font-size:12.0pt'>[a]</span></span><![endif]></span></span></a>and
a <a style='mso-comment-reference:f_1;mso-comment-date:20261229T1348'>remark</a><span
class=MsoCommentReference><span style='mso-ansi-font-size:12.0pt'><![if !supportAnnotations]><a class=msocomanchor
id="_anchor_1" href="#_msocom_1" language=JavaScript
name="_msoanchor_1">[f1]</a><![endif]><span style='mso-special-character:comment'>&nbsp;</span></span></span>.</p>

<p class=MsoNormal><a style='mso-comment-reference:f_2;mso-comment-date:20261229T1348'>Last
</a><a style='mso-footnote-id:ftn2' href="#_ftn2" name="_ftnref2" title=""><span
style='mso-comment-continuation:2'><span class=MsoFootnoteReference><span
style='mso-special-character:footnote'><![if !supportFootnotes]><span
class=MsoFootnoteReference><span style='font-size:12.0pt'>[b]</span></span><![endif]></span></span></span></a><a
style='mso-footnote-id:ftn3' href="#_ftn3" name="_ftnref3" title=""><span
style='mso-comment-continuation:2'><span class=MsoFootnoteReference><span
style='mso-special-character:footnote'><![if !supportFootnotes]><span
class=MsoFootnoteReference><span style='font-size:12.0pt'>[c]</span></span><![endif]></span></span></span></a><span
style='mso-comment-continuation:2'>line.</span><span class=MsoCommentReference><span
style='mso-ansi-font-size:12.0pt'><![if !supportAnnotations]><a
class=msocomanchor id="_anchor_2" href="#_msocom_2" language=JavaScript
name="_msoanchor_2">[f2]</a><![endif]><span style='mso-special-character:comment'>&nbsp;</span></span></span></p>

</div>

<div style='mso-element:footnote-list'><![if !supportFootnotes]><br clear=all>

<hr align=left size=1 width="33%">

<![endif]>
${["The first", "More 2", "More 1"].map((said, i) => `
<div style='mso-element:footnote' id=ftn${i + 1}>

<p class=MsoFootnoteText><a style='mso-footnote-id:ftn${i + 1}' href="#_ftnref${i + 1}"
name="_ftn${i + 1}" title=""><span class=MsoFootnoteReference><span style='mso-special-character:
footnote'><![if !supportFootnotes]><span class=MsoFootnoteReference><span
style='font-size:10.0pt'>[${"abc"[i]}]</span></span><![endif]></span></span></a> ${said}.</p>

</div>
`).join("")}
</div>

<div style='mso-element:comment-list'><![if !supportAnnotations]>

<hr class=msocomoff align=left size=1 width="33%">

<![endif]>
${["Is\nthis right?", "And\nthis?"].map((said, i) => `
<div style='mso-element:comment'><![if !supportAnnotations]>

<div id="_com_${i + 1}" class=msocomtxt language=JavaScript><![endif]><span style='mso-comment-author:
Jane Sample;mso-comment-providerid:None;mso-comment-userid:Jane Sample'><![if !supportAnnotations]><a
name="_msocom_${i + 1}"></a><![endif]></span>

<p class=MsoCommentText><span class=MsoCommentReference><span style='font-size:
8.0pt'><span style='mso-special-character:comment'>&nbsp;<![if !supportAnnotations]><a
href="#_msoanchor_${i + 1}" class=msocomoff>[f${i + 1}]</a><![endif]></span></span></span>${said}</p>

<![if !supportAnnotations]></div>

<![endif]></div>
`).join("")}
</div>`;
    /** What a comment is about, from its first piece to its last. */
    const whole = (p: Pasted, i: number, key: string): string => {
      const mine = at(p, i).comments!.filter((c) => c.key === key);
      return texts(p)[i]!.slice(mine[0]!.start, mine.at(-1)!.end);
    };

    it("go on after the notes that are in them, and nothing of Word's own marks is left", () => {
      const p = read(body);
      expect(texts(p)).toEqual(["A note aand a remark.", "Last bcline."]);
      expect(p.blocks.flatMap((b) => (b as PastedText).runs.filter((r) => r.style.footnoteRef).map((r) => [r.text, r.style.footnoteRef, r.style.noteMark]))).toEqual([["a", "f1", undefined], ["b", "f2", undefined], ["c", "f3", undefined]]);
      expect(Object.values(p.notes!).map((n) => texts({ ...p, blocks: n.blocks }))).toEqual([["The first."], ["More 2."], ["More 1."]]);
      expect(Object.values(p.comments!).map((c) => [c.author, c.text])).toEqual([["Jane Sample", "Is this right?"], ["Jane Sample", "And this?"]]);
      expect([whole(p, 0, "1"), whole(p, 1, "2")]).toEqual(["remark", "Last bcline."]);
    });

    it("can end with a note, and go on in the next paragraph", () => {
      const goesOn = "<span\nstyle='mso-comment-continuation:2'>line.</span>";
      expect(whole(read(body.replace(goesOn, "")), 1, "2")).toBe("Last bc");
      const p = read(body.replace(goesOn, `${goesOn}</p>\n\n<p class=MsoNormal><span style='mso-comment-continuation:2'>More</span> of it`));
      expect(at(p, 2).comments).toEqual([{ key: "2", start: 0, end: 4 }]);
    });

    it("can end with the same note as another one", () => {
      const inside = "<span\nstyle='mso-comment-continuation:2'><span class=MsoFootnoteReference>";
      const p = read(body
        .replace("mso-comment-date:20261229T1348'>Last\n</a>", "mso-comment-date:20261229T1348'>La</a><a style='mso-comment-reference:f_1'><span style='mso-comment-continuation:2'>st\n</span></a>")
        .replace(inside, "<span\nstyle='mso-comment-continuation:2'><span style='mso-comment-continuation:1'><span class=MsoFootnoteReference>")
        .replace("[b]</span></span><![endif]></span></span></span>", "[b]</span></span><![endif]></span></span></span></span>"));
      expect([whole(p, 1, "1"), whole(p, 1, "2")]).toEqual(["st b", "Last bcline."]);
    });

    it("aren't lost when only the later part of what they are about is copied", () => {
      const p = read(body.replace(/<a style='mso-comment-reference:f_2[^>]*>Last\n<\/a>/, ""));
      expect([whole(p, 1, "2"), p.comments!["2"]]).toEqual(["bcline.", { author: "Jane Sample", createdAt: 0, text: "And this?" }]);
    });
  });

  it("don't get mixed up with the note that is in them", () => {
    const p = read(`<p>One ${on(1, 'two<a href="#_ftn1" name="_ftnref1">[1]</a> three')}</p><div id="ftn1"><p><a href="#_ftnref1">[1]</a> A note</p></div><div style="mso-element:comment-list">${comment(1, "Ada", "This")}</div>`);
    expect(at(p, 0).comments).toEqual([{ key: "1", start: 4, end: 14 }]);
    expect(Object.values(p.notes!)[0]!.blocks.map((b) => b.comments)).toEqual([undefined]);
  });
});
