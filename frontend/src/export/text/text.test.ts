import { describe, expect, it } from "vitest";
import {
  blankDocument,
  defaultListDefinition,
  numberListDefinition,
  resolveStyle,
  DEFAULT_CHAR_STYLE,
  DEFAULT_PARA_STYLE,
  type Block,
  type CharStyle,
  type Document,
  type FieldDef,
  type FieldSpec,
  type ParaStyle,
  type Paragraph,
  type Run,
  type TableCell,
} from "@cw/shared";
import { latexToMath } from "../../mathml/latex";
import { sampleDoc } from "../../model/sampleDoc";
import { exportText } from ".";
import { documentToHtml } from "./html";
import { documentToMarkdown } from "./markdown";
import { documentToText } from "./plain";

const blank = blankDocument();
const sheet = blank.stylesheet!;
const after = resolveStyle(sheet, sheet.defaultStyleId).para.spaceAfterPx;
let n = 0;
const r = (text: string, style: Partial<CharStyle> = {}): Run => ({ text, style: { ...DEFAULT_CHAR_STYLE, ...resolveStyle(sheet, sheet.defaultStyleId).char, ...style } });
const p = (runs: string | Run[], style: Partial<ParaStyle> = {}): Paragraph => ({
  kind: "paragraph",
  id: `p${n++}`,
  revision: 0,
  runs: typeof runs === "string" ? [r(runs)] : runs,
  style: { ...DEFAULT_PARA_STYLE, ...resolveStyle(sheet, sheet.defaultStyleId).para, namedStyle: sheet.defaultStyleId, ...style },
});
const h = (text: string, level: number): Paragraph => p([r(text, resolveStyle(sheet, `Heading${level}`).char)], { ...resolveStyle(sheet, `Heading${level}`).para, namedStyle: `Heading${level}` });
const item = (text: string, listId: string, level = 0): Paragraph => p(text, { list: { listId, level } });
const cell = (text: string, more: Partial<TableCell> = {}): TableCell => ({ id: `c${n++}`, blocks: [p(text)], ...more });
const doc = (blocks: Block[], more: Partial<Document> = {}): Document => ({
  ...blank,
  blocks,
  lists: { bullets: defaultListDefinition("bullet"), numbers: defaultListDefinition("decimal"), letters: numberListDefinition("letters", "lowerLetter", ")") },
  ...more,
});
const md = (...blocks: Block[]): string => documentToMarkdown(doc(blocks)).trimEnd();
const txt = (...blocks: Block[]): string => documentToText(doc(blocks)).trimEnd();
const html = (blocks: Block[], more: Partial<Document> = {}, images?: Record<string, Uint8Array>): string => {
  const page = documentToHtml(doc(blocks, more), { title: "A & B", ...(images ? { images } : {}) });
  return page.slice(page.indexOf("<body>") + 7, page.indexOf("</body>")).trim();
};

const everything = (): Block[] => [
  h("Plan", 1),
  p([r("Some "), r("bold ", { bold: true }), r("and", { italic: true }), r(" a "), r("li", { link: "https://example.org/a" }), r("nk", { link: "https://example.org/a", bold: true }), r(".")]),
  item("one", "bullets"),
  item("deeper", "bullets", 1),
  item("two", "bullets"),
];

describe("Markdown", () => {
  it("writes headings, emphasis, links and nested lists", () => {
    expect(md(...everything())).toBe("# Plan\n\nSome **bold** *and* a [li**nk**](https://example.org/a).\n\n- one\n  - deeper\n- two");
  });

  it("numbers on over a paragraph between, and stands deeper items under their text", () => {
    expect(md(item("a", "numbers"), p("between"), item("b", "numbers"), item("c", "bullets"), item("x", "letters", 0))).toBe("1. a\n\nbetween\n\n2. b\n\n- c\n\n1) x");
    expect(md(item("a", "numbers"), item("b", "numbers", 1))).toBe("1. a\n   1. b");
  });

  it("escapes what would mean something else", () => {
    expect(md(p("# not *a* heading in snake_case for $5 [x] <b>"))).toBe("\\# not \\*a\\* heading in snake_case for \\$5 \\[x\\] \\<b\\>");
    expect(md(p("1. not an item"), p("- nor this"), p("2026 was"))).toBe("1\\. not an item\n\n\\- nor this\n\n2026 was");
  });

  it("writes tables, with the first row as their head", () => {
    const table: Block = { kind: "table", id: "t", revision: 0, rows: [{ cells: [cell("A"), cell("B|C")] }, { cells: [{ ...cell("wide", { colSpan: 2 }), blocks: [p("one"), p("two")] }] }] };
    expect(md(table)).toBe("| A | B\\|C |\n| --- | --- |\n| one<br>two |  |");
  });

  it("writes equations as LaTeX, notes at the end, lines and pictures by their description", () => {
    const root = latexToMath("\\frac{a}{b}");
    const blocks: Block[] = [
      p([r("Area "), r("\uFFFC", { equation: { root, display: false } }), r("1", { footnoteRef: "f", verticalAlign: "super" })]),
      { kind: "equation", id: "e", revision: 0, equation: { root, display: true } },
      p("", { borders: { bottom: { color: "#000000", widthPx: 1 } } }),
      { kind: "image", id: "i", revision: 0, src: "blob:x", widthPx: 10, heightPx: 10, align: "left", alt: "A cat" },
    ];
    const out = documentToMarkdown(doc(blocks, { footnotes: { f: [p("The note")] } }));
    expect(out).toBe("Area $\\frac{a}{b}$[^1]\n\n$$\n\\frac{a}{b}\n$$\n\n---\n\n*[A cat]*\n\n[^1]: The note\n");
  });
});

describe("plain text", () => {
  it("keeps numbers, tabs between cells and the addresses of links", () => {
    expect(txt(...everything())).toBe("Plan\nSome bold and a link (https://example.org/a).\n• one\n  ◦ deeper\n• two");
    expect(txt(item("x", "letters"), item("y", "letters"))).toBe("a) x\nb) y");
    expect(txt({ kind: "table", id: "t", revision: 0, rows: [{ cells: [cell("A"), cell("B")] }, { cells: [cell("1"), cell("2")] }] })).toBe("A\tB\n1\t2");
    expect(txt(p([r("www.example.org", { link: "https://www.example.org" })]))).toBe("www.example.org");
  });

  it("has one page, and keeps breaks within a paragraph", () => {
    expect(txt(p([r("Page "), r("{page:roman}", { fieldId: "f" }), r(" {page}\vnext\nline")]))).toBe("Page 1 {page}\nnext\nline");
    expect(md(p("one\vtwo"))).toBe("one\\\ntwo");
  });

  it("puts the notes at the end and leaves hidden text out", () => {
    const out = documentToText(doc([p([r("Text"), r("1", { footnoteRef: "f" }), r("secret", { hidden: true })])], { footnotes: { f: [p("Why")] } }));
    expect(out).toBe("Text[1]\n\n[1] Why\n");
  });
});

describe("web page", () => {
  it("writes the structure as elements, and CSS only for what differs", () => {
    expect(html(everything())).toBe(
      '<h1>Plan</h1>\n<p>Some <strong>bold </strong><em>and</em> a <a href="https://example.org/a">li<strong>nk</strong></a>.</p>\n' +
        `<ul><li>one<ul style="margin-top:${after}px"><li>deeper</li></ul>\n</li>\n<li>two</li></ul>`,
    );
  });

  it("starts lists at their number and keeps unusual ones", () => {
    const out = html([item("a", "numbers"), p("x"), item("b", "numbers"), item("c", "letters")]);
    expect(out).toContain('<ol start="2">');
    expect(out).toContain('list-style-type:&quot;a) &quot;');
  });

  it("can't be left by a value from a file", () => {
    const out = html([
      p([r("<script>", { color: "red;background:url(https://example.org)", link: "javascript:alert(1)" }), r("x", { fontFamily: 'a"><img src=x>' })]),
    ]);
    expect(out).not.toMatch(/<script|url\(|javascript|<img/);
    expect(out).toContain("&lt;script&gt;");
  });

  it("has the pictures in it and says so when one is missing", () => {
    const image = (src: string): Block => ({ kind: "image", id: src, revision: 0, src, widthPx: 20, heightPx: 10, align: "center", alt: "A \"cat\"" });
    const out = html([image("a"), image("b")], {}, { a: new Uint8Array([0x89, 0x50, 0x4e, 0x47]) });
    expect(out).toBe('<figure style="text-align:center"><img src="data:image/png;base64,iVBORw==" width="20" height="10" alt="A &quot;cat&quot;"></figure>\n<p>[A &quot;cat&quot;]</p>');
  });

  it("links notes both ways and headings of a table repeat as th", () => {
    const out = html(
      [
        p([r("T"), r("1", { footnoteRef: "f", verticalAlign: "super" })]),
        { kind: "table", id: "t", revision: 0, defaultBorders: {}, rows: [{ cells: [cell("H", { colSpan: 2 })], props: { repeatHeader: true } }, { cells: [cell("1"), cell("2", { shading: "#ff0000" })] }] },
      ],
      { footnotes: { f: [p("Why")] } },
    );
    expect(out).toContain('<sup id="ref-1"><a href="#note-1">1</a></sup>');
    expect(out).toContain('<p id="note-1"><a href="#ref-1">1</a> Why</p>');
    expect(out).toContain('<thead>\n<tr><th colspan="2" scope="col"><p>H</p></th></tr>\n</thead>');
    expect(out).toContain('<td style="background:#ff0000"><p>2</p></td>');
  });

  it("is whole, and escapes its title", () => {
    const page = documentToHtml(doc([p("x")]), { title: "A & <B>", lang: "de" });
    expect(page).toMatch(/^<!DOCTYPE html>\n<html lang="de">/);
    expect(page).toContain("<title>A &amp; &lt;B&gt;</title>");
  });
});

it("all three write the sample document", () => {
  const d = sampleDoc();
  for (const out of [documentToText(d), documentToMarkdown(d), documentToHtml(d, { title: "Sample" })]) {
    expect(out.length).toBeGreaterThan(2000);
    expect(out).not.toMatch(/undefined|\[object|NaN/);
  }
});

it("writes captions, references to them and their pages, and merge fields as they read", async () => {
  const field = (id: string, spec: FieldSpec): FieldDef => ({ id, instruction: "", name: spec.type, kind: "builtin", spec });
  const caption = p([r("Figure "), r("1", { fieldId: "n" }), r(": A bridge")]);
  const d = doc([p([r("Dear "), r("«Name»", { fieldId: "m" }), r(", see "), r("Figure 1", { fieldId: "ref" }), r(" on page "), r("1", { fieldId: "page" })]), caption], {
    fields: {
      n: field("n", { type: "SEQ", label: "Figure", start: 4 }), m: field("m", { type: "MERGEFIELD", name: "Name" }),
      ref: field("ref", { type: "REF", bookmark: "_Ref1" }), page: field("page", { type: "PAGEREF", bookmark: "_Ref1" }),
    },
    bookmarks: { _Ref1: { start: { blockId: caption.id, offset: 0 }, end: { blockId: caption.id, offset: 8 } } },
  });
  const out = await (await exportText(d, "txt", "T", new Map([[caption.id, "3"]]))).text();
  expect(out).toContain("Dear «Name», see Figure 4 on page 3");
  expect(out).toContain("Figure 4: A bridge");
});
