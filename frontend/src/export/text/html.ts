// A document as one web page that needs nothing else: styles, pictures and equations
// are in it. Headers, footers and page breaks belong to paper and are left out.

import type { Block, CharStyle, Document, ImageBlock, ListNumberFormat, ParaStyle, Paragraph, Run, TableBlock } from "@cw/shared";
import { bytesToBase64, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, defaultStylesheet, resolveStyle, type CellBorder, type Stylesheet } from "@cw/shared";
import { headingLevelOf } from "../../a11y/mirror";
import { oldPicture } from "../../media/oldPictures";
import { serializeMathml } from "../../mathml/serialize";
import { byLink, isContents, isRule, read, shapeText, visibleRuns, withoutPageNumber, type Marker, type Reading } from "./common";

export interface HtmlOptions {
  title: string;
  lang?: string;
  /** Bytes by `ImageBlock.src`. */
  images?: Record<string, Uint8Array>;
}

interface Base {
  char: CharStyle;
  para: ParaStyle;
}
type Tag = "p" | "h1" | "h2" | "h3" | "h4" | "h5" | "h6" | "h1.title";

const esc = (s: string): string => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const px = (n: number): string => `${Math.round(n * 100) / 100}px`;
/** Values come from files, so only what can't leave the declaration gets through. */
const color = (c: string): string => (/^[#\w]+$|^(rgb|hsl)a?\([\d.,%\s/]+\)$/.test(c) ? c : "inherit");
const font = (f: string): string => (/^[\p{L}\p{N}\s"',._-]+$/u.test(f) ? f : "inherit");
const border = (b: CellBorder | undefined): string => (b ? `${px(Math.max(0.5, b.widthPx))} ${{ single: "solid", double: "double", dashed: "dashed", dotted: "dotted" }[b.style ?? "single"]} ${color(b.color)}` : "none");

export function documentToHtml(doc: Document, options: HtmlOptions): string {
  return new Page(doc, options).write();
}

class Page {
  private readonly reading: Reading;
  private readonly bases = new Map<Tag, Base>();
  /** Ids that a link or the contents may lead to, by paragraph. */
  private readonly anchors = new Map<string, string[]>();
  private readonly sheet: Stylesheet;

  constructor(
    private readonly doc: Document,
    private readonly options: HtmlOptions,
  ) {
    this.reading = read(doc);
    this.sheet = doc.stylesheet ?? defaultStylesheet();
    for (const [name, range] of Object.entries(doc.bookmarks ?? {})) {
      const names = this.anchors.get(range.start.blockId);
      if (names) names.push(name);
      else this.anchors.set(range.start.blockId, [name]);
    }
    this.bases.set("p", this.look(this.sheet.defaultStyleId));
    for (const s of this.sheet.styles) {
      const level = headingLevelOf(doc, s.id);
      const tag: Tag | null = level === null ? null : level === 0 ? "h1.title" : (`h${Math.min(6, level)}` as Tag);
      if (tag && !this.bases.has(tag)) this.bases.set(tag, this.look(s.id));
    }
  }

  write(): string {
    const { title, lang } = this.options;
    const body = this.blocks(this.doc.blocks);
    const base = this.bases.get("p")!;
    const rules = [...this.bases].map(([tag, b]) => {
      // A browser has a size and a weight of its own for headings.
      const heading = tag === "p" ? [] : [`font-size:${px(b.char.fontSizePx)}`, `font-weight:${b.char.bold ? "bold" : "normal"}`, ...charCss(b.char, { ...base.char, bold: b.char.bold, fontSizePx: b.char.fontSizePx })];
      return `${tag}{${[...paraCss(b.para), ...heading].join(";")}}`;
    });
    const css = [
      `body{max-width:${px(this.contentWidth())};margin:40px auto;padding:0 20px;font-family:${font(base.char.fontFamily)};font-size:${px(base.char.fontSizePx)};color:${color(base.char.color)};overflow-wrap:break-word}`,
      ...rules,
      "ul,ol{margin:0;padding-left:2em}",
      `li{${paraCss({ ...base.para, indentLeftPx: 0, indentFirstLinePx: 0 }).join(";")}}`,
      "table{border-collapse:collapse;margin:8px 0;max-width:100%}",
      "td,th{padding:4px 8px;vertical-align:top;text-align:left;font-weight:normal;border:1px solid #bfbfbf}",
      "td>p,th>p{margin:0}",
      "img{max-width:100%;height:auto}",
      "figure{margin:8px 0}",
      "hr{border:0;border-top:1px solid #808080;margin:16px 0}",
      ".tab{white-space:pre}",
      ".notes{margin-top:32px;border-top:1px solid #bfbfbf;font-size:.875em}",
    ];
    return `<!DOCTYPE html>
<html${lang ? ` lang="${esc(lang)}"` : ""}>
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>${esc(title)}</title>
<style>
${css.join("\n")}
</style>
</head>
<body>
${body}${this.notes()}
</body>
</html>
`;
  }

  private contentWidth(): number {
    const s = this.doc.section;
    return s.pageWidthPx - s.marginPx.left - s.marginPx.right;
  }

  private look(styleId: string): Base {
    const { char, para } = resolveStyle(this.sheet, styleId);
    return { char: { ...DEFAULT_CHAR_STYLE, ...char }, para: { ...DEFAULT_PARA_STYLE, ...para } };
  }

  private blocks(blocks: Block[]): string {
    const out: string[] = [];
    const open: { tag: "ul" | "ol"; listId: string }[] = [];
    /** What belongs between the item before and a list within it. */
    let gap = 0;
    const closeTo = (depth: number): void => {
      while (open.length > depth) out.push(`</li></${open.pop()!.tag}>\n`);
    };
    for (const b of blocks) {
      const marker = b.kind === "paragraph" ? this.reading.markers.get(b.id) : undefined;
      if (!marker || b.kind !== "paragraph") {
        closeTo(0);
        out.push(this.block(b));
        continue;
      }
      if (open[0] && open[0].listId !== marker.listId) closeTo(0);
      if (open.length > marker.level) {
        closeTo(marker.level + 1);
        out.push("</li>\n");
      }
      while (open.length <= marker.level) {
        const own = open.length === marker.level;
        const tag = marker.format === "bullet" ? "ul" : "ol";
        const start = own && tag === "ol" && marker.number !== 1 ? ` start="${marker.number}"` : "";
        out.push(`<${tag}${start}${open.length > 0 && gap > 0 ? ` style="margin-top:${px(gap)}"` : ""}>${own ? "" : '<li style="list-style:none">'}`);
        open.push({ tag, listId: marker.listId });
        gap = 0;
      }
      gap = b.style.spaceAfterPx;
      out.push(this.item(b, marker));
    }
    closeTo(0);
    return out.join("");
  }

  private item(p: Paragraph, marker: Marker): string {
    const base = this.bases.get("p")!.para;
    // The list has the indents.
    const css = [...listCss(marker), ...paraCss({ ...p.style, indentLeftPx: base.indentLeftPx, indentFirstLinePx: base.indentFirstLinePx }, base)];
    return `<li${this.ids(p)}${styleAttr(css)}>${this.runs(visibleRuns(p), this.bases.get("p")!.char)}`;
  }

  private block(b: Block): string {
    switch (b.kind) {
      case "paragraph":
        return this.paragraph(b);
      case "table":
        return this.table(b);
      case "image":
        return this.image(b);
      case "equation":
        return `<div style="text-align:${b.align ?? "center"}">${serializeMathml(b.equation)}</div>\n`;
      case "shape": {
        const text = shapeText(b);
        return text.length > 0 ? `<div style="border:1px solid #bfbfbf;padding:8px;margin:8px 0;max-width:${px(b.widthPx)}">${this.blocks(text)}</div>\n` : "";
      }
      default:
        return "";
    }
  }

  private ids(p: Paragraph): string {
    const names = this.anchors.get(p.id);
    return names ? ` id="${esc(names[0]!)}"` : "";
  }

  private paragraph(p: Paragraph): string {
    if (isRule(p)) return "<hr>\n";
    const level = headingLevelOf(this.doc, p.style.namedStyle);
    const tag: Tag = level === null ? "p" : level === 0 ? "h1.title" : (`h${Math.min(6, level)}` as Tag);
    const base = this.bases.get(tag) ?? this.bases.get("p")!;
    const [name, cls] = tag.split(".");
    let runs = visibleRuns(p);
    if (isContents(p)) {
      const link = `#${p.style.tocEntry!.targetId}`;
      runs = withoutPageNumber(runs).map((r) => ({ ...r, style: { ...r.style, link } }));
    }
    // A second name of the same place, as the contents and a reference may give it.
    const more = (this.anchors.get(p.id) ?? []).slice(1).map((n) => `<a id="${esc(n)}"></a>`).join("");
    return `<${name}${cls ? ` class="${cls}"` : ""}${this.ids(p)}${p.style.direction === "rtl" ? ' dir="rtl"' : ""}${styleAttr(paraCss(p.style, base.para))}>${more}${this.runs(runs, base.char) || "<br>"}</${name}>\n`;
  }

  private runs(runs: Run[], base: CharStyle): string {
    return byLink(runs)
      .map(({ link, runs: part }) => {
        const inner = part.map((r) => this.run(r, base, link !== undefined)).join("");
        return link ? `<a href="${esc(link)}">${inner}</a>` : inner;
      })
      .join("");
  }

  private run(r: Run, base: CharStyle, linked: boolean): string {
    const s = r.style;
    if (s.equation) return serializeMathml(s.equation);
    const note = this.reading.noteOf(r);
    if (note) return `<sup id="ref-${note.label}"><a href="#note-${note.label}">${note.label.replace("e", "")}</a></sup>`;
    let html = esc(r.text).replace(/\v/g, "<br>").replace(/\t/g, '<span class="tab">\t</span>').replace(/ {2}/g, " &nbsp;");
    // Bold and italic are elements where they are more than the paragraph has, and CSS where less.
    const css = charCss(linked ? { ...s, color: base.color } : s, { ...base, bold: base.bold || s.bold, italic: base.italic || s.italic });
    if (css.length > 0) html = `<span${styleAttr(css)}>${html}</span>`;
    if (s.verticalAlign) html = s.verticalAlign === "super" ? `<sup>${html}</sup>` : `<sub>${html}</sub>`;
    if (s.strikethrough || s.doubleStrikethrough) html = `<s>${html}</s>`;
    if (s.underline && !linked) html = `<u>${html}</u>`;
    if (s.italic && !base.italic) html = `<em>${html}</em>`;
    if (s.bold && !base.bold) html = `<strong>${html}</strong>`;
    return html;
  }

  private image(b: ImageBlock): string {
    const bytes = this.options.images?.[b.src];
    if (!bytes) return b.alt ? `<p>[${esc(b.alt)}]</p>\n` : "";
    const old = oldPicture(bytes); // no browser shows it
    if (old) return `<p>[${esc(b.alt || old.label)}]</p>\n`;
    const css = b.wrap === "square" && b.align !== "center" ? [`float:${b.align}`, `margin:4px ${b.align === "left" ? "16px 8px 0" : "0 8px 16px"}`] : [`text-align:${b.align}`];
    const turned = b.rotation ? ` style="transform:rotate(${b.rotation}deg)"` : "";
    return `<figure${styleAttr(css)}><img src="data:${imageType(bytes)};base64,${bytesToBase64(bytes)}" width="${Math.round(b.widthPx)}" height="${Math.round(b.heightPx)}" alt="${esc(b.alt ?? "")}"${turned}></figure>\n`;
  }

  private table(t: TableBlock): string {
    const heads = t.rows.findIndex((r) => !r.props?.repeatHeader);
    const headCount = heads < 0 ? 0 : heads;
    const row = (r: TableBlock["rows"][number], tag: "td" | "th"): string => {
      const cells = r.cells.map((c) => {
        const css: string[] = [];
        if (c.shading) css.push(`background:${color(c.shading)}`);
        if (c.vAlign && c.vAlign !== "top") css.push(`vertical-align:${c.vAlign === "center" ? "middle" : "bottom"}`);
        if (c.borders) for (const side of ["top", "right", "bottom", "left"] as const) css.push(`border-${side}:${border(c.borders[side])}`);
        const span = `${(c.colSpan ?? 1) > 1 ? ` colspan="${c.colSpan}"` : ""}${(c.rowSpan ?? 1) > 1 ? ` rowspan="${c.rowSpan}"` : ""}`;
        return `<${tag}${span}${tag === "th" ? ' scope="col"' : ""}${styleAttr(css)}>${this.blocks(c.blocks).trimEnd()}</${tag}>`;
      });
      return `<tr>${cells.join("")}</tr>\n`;
    };
    const css: string[] = [];
    if (t.preferredWidth && (t.widthMode ?? "fixed") === "fixed") css.push(`width:${t.preferredWidth.type === "pct" ? `${t.preferredWidth.value}%` : px(t.preferredWidth.value)}`);
    else if (t.widthMode !== "autofitContents") css.push("width:100%");
    if (t.align === "center") css.push("margin-left:auto", "margin-right:auto");
    if (t.align === "right") css.push("margin-left:auto");
    const cols = t.colFractions ? `<colgroup>${t.colFractions.map((f) => `<col style="width:${Math.round(f * 1000) / 10}%">`).join("")}</colgroup>\n` : "";
    const head = headCount > 0 ? `<thead>\n${t.rows.slice(0, headCount).map((r) => row(r, "th")).join("")}</thead>\n` : "";
    return `<table${t.bidiVisual ? ' dir="rtl"' : ""}${styleAttr(css)}>\n${t.caption ? `<caption>${esc(t.caption)}</caption>\n` : ""}${cols}${head}<tbody>\n${t.rows.slice(headCount).map((r) => row(r, "td")).join("")}</tbody>\n</table>\n`;
  }

  private notes(): string {
    const { notes } = this.reading;
    if (notes.length === 0) return "";
    const items = notes.map((n) => {
      const text = n.paragraphs.map((p) => this.runs(visibleRuns(p), p.runs[0]?.style ?? this.bases.get("p")!.char)).join("<br>");
      return `<p id="note-${n.label}"><a href="#ref-${n.label}">${n.label.replace("e", "")}</a> ${text}</p>`;
    });
    return `<section class="notes">\n${items.join("\n")}\n</section>`;
  }
}

const styleAttr = (css: string[]): string => (css.length > 0 ? ` style="${esc(css.join(";"))}"` : "");

const TYPES: Partial<Record<ListNumberFormat, string>> = { lowerLetter: "lower-alpha", upperLetter: "upper-alpha", lowerRoman: "lower-roman", upperRoman: "upper-roman" };

/** A browser writes "1." by itself; anything else is given as it is, such as "1.2)". */
function listCss(m: Marker): string[] {
  if (m.format === "bullet") return /^[•◦▪o]$/.test(m.text) ? [] : [`list-style-type:"${m.text.replace(/["\\]/g, "\\$&")} "`];
  if (/^\d+\.$/.test(m.text)) return [];
  if (/^[a-z]+\.$/i.test(m.text) && TYPES[m.format]) return [`list-style-type:${TYPES[m.format]!}`];
  return [`list-style-type:"${m.text.replace(/["\\]/g, "\\$&")} "`];
}

function paraCss(s: ParaStyle, base?: ParaStyle): string[] {
  const out: string[] = [];
  if (!base || s.spaceBeforePx !== base.spaceBeforePx) out.push(`margin-top:${px(s.spaceBeforePx)}`);
  if (!base || s.spaceAfterPx !== base.spaceAfterPx) out.push(`margin-bottom:${px(s.spaceAfterPx)}`);
  if (!base || s.lineHeight !== base.lineHeight) out.push(`line-height:${s.lineHeight}`);
  if (s.align !== (base?.align ?? "left")) {
    const start = s.direction === "rtl" ? { left: "right", right: "left" } : { left: "left", right: "right" };
    out.push(`text-align:${s.align === "left" || s.align === "right" ? start[s.align] : s.align}`);
  }
  if (s.indentLeftPx !== (base?.indentLeftPx ?? 0)) out.push(`margin-inline-start:${px(s.indentLeftPx)}`);
  if ((s.indentRightPx ?? 0) !== (base?.indentRightPx ?? 0)) out.push(`margin-inline-end:${px(s.indentRightPx ?? 0)}`);
  if (s.indentFirstLinePx !== (base?.indentFirstLinePx ?? 0)) out.push(`text-indent:${px(s.indentFirstLinePx)}`);
  if (s.shading && s.shading !== base?.shading) out.push(`background:${color(s.shading)}`);
  if (s.borders || s.shading) out.push("padding:2px 6px");
  for (const side of ["top", "right", "bottom", "left"] as const) if (s.borders?.[side]) out.push(`border-${side}:${border(s.borders[side])}`);
  return out;
}

function charCss(s: CharStyle, base: CharStyle): string[] {
  const out: string[] = [];
  if (s.bold !== base.bold) out.push(`font-weight:${s.bold ? "bold" : "normal"}`);
  if (s.italic !== base.italic) out.push(`font-style:${s.italic ? "italic" : "normal"}`);
  if (s.fontFamily !== base.fontFamily) out.push(`font-family:${font(s.fontFamily)}`);
  // A raised letter is made small by its element.
  if (s.fontSizePx !== base.fontSizePx && !s.verticalAlign) out.push(`font-size:${px(s.fontSizePx)}`);
  if (s.color !== base.color) out.push(`color:${color(s.color)}`);
  if (s.highlightColor) out.push(`background:${color(s.highlightColor)}`);
  if (s.letterSpacingPx) out.push(`letter-spacing:${px(s.letterSpacingPx)}`);
  if (s.caps) out.push("text-transform:uppercase");
  if (s.smallCaps) out.push("font-variant-caps:small-caps");
  return out;
}

function imageType(b: Uint8Array): string {
  if (b[0] === 0x89 && b[1] === 0x50) return "image/png";
  if (b[0] === 0xff && b[1] === 0xd8) return "image/jpeg";
  if (b[0] === 0x47 && b[1] === 0x49) return "image/gif";
  if (b[0] === 0x42 && b[1] === 0x4d) return "image/bmp";
  if (b[0] === 0x52 && b[1] === 0x49 && b[8] === 0x57) return "image/webp";
  return "image/svg+xml";
}
