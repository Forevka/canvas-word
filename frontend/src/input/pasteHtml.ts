// What a clipboard holds, as HTML from Word, Google Docs, Excel or a web page, in terms
// of our model. Nothing here depends on the document it goes into: editor/paste.ts gives
// the pieces its styles, lists and ids.

import { cleanSource, DEFAULT_CHAR_STYLE, isHiddenBookmark, levelIndentPx, type CellBorder, type CellBorders, type CellMargin, type CharStyle, type EquationBlock, type ListNumberFormat, type MathEquation, type ParaStyle, type RowProps, type Source } from "@cw/shared";
import { round2 } from "../import/docx/units";
import { EXTERNAL_LINK_COLOR } from "../paint/paintStyle";

export interface PastedRun {
  text: string;
  /** Only what the source says; the rest comes from the place it is pasted at. */
  style: Partial<CharStyle>;
}

/** What a cross-reference points at (offsets in the text of its paragraph). */
export interface PasteTarget {
  name: string;
  start: number;
  end: number;
  whole?: true;
}

export interface PastedText {
  kind: "text";
  runs: PastedRun[];
  /** From a document of ours, as are `Pasted.fields`. */
  targets?: PasteTarget[];
  /** The pieces that comments are about, by the keys of `Pasted.comments`. */
  comments?: { key: string; start: number; end: number }[];
  /** "heading 1" to "heading 6", "title" or "subtitle". */
  named?: string;
  /** `list` is an index into `Pasted.lists`. */
  list?: { list: number; level: number };
  para: Partial<ParaStyle>;
}

export interface PastedImage {
  kind: "image";
  /** A data URL; `loadPastedImages` turns it into a stored image. */
  src: string;
  mediaId?: string;
  widthPx?: number;
  heightPx?: number;
  alt?: string;
}

export interface PastedCell {
  blocks: (PastedText | PastedImage)[];
  colSpan?: number;
  rowSpan?: number;
  shading?: string;
  vAlign?: "center" | "bottom";
  /** What every cell has, or none: a source that says nothing of lines leaves them to us. */
  borders?: CellBorders;
  /** Between its lines and its text, on the sides that the source tells. */
  padding?: Partial<CellMargin>;
  widthPx?: number;
  /** Of the table's width. */
  widthPercent?: number;
}

export interface PastedTable {
  kind: "table";
  rows: PastedCell[][];
  /** Column widths, if the source gives all of them; otherwise its cells may tell. */
  widthsPx?: number[];
  /** Of the text's width, if the source counts that way for the cells as well. */
  percent?: number;
  align?: "center" | "right";
  indentPx?: number;
  /** By row, for those that have one. */
  heights?: RowProps["height"][];
  rightToLeft?: boolean;
}

/** A list of sources, which is made from what is cited where it goes. */
export interface PastedBibliography {
  kind: "bibliography";
  all: boolean;
}

/** A formula on a line of its own. Elsewhere it is a character of the text. */
export interface PastedEquation {
  kind: "equation";
  equation: MathEquation;
  align?: EquationBlock["align"];
}

export type PastedBlock = PastedText | PastedImage | PastedTable | PastedBibliography | PastedEquation;

export interface PastedLevel {
  format: ListNumberFormat;
  /** Word's pattern, such as "%1)". */
  text?: string;
  bulletChar?: string;
  start?: number;
}

export interface PastedNote {
  kind: "footnote" | "endnote";
  blocks: PastedText[];
}

export interface PastedComment {
  author: string;
  /** 0 if nothing says it. */
  createdAt: number;
  text: string;
  /** The one that this answers. */
  parent?: string;
}

export interface Pasted {
  blocks: PastedBlock[];
  lists: PastedLevel[][];
  /** The instructions of the fields that runs belong to, by their `fieldId`. */
  fields?: Record<string, string>;
  /** What the citations among them refer to. */
  sources?: Source[];
  /** The notes that runs refer to, by their `footnoteRef` or `endnoteRef`. */
  notes?: Record<string, PastedNote>;
  comments?: Record<string, PastedComment>;
  /** A piece of a line, which goes into the paragraph at the caret. */
  inline: boolean;
  /** Pictures that the clipboard only gives an address of. */
  missingImages: number;
}

/** The part of the DOM that this needs, so that it can be tested without a browser. */
export interface HtmlNode {
  nodeType: number;
  nodeName: string;
  textContent: string | null;
  childNodes: ArrayLike<HtmlNode>;
  getAttribute?(name: string): string | null;
}

type Css = Map<string, string>;

// ---------------------------------------------------------------------------
// CSS

const PX: Record<string, number> = { px: 1, pt: 4 / 3, in: 96, cm: 96 / 2.54, mm: 96 / 25.4, pc: 16 };

function lengthPx(value: string | undefined): number | null {
  const m = /^\s*(-?(?:\d+(?:\.\d+)?|\.\d+))(px|pt|in|cm|mm|pc)?\s*$/i.exec(value ?? "");
  if (!m) return null;
  const n = Number(m[1]);
  return m[2] ? n * PX[m[2].toLowerCase()]! : n === 0 ? 0 : null;
}

const NAMED: Record<string, string> = {
  black: "#000000", white: "#ffffff", red: "#ff0000", green: "#008000", blue: "#0000ff", yellow: "#ffff00",
  gray: "#808080", grey: "#808080", silver: "#c0c0c0", maroon: "#800000", navy: "#000080", purple: "#800080",
  teal: "#008080", olive: "#808000", lime: "#00ff00", aqua: "#00ffff", cyan: "#00ffff", fuchsia: "#ff00ff",
  magenta: "#ff00ff", orange: "#ffa500",
};

/** A CSS colour as #rrggbb; null for one that is transparent, automatic or unknown. */
function cssColor(value: string | undefined): string | null {
  const v = (value ?? "").trim().toLowerCase();
  const hex = /^#([0-9a-f]{3}|[0-9a-f]{6})\b/.exec(v)?.[1];
  if (hex) return `#${hex.length === 3 ? [...hex].map((c) => c + c).join("") : hex}`;
  const rgb = /^rgba?\(\s*(\d+)[\s,]+(\d+)[\s,]+(\d+)(?:[\s,/]+([\d.]+)(%?))?\s*\)/.exec(v);
  if (rgb) {
    if (rgb[4] !== undefined && Number(rgb[4]) === 0) return null;
    return `#${[rgb[1], rgb[2], rgb[3]].map((n) => Math.min(255, Number(n)).toString(16).padStart(2, "0")).join("")}`;
  }
  return NAMED[/^[a-z]+/.exec(v)?.[0] ?? ""] ?? null;
}

const SIDES = ["top", "right", "bottom", "left"] as const;
const LINE_PARTS = ["style", "width", "color"] as const;

/** Four colours are the longest that is said of lines and margins. */
const MAX_PARTS = 200;
const partsOf = (value = ""): string[] => (value.length <= MAX_PARTS && value.toLowerCase().match(/[^\s()]+(\([^()]*\))?/g)) || [];

/** A line such as "solid windowtext .5pt", in any order; undefined for none. The first of each kind counts. */
function lineOf(parts: string[]): CellBorder | undefined {
  const kind = parts.find((p) => /^(none|hidden|solid|double|dash|dot|groove|ridge|inset|outset|triple|wave|three-d|thi(n|ck)-)/.test(p));
  const width = parts.map(lengthPx).find((w) => w !== null) ?? 1;
  const paint = parts.find((p) => cssColor(p) !== null || /^transparent$|^rgba\(.*[,/]\s*0\)$/.test(p)) ?? "black";
  const color = cssColor(paint);
  if (!kind || /^(none|hidden)/.test(kind) || width <= 0 || !color) return undefined;
  // A double line is as wide as both and the gap between them.
  if (kind.includes("double")) return { color, widthPx: Math.min(MAX_LINE, width / 3), style: "double" };
  const style = kind.includes("dash") ? "dashed" : kind.includes("dot") ? "dotted" : undefined;
  return { color, widthPx: Math.min(MAX_LINE, width), ...(style ? { style } : {}) };
}

/** The lines of a cell. For other programs, Word makes a line thicker and leaves out one that the cell beside has;
 *  for itself it writes how it is. */
function linesOf(css: Css): CellBorders {
  const out: CellBorders = {};
  SIDES.forEach((side, i) => {
    const word = css.get(`mso-border-${side}-alt`) ?? css.get("mso-border-alt");
    const parts = partsOf(word);
    if (!word) {
      // From what is said of this side alone to what is said of all.
      for (const name of LINE_PARTS) parts.push(...partsOf(css.get(`border-${side}-${name}`)));
      parts.push(...partsOf(css.get(`border-${side}`)));
      for (const name of LINE_PARTS) {
        const all = partsOf(css.get(`border-${name}`));
        if (all.length > 0) parts.push(all[i] ?? all[i - 2] ?? all[0]!);
      }
      parts.push(...partsOf(css.get("border")));
    }
    const line = lineOf(parts);
    if (line) out[side] = line;
  });
  return out;
}

/** Word's widest padding is wider than most columns. */
const MAX_PADDING = 48;
/** A browser's usual size of text. */
const EM = 16;

function paddingOf(css: Css, attribute: string): Partial<CellMargin> | undefined {
  const all = partsOf(css.get("padding"));
  const out: Partial<CellMargin> = {};
  SIDES.forEach((side, i) => {
    const said = css.get(`padding-${side}`) ?? all[i] ?? all[i - 2] ?? all[0] ?? (attribute && `${attribute}px`);
    const px = lengthPx(said) ?? Number(/^([\d.]+)r?em$/i.exec(said)?.[1] ?? NaN) * EM;
    if (px >= 0) out[side] = round2(Math.min(MAX_PADDING, px));
  });
  return Object.keys(out).length > 0 ? out : undefined;
}

/** Word's highest row, 22 inches. */
const MAX_HEIGHT = 2112;

/** A browser counts the padding of the cells as well, Word doesn't. */
function heightOf(css: Css, attribute: string, padding: number): RowProps["height"] {
  const rule = css.get("mso-height-rule");
  const value = (sizePx(css.get("height"), attribute.endsWith("%") ? "" : attribute) ?? 0) - (rule ? 0 : padding);
  return value > 0 ? { value: round2(Math.min(MAX_HEIGHT, value)), rule: rule === "exactly" ? "exact" : "atLeast" } : undefined;
}

const fillOf = (css: Css, attribute: string): string | null => cssColor(css.get("background-color") ?? css.get("background") ?? attribute);

function widthOf(css: Css, attribute: string): { widthPx?: number; widthPercent?: number } {
  const stated = css.get("width") ?? "";
  const widthPx = sizePx(stated, attribute.endsWith("%") ? "" : attribute);
  if (widthPx) return { widthPx };
  const percent = Number.parseFloat([stated, attribute].find((w) => w.endsWith("%")) ?? "");
  return percent > 0 ? { widthPercent: Math.min(100, percent) } : {};
}

const hasPicture = (node: HtmlNode): boolean => Array.from(node.childNodes).some((n) => /^IMG$/i.test(n.nodeName) || hasPicture(n));

/** A page can say any number, also one that is as good as endless. */
function sizePx(stated: string | undefined, attribute: string): number | undefined {
  const px = lengthPx(stated) ?? Number.parseFloat(attribute);
  return px > 0 ? Math.min(px, 100_000) : undefined;
}

/** Whether text of this colour would be hard to read on a white page. */
function tooLight(hex: string): boolean {
  const [r, g, b] = [1, 3, 5].map((i) => Number.parseInt(hex.slice(i, i + 2), 16));
  return 0.299 * r! + 0.587 * g! + 0.114 * b! > 215;
}

/** How light a colour is, as WCAG has it for the contrast of two. */
function lightness(hex: string): number {
  const [r, g, b] = [1, 3, 5].map((i) => {
    const c = Number.parseInt(hex.slice(i, i + 2), 16) / 255;
    return c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4;
  });
  return 0.2126 * r! + 0.7152 * g! + 0.0722 * b! + 0.05;
}

const inkOf = (style: Partial<CharStyle>): string => style.color ?? (style.link ? EXTERNAL_LINK_COLOR : DEFAULT_CHAR_STYLE.color);

/** Whether this is dark text on a colour that is about as dark. */
function tooDark(style: Partial<CharStyle>, ground: string): boolean {
  const [ink, behind] = [lightness(inkOf(style)), lightness(ground)];
  return ink < 0.25 && Math.max(ink, behind) < 2 * Math.min(ink, behind);
}

const markOf = ({ highlightColor, ...style }: Partial<CharStyle>): string | undefined => (highlightColor && !tooDark(style, highlightColor) ? highlightColor : undefined);

/** Whether the colour of a cell hides some of its text. What was between the two on a page, such as
 *  a white box, may not have come along. */
const hidesText = (fill: string, blocks: PastedCell["blocks"]): boolean =>
  blocks.some((b) => b.kind === "text" && b.runs.some((r) => r.text.trim() !== "" && !markOf(r.style) && tooDark(r.style, fill)));

/** Everything as it can be read on what is behind it in the end: its highlight, the colour of its
 *  cell or the white page. A colour that can't be seen there goes, and so does one that hides text. */
export const readable = <B extends PastedBlock>(blocks: B[], ground = "#ffffff"): B[] =>
  blocks.map((b) => {
    if (b.kind === "table") {
      const rows = b.rows.map((r) => r.map(({ shading, ...cell }) => {
        const fill = shading && !hidesText(shading, cell.blocks) ? shading : undefined;
        return { ...cell, blocks: readable(cell.blocks, fill), ...(fill ? { shading: fill } : {}) };
      }));
      return { ...b, rows };
    }
    if (b.kind !== "text") return b;
    const runs = b.runs.map((r) => {
      const { color, highlightColor: _, ...style } = r.style;
      const mark = markOf(r.style);
      const hidden = color && tooLight(color) && tooLight(mark ?? ground);
      return { ...r, style: { ...style, ...(mark ? { highlightColor: mark } : {}), ...(color && !hidden ? { color } : {}) } };
    });
    return { ...b, runs };
  });

/** Longer than anything that is read here, such as a picture in the background. */
const MAX_VALUE = 1000;
/** Word's widest line, 6 points. */
const MAX_LINE = 8;

function declarations(text: string, into: Css = new Map()): Css {
  const add = (d: string): void => {
    const at = d.indexOf(":");
    if (at > 0 && d.length - at <= MAX_VALUE) into.set(d.slice(0, at).trim().toLowerCase(), d.slice(at + 1).replace(/!important/i, "").trim());
  };
  // A semicolon in quotes or in url(...) doesn't end a declaration. A quotation mark or
  // bracket that nothing closes is a character.
  const closing: Record<string, [sign: string, last: number]> = { '"': ['"', text.lastIndexOf('"')], "'": ["'", text.lastIndexOf("'")], "(": [")", text.lastIndexOf(")")] };
  const sign = /[;"'(]/g;
  let from = 0;
  for (let m; (m = sign.exec(text)); ) {
    const close = closing[m[0]];
    if (!close) {
      add(text.slice(from, m.index));
      from = m.index + 1;
    } else if (close[1] > m.index) sign.lastIndex = text.indexOf(close[0], m.index + 1) + 1;
  }
  add(text.slice(from));
  return into;
}

/** What `Reader` asks of a style sheet. A rule goes for thousands of elements, so the rest isn't kept. */
const USED = new Set([
  "background", "background-color", "break-before", "color", "direction", "display", "font-family", "font-size", "font-style", "font-weight",
  "list-style-type", "margin", "margin-bottom", "margin-left", "margin-right", "margin-top", "mso-element", "mso-height-rule", "mso-hide", "mso-highlight", "mso-ignore", "mso-list", "mso-tab-count",
  "padding", "padding-bottom", "padding-left", "padding-right", "padding-top", "page-break-before", "text-align", "text-decoration", "text-decoration-line", "text-indent", "vertical-align", "white-space", "width", "height",
]);

interface Sheet {
  /** By "tag", ".class" and "tag.class", in lower case. */
  rules: Map<string, Css>;
  /** Word's lists, by "l0:level1". */
  levels: Map<string, Css>;
}

function readSheet(css: string): Sheet {
  const sheet: Sheet = { rules: new Map(), levels: new Map() };
  const text = css.replace(/\/\*[\s\S]*?(?:\*\/|$)|<!--|-->/g, "");
  let [selector, from] = ["", 0];
  for (const { 0: brace, index } of text.matchAll(/[{}]/g)) {
    const part = text.slice(from, index);
    from = index + 1;
    if (brace === "}" && selector) readRule(sheet, selector, part);
    selector = brace === "{" ? part.trim() : "";
  }
  return sheet;
}

function readRule(sheet: Sheet, selector: string, body: string): void {
  const css = declarations(body);
  const level = /^@list\s+(l\d+:level\d+)$/i.exec(selector);
  if (level) sheet.levels.set(level[1]!.toLowerCase(), css);
  if (selector.startsWith("@")) return;
  const used = [...css].filter(([name]) => USED.has(name) || /^(mso-)?border/.test(name));
  for (const part of selector.split(",")) {
    const key = part.trim().toLowerCase();
    if (/^[a-z0-9]*(\.[\w-]+)?$/.test(key)) sheet.rules.set(key, new Map([...(sheet.rules.get(key) ?? []), ...used]));
  }
}

const fontOf = (value: string): string | null => {
  // Without the quotation marks of CSS: the model names a font as the font list does.
  const families = value.split(",").map((f) => f.trim().replace(/^["']|["']$/g, "").trim()).filter(Boolean);
  // The fonts of a system's own interface have no name that means something elsewhere.
  const at = families.findIndex((f) => !/^(-|system-ui|ui-|BlinkMac|inherit|initial|unset|var\(|sans-serif|serif|monospace|cursive|fantasy)/i.test(f));
  return at < 0 ? null : families.slice(at).join(", ");
};

/** `outer` with what this element says about its text. */
function charOf(tag: string, css: Css, outer: Partial<CharStyle>, link: string | null): Partial<CharStyle> {
  const out = { ...outer };
  if (tag === "B" || tag === "STRONG" || tag === "TH") out.bold = true;
  if (tag === "I" || tag === "EM" || tag === "CITE") out.italic = true;
  if (tag === "U" || tag === "INS") out.underline = true;
  if (tag === "S" || tag === "STRIKE" || tag === "DEL") out.strikethrough = true;
  if (tag === "CODE" || tag === "PRE" || tag === "KBD" || tag === "SAMP") out.fontFamily = "Consolas, monospace";
  if (tag === "SUP") out.verticalAlign = "super";
  if (tag === "SUB") out.verticalAlign = "sub";
  if (tag === "MARK") out.highlightColor = "#ffff00";
  if (link) out.link = link;

  const weight = css.get("font-weight");
  if (weight) out.bold = /^bold/.test(weight) || Number(weight) >= 600;
  const slant = css.get("font-style");
  if (slant) out.italic = /^(italic|oblique)/.test(slant);
  const decoration = `${css.get("text-decoration") ?? ""} ${css.get("text-decoration-line") ?? ""}`;
  if (/underline/.test(decoration)) out.underline = true;
  if (/line-through/.test(decoration)) out.strikethrough = true;
  const vertical = css.get("vertical-align");
  if (vertical === "super" || vertical === "sub") out.verticalAlign = vertical;
  const font = fontOf(css.get("font-family") ?? "");
  if (font) out.fontFamily = font;
  const size = lengthPx(css.get("font-size"));
  if (size) out.fontSizePx = Math.min(96, Math.max(6, size));
  const color = cssColor(css.get("color"));
  if (color) out.color = color;
  if (INLINE.has(tag)) {
    const mark = cssColor(css.get("mso-highlight") ?? css.get("background-color") ?? css.get("background"));
    if (mark && mark !== "#ffffff") out.highlightColor = mark;
  }
  return out;
}

const INLINE = new Set(["SPAN", "FONT", "MARK", "B", "I", "U", "STRONG", "EM", "A", "CODE"]);

// ---------------------------------------------------------------------------
// Blocks

const BLOCKS = new Set([
  "P", "DIV", "H1", "H2", "H3", "H4", "H5", "H6", "LI", "UL", "OL", "BLOCKQUOTE", "PRE", "ARTICLE", "SECTION", "HEADER",
  "FOOTER", "MAIN", "ASIDE", "NAV", "ADDRESS", "DL", "DT", "DD", "FIGURE", "FIGCAPTION", "DETAILS", "SUMMARY", "FORM", "CENTER",
]);
const SKIPPED = new Set(["STYLE", "SCRIPT", "HEAD", "TITLE", "META", "LINK", "NOSCRIPT", "TEMPLATE", "SVG", "IFRAME", "OBJECT", "BUTTON", "SELECT", "INPUT", "TEXTAREA"]);

const CSS_FORMATS: Record<string, ListNumberFormat> = {
  "lower-alpha": "lowerLetter", "lower-latin": "lowerLetter", "upper-alpha": "upperLetter", "upper-latin": "upperLetter",
  "lower-roman": "lowerRoman", "upper-roman": "upperRoman", a: "lowerLetter", A: "upperLetter", i: "lowerRoman", I: "upperRoman",
};
const WORD_FORMATS: Record<string, ListNumberFormat> = {
  bullet: "bullet", "alpha-lower": "lowerLetter", "alpha-upper": "upperLetter", "roman-lower": "lowerRoman", "roman-upper": "upperRoman",
};

/** The numbering that a marker such as "a)" or "·" belongs to. */
function levelOfMarker(marker: string, level: number): PastedLevel {
  const m = /^\(?(?:(\d+)|([a-z])|([A-Z]))([.)])/.exec(marker.replace(/\s/g, ""));
  if (!m) return { format: "bullet" };
  return { format: m[1] ? "decimal" : m[2] ? "lowerLetter" : "upperLetter", text: `%${level + 1}${m[4]!}` };
}

function wordLevel(css: Css | undefined, marker: string, level: number): PastedLevel {
  if (!css) return levelOfMarker(marker, level);
  const format = WORD_FORMATS[css.get("mso-level-number-format") ?? ""] ?? "decimal";
  const text = (css.get("mso-level-text") ?? "")
    .replace(/^"|"$/g, "")
    .replace(/\\([0-9a-f]{4})|\\(.)/gi, (_, hex: string | undefined, char: string | undefined) => (hex ? String.fromCharCode(Number.parseInt(hex, 16)) : char!));
  if (format === "bullet") return text.length === 1 && text < "\uE000" && text !== "o" ? { format, bulletChar: text } : { format };
  const start = Number(css.get("mso-level-start-at"));
  return { format, ...(text.includes("%") ? { text } : {}), ...(start > 1 ? { start } : {}) };
}

/** pasteMath.ts, which is only loaded when there is a formula. */
export interface MathReader {
  fromMath(node: HtmlNode): MathEquation | null;
  fromWord(comment: string): MathEquation | null;
}
export const hasMath = (html: string): boolean => /<(?:\w+:)?math\b|\[if gte msEquation/i.test(html);
/** A formula in a line, which stands for one character. */
export const formulaRun = (equation: MathEquation, style: Partial<CharStyle> = {}): PastedRun => ({ text: "\uFFFC", style: { ...style, equation: { ...equation, display: false } } });

/** Where a link leads that is the number of a note in the text, and the one at the note itself: as Word and
 *  this editor write them, and LibreOffice. */
const TO_NOTE = /^#(?:_(ftn|edn)(\d+)|sd(foot|end)note(\d+)sym)$/;
const TO_TEXT = /^#(?:_(?:ftn|edn)ref\d+|sd(?:foot|end)note\d+anc)$/;
const NOTE_ID = /^(?:(ftn|edn)(\d+)|sd(foot|end)note(\d+))$/;
const noteKey = (m: RegExpExecArray | null): string | null => m && `${(m[1] ?? m[3]!).startsWith("f") ? "f" : "e"}${m[2] ?? m[4]}`;
const attribute = (node: HtmlNode, name: string): string => node.getAttribute?.(name)?.trim() ?? "";

/** The elements that hold the text of a note which the text refers to, by its key. */
function findNotes(root: HtmlNode): Map<string, HtmlNode> {
  const found = new Map<string, HtmlNode>();
  const referred = new Set<string>();
  const visit = (node: HtmlNode): void => {
    for (const child of Array.from(node.childNodes)) {
      if (child.nodeType !== 1) continue;
      const key = noteKey(NOTE_ID.exec(attribute(child, "id")));
      if (key !== null && child.nodeName.toUpperCase() === "DIV") {
        // A note holds text only. One with a picture stays at the end, with it.
        if (!hasPicture(child) && !found.has(key)) found.set(key, child);
        continue;
      }
      const to = child.nodeName.toUpperCase() === "A" ? noteKey(TO_NOTE.exec(attribute(child, "href"))) : null;
      if (to !== null) referred.add(to);
      visit(child);
    }
  };
  visit(root);
  for (const key of found.keys()) if (!referred.has(key)) found.delete(key);
  return found;
}

/** Word's comments, each with its text, by the number that the text refers to. */
function findComments(root: HtmlNode): Map<string, { author: string; node: HtmlNode }> {
  const found = new Map<string, { author: string; node: HtmlNode }>();
  const styleOf = (n: HtmlNode, name: string): string | undefined => declarations(attribute(n, "style")).get(name);
  const within = (n: HtmlNode, test: (c: HtmlNode) => string | undefined): string | undefined => {
    for (const child of Array.from(n.childNodes)) {
      const said = child.nodeType === 1 ? test(child) ?? within(child, test) : undefined;
      if (said !== undefined) return said;
    }
    return undefined;
  };
  for (const node of findAll(root, "DIV", (n) => styleOf(n, "mso-element") === "comment")) {
    const key = within(node, (n) => /^_msocom_(\d+)$/.exec(attribute(n, "name"))?.[1]);
    if (key !== undefined) found.set(key, { node, author: (within(node, (n) => styleOf(n, "mso-comment-author")) ?? "").replace(/^["']|["']$/g, "") });
  }
  return found;
}
/** "20240131T1405", on the author's clock. */
function commentTime(said = ""): number {
  const m = /^(\d{4})(\d\d)(\d\d)T(\d\d)(\d\d)$/.exec(said)?.slice(1).map(Number) as [number, number, number, number, number] | undefined;
  return m ? Math.max(0, new Date(m[0], m[1] - 1, m[2], m[3], m[4]).getTime()) : 0;
}

/** Whether all the notes in this list are among `notes`. */
const holdsOnly = (list: HtmlNode, notes: ReadonlyMap<string, HtmlNode>): boolean =>
  Array.from(list.childNodes).every((n) => (n.nodeType === 3 ? !n.textContent?.trim() : n.nodeType !== 1 || /^[HB]R$/i.test(n.nodeName) || notes.has(noteKey(NOTE_ID.exec(attribute(n, "id"))) ?? "")));

/** What a place that only holds text has of these. */
const linesIn = (blocks: PastedBlock[]): PastedText[] =>
  blocks.flatMap((b): PastedText[] =>
    b.kind === "text" ? [b] : b.kind === "table" ? b.rows.flatMap((r) => r.flatMap((c) => linesIn(c.blocks))) : b.kind === "equation" ? [{ kind: "text", runs: [formulaRun(b.equation)], para: b.align ? { align: b.align } : {} }] : []);

const isBlank = (runs: PastedRun[]): boolean => runs.every((r) => /^[ \u00a0\v]*$/.test(r.text));

class Reader {
  readonly lists: PastedLevel[][] = [];
  missingImages = 0;
  private readonly fields: Record<string, string> = {};
  private readonly sources: Source[] = [];
  private out: PastedBlock[] = [];
  private runs: PastedRun[] = [];
  /** Whether the text of `runs` ends with a blank or a break. */
  private afterBlank = false;
  /** What the next paragraph that ends is. */
  private next: Omit<PastedText, "kind" | "runs"> = { para: {} };
  private wordLists = new Map<string, number>();
  /** The HTML list that ended last, for one that goes on with `start`. */
  private lastList: { list: number; level: number; at: number } | null = null;
  private breakBefore = false;
  /** The `align` of what is around, which goes for tables too. Centred text doesn't move them. */
  private around = "";
  private readonly markers = new Map<HtmlNode, string>();

  constructor(private readonly sheet: Sheet, private readonly office: boolean, private readonly math: MathReader | null) {}

  /** Those of `findNotes`, and what was read of them. */
  private noteAt = new Map<string, HtmlNode>();
  private readonly notes: Record<string, PastedNote> = {};
  private inNote = false;

  private commentAt: ReturnType<typeof findComments> = new Map();
  private readonly comments: Record<string, PastedComment> = {};

  read(root: HtmlNode): Pasted {
    this.noteAt = findNotes(root);
    if (this.office) this.commentAt = findComments(root);
    this.children(root, {}, false);
    this.end();
    // What refers to these was left out, so they are text like the rest.
    const left = [...this.noteAt].filter(([key]) => !this.notes[key]);
    this.noteAt = new Map();
    for (const [, node] of left) this.node(node, {}, false);
    this.end();
    if (this.homeless.size > 0 && this.out.length > 0) this.out.push({ kind: "text", runs: [{ text: "", style: {} }], para: {}, comments: [...this.homeless].map((key) => ({ key, start: 0, end: 0 })) });
    for (const note of Object.values(this.notes)) note.blocks = readable(note.blocks);
    const only = this.out.length === 1 ? this.out[0]! : null;
    const inline = only?.kind === "text" && !only.named && !only.list && !only.para.borders;
    return { blocks: readable(this.out), lists: this.lists, ...(Object.keys(this.fields).length > 0 ? { fields: this.fields } : {}), ...(this.sources.length > 0 ? { sources: this.sources } : {}), ...(Object.keys(this.notes).length > 0 ? { notes: this.notes } : {}), ...(Object.keys(this.comments).length > 0 ? { comments: this.comments } : {}), inline, missingImages: this.missingImages };
  }

  /** The number of a note, in the text. */
  private noteRef(node: HtmlNode, key: string, style: Partial<CharStyle>): void {
    const text = (node.textContent ?? "").replace(/\s+/g, "");
    // Word puts the marks that it counts in brackets, also letters and signs.
    const number = /^\[(.+)\]$/.exec(text)?.[1] ?? /^\W*(\d+|[ivxlcdm]+)\W*$/i.exec(text)?.[1];
    const kind = key.startsWith("f") ? "footnote" : "endnote";
    const { link: _, ...rest } = style;
    this.push(number ?? (text || "1"), { ...rest, verticalAlign: "super", [`${kind}Ref`]: key, ...(text && !number ? { noteMark: true } : {}) });
    if (!this.notes[key]) this.notes[key] = { kind, blocks: this.textIn(this.noteAt.get(key)!, !!text && !number) };
  }

  /** Reads what a comment is about, if `css` says so: where it begins, or a later piece, which can also be the
   *  number of a note. Only the first one says when it was written. */
  private commented(css: Css, read: () => void): void {
    const begins = /_(\d+)$/.exec(css.get("mso-comment-reference") ?? "")?.[1];
    const keys = [begins, ...(css.get("mso-comment-continuation")?.match(/\d+/g) ?? [])].filter((k): k is string => k !== undefined && this.commentAt.has(k));
    if (keys.length === 0 || this.inNote) return read();
    const about = keys.map((key) => ({ key, start: this.length() }));
    this.about.push(...about);
    read();
    this.pieces(about);
    this.about.splice(-about.length);
    const parent = css.get("mso-comment-parent");
    for (const key of keys) {
      const { author, node } = this.commentAt.get(key)!;
      this.comments[key] ??= {
        author, createdAt: commentTime(css.get("mso-comment-date")),
        text: this.textIn(node).map((b) => b.runs.map((r) => r.text).join("")).join("\n").trim(),
        ...(parent && parent !== key && this.commentAt.has(parent) ? { parent } : {}),
      };
    }
  }
  private length = (): number => this.runs.reduce((n, r) => n + r.text.length, 0);
  /** The comments that are about what is read now, and where that begins in the paragraph. */
  private about: { key: string; start: number }[] = [];
  /** Comments that no text was there for yet. */
  private homeless = new Set<string>();
  /** What the comments are about of the paragraph so far. A picture can end it in the middle. */
  private pieces(about = this.about): void {
    const end = this.length();
    for (const a of about) {
      (this.next.comments ??= []).push({ ...a, end });
      a.start = 0;
    }
  }
  /** A comment can't be on a picture, nor on a line that isn't kept: it goes to the text above, or else to the next. */
  private rehome(comments: PastedText["comments"] = []): void {
    if (comments.length === 0) return;
    const above = this.out.filter((b) => b.kind === "text").at(-1);
    const end = above?.runs.reduce((n, r) => n + r.text.length, 0) ?? 0;
    for (const { key } of comments) {
      if (!above) this.homeless.add(key);
      else if (!above.comments?.some((c) => c.key === key)) above.comments = [...(above.comments ?? []), { key, start: end, end }];
    }
  }

  /** The text of a note or a comment, the note without its number. */
  private textIn(node: HtmlNode, ownMark = true): PastedText[] {
    const outside = { out: this.out, runs: this.runs, afterBlank: this.afterBlank, next: this.next, open: this.open, lastList: this.lastList, breakBefore: this.breakBefore, around: this.around, about: this.about, homeless: this.homeless };
    Object.assign(this, { out: [], runs: [], afterBlank: false, next: { para: {} }, open: null, lastList: null, breakBefore: false, around: "", about: [], homeless: new Set() });
    this.inNote = true;
    this.numberFollows = !ownMark;
    this.children(node, {}, false);
    this.end();
    this.inNote = this.numberFollows = false;
    const blocks = linesIn(this.out);
    Object.assign(this, outside);
    return blocks;
  }
  /** Whether the number of the note that is read is still to come. */
  private numberFollows = false;

  private css(el: HtmlNode): Css {
    const tag = el.nodeName.toLowerCase();
    const out: Css = new Map();
    const add = (key: string): void => this.sheet.rules.get(key)?.forEach((value, name) => out.set(name, value));
    add(tag);
    for (const name of (el.getAttribute?.("class") ?? "").toLowerCase().split(/\s+/).filter(Boolean)) {
      add(`.${name}`);
      add(`${tag}.${name}`);
    }
    return declarations(el.getAttribute?.("style") ?? "", out);
  }

  private push(text: string, style: Partial<CharStyle>): void {
    this.afterBlank = /[ \v]$/.test(text.slice(-1));
    const last = this.runs.at(-1);
    if (last && last.style === style) last.text += text;
    else this.runs.push({ text, style });
  }

  /** End the paragraph; `keepEmpty` for one that the source has as an empty line. */
  private end(keepEmpty = false): void {
    this.pieces();
    const runs = this.runs;
    this.runs = [];
    const { next } = this;
    this.next = { para: {} };
    const last = runs.at(-1);
    if (!last) return this.rehome(next.comments);
    if (this.breakBefore) next.para.pageBreakBefore = true;
    this.breakBefore = false;
    if (isBlank(runs)) {
      const lines = Math.max(runs.reduce((n, r) => n + r.text.split("\v").length - 1, 0), keepEmpty ? 1 : 0);
      if (lines === 0) this.rehome(next.comments);
      for (let i = 0; i < lines; i++) {
        this.out.push({ kind: "text", runs: [{ text: "", style: last.style }], ...next });
      }
      return;
    }
    // A break at the end of a paragraph doesn't show in a browser.
    let length = last.text.length - (last.text.endsWith("\v") ? 1 : 0);
    while (last.text[length - 1] === " ") length--;
    last.text = last.text.slice(0, length);
    if (this.homeless.size > 0) next.comments = [...[...this.homeless].map((key) => ({ key, start: 0, end: 0 })), ...(next.comments ?? [])];
    this.homeless.clear();
    this.out.push({ kind: "text", runs: runs.filter((r) => r.text !== ""), ...next });
  }

  private children(node: HtmlNode, style: Partial<CharStyle>, pre: boolean): void {
    let [taken, instead] = [false, false]; // the picture of a formula, for programs that can't read Word's
    for (const child of Array.from(node.childNodes)) {
      const said = child.nodeType === 8 ? child.textContent ?? "" : "";
      if (instead) instead = !said.startsWith("[endif]");
      else if (said.startsWith("[if gte msEquation")) taken = this.formula(this.math?.fromWord(said), style);
      else if (said.startsWith("[if !msEquation")) instead = taken;
      else this.node(child, style, pre);
    }
  }

  private formula(equation: MathEquation | null | undefined, style: Partial<CharStyle>): boolean {
    if (!equation) return false;
    if (equation.display) {
      const { align } = this.next.para;
      this.end();
      this.out.push({ kind: "equation", equation, ...(align === "left" || align === "right" ? { align } : {}) });
    } else {
      this.runs.push(formulaRun(equation, style));
      this.afterBlank = false;
    }
    return true;
  }

  private text(said: string, style: Partial<CharStyle>, pre: boolean): void {
    const value = said.replace(/\uFFFC/g, ""); // it stands for something that isn't here
    if (pre) return this.push(value.replace(/\r\n?|\n/g, "\v"), style);
    const text = value.replace(/[ \t\r\n\f]+/g, " ");
    const cut = this.runs.length === 0 || this.afterBlank ? text.replace(/^ /, "") : text;
    if (cut) this.push(cut, style);
  }

  private node(node: HtmlNode, style: Partial<CharStyle>, pre: boolean): void {
    if (node.nodeType === 3) return this.text(node.textContent ?? "", style, pre);
    if (node.nodeType !== 1) return;
    const tag = node.nodeName.toUpperCase();
    const attr = (name: string): string => node.getAttribute?.(name) ?? "";
    const css = this.css(node);
    if (SKIPPED.has(tag) || css.get("display") === "none" || css.get("mso-hide") === "all") return;
    if (css.get("mso-list")?.toLowerCase() === "ignore" || css.get("mso-element") === "comment-list" || /MsoCommentReference/.test(attr("class"))) return;
    if (!this.inNote && tag === "DIV") {
      if (this.noteAt.has(noteKey(NOTE_ID.exec(attr("id"))) ?? "")) return;
      // The line above the notes, if none of them stays here.
      if (/^(footnote|endnote)-list$/.test(css.get("mso-element") ?? "") && this.noteAt.size > 0 && holdsOnly(node, this.noteAt)) return;
    }
    if (tag === "A" && !this.inNote) {
      const key = noteKey(TO_NOTE.exec(attr("href").trim()));
      if (key !== null && this.noteAt.has(key)) {
        // Each comment that goes on here has a span of its own, one in the other.
        const spans = (n: HtmlNode): HtmlNode[] => findAll(n, "SPAN").flatMap((s) => [s, ...spans(s)]);
        const all = this.commentAt.size > 0 ? [css, ...spans(node).map((s) => this.css(s))] : [];
        return all.reduce((read, own) => () => this.commented(own, read), () => this.noteRef(node, key, charOf(tag, css, style, null)))();
      }
    }
    if (tag === "A" && this.numberFollows && TO_TEXT.test(attr("href").trim())) {
      this.numberFollows = false;
      return;
    }
    if (/page/.test(css.get("break-before") ?? "") || css.get("page-break-before") === "always") this.breakBefore = true;

    if (tag === "BR") {
      if (attr("class") === "Apple-interchange-newline" || css.get("page-break-before") === "always") return;
      return this.push("\v", style);
    }
    if (tag === "HR") {
      this.end();
      this.out.push({ kind: "text", runs: [{ text: "", style: {} }], para: { borders: { bottom: { color: "#808080", widthPx: 1 } } } });
      return;
    }
    if (tag === "IMG") return this.image(attr("src"), attr, css);
    if (tag === "MATH") return void this.formula(this.math?.fromMath(node), style);
    if (this.math && /\bkatex-html\b/.test(attr("class"))) return; // the same formula again, letter by letter
    if (tag === "TABLE") return this.table(node, style, attr);
    const list = attr("data-cw-bibliography");
    if (list) {
      this.end();
      this.out.push({ kind: "bibliography", all: (parsed(list) as { all?: unknown } | null)?.all === true });
      return;
    }
    const tabs = Number(css.get("mso-tab-count"));
    if (tabs > 0) return this.push("\t".repeat(Math.min(tabs, 100)), style);

    const href = tag === "A" ? attr("href").trim() : "";
    // Word links to notes and comments by places in the file that don't come along.
    const link = /^(https?:|mailto:|tel:|ftp:|#(?!_ftn|_edn|_msocom|_Toc))/i.test(href) ? href : null;
    const inner = charOf(tag, css, style, link);
    // A link has its own look.
    if (inner.link) {
      delete inner.color;
      delete inner.underline;
    }
    const field = attr("data-cw-field");
    const bar = field.indexOf("|");
    if (bar > 0) {
      inner.fieldId = field.slice(0, bar);
      this.fields[inner.fieldId] = field.slice(bar + 1);
      const sources = parsed(attr("data-cw-sources"));
      if (Array.isArray(sources)) this.sources.push(...sources.flatMap((s) => cleanSource(s) ?? []));
    }
    const keep = css.has("white-space") ? /^pre|break-spaces/.test(css.get("white-space")!) : pre || tag === "PRE";

    if (tag === "UL" || tag === "OL") return this.list(node, tag, inner, attr, css);
    if (!BLOCKS.has(tag)) return this.commented(css, () => this.children(node, inner, keep));

    this.end();
    const { around } = this;
    this.around = tag === "CENTER" ? "center" : /^-(?:webkit|moz)-(\w+)$/.exec(css.get("text-align") ?? "")?.[1] ?? (attr("align").toLowerCase() || around);
    this.next = this.paragraph(tag, css, attr, node);
    const targets = parseTargets(attr("data-cw-targets"));
    if (targets) this.next.targets = targets;
    if (this.next.named) {
      // The document's own heading style decides how it looks.
      this.children(node, {}, keep);
      for (const r of this.runs) r.style = headingStyle(r.style);
    } else this.children(node, inner, keep);
    this.end(tag === "P" || tag === "LI");
    this.around = around;
  }

  private paragraph(tag: string, css: Css, attr: (name: string) => string, node: HtmlNode): Omit<PastedText, "kind" | "runs"> {
    const para: Partial<ParaStyle> = {};
    // Excel says "general" where the attribute has the alignment.
    const said = css.get("text-align") ?? "general";
    const align = said === "general" ? attr("align").toLowerCase() : said;
    if (align === "center" || align === "right" || align === "justify") para.align = align;
    if (attr("dir") === "rtl" || css.get("direction") === "rtl") {
      para.direction = "rtl";
      if (para.align === "right") delete para.align; // the start of the line
    }
    if (tag === "BLOCKQUOTE") para.indentLeftPx = 40;

    const heading = /^H([1-6])$/.exec(tag)?.[1];
    const word = /^Mso(Title|Subtitle)$/i.exec(attr("class").split(" ")[0] ?? "")?.[1]?.toLowerCase();
    const named = heading ? `heading ${heading}` : word;
    if (named) return { named, para };

    const sides = (css.get("margin") ?? "").split(/\s+/).filter(Boolean);
    const margin = (side: "top" | "bottom" | "left"): string | undefined =>
      css.get(`margin-${side}`) ?? (side === "top" ? sides[0] : side === "bottom" ? sides[2] ?? sides[0] : sides[3] ?? sides[1] ?? sides[0]);
    // Browsers put the spacing of a web page in pixels, which says nothing about a printed one.
    const printed = (value: string | undefined): number | null => (value && !/px\s*$/.test(value) ? lengthPx(value) : null);
    const [top, bottom, left, first] = [printed(margin("top")), printed(margin("bottom")), printed(margin("left")), printed(css.get("text-indent"))];
    if (top !== null) para.spaceBeforePx = Math.max(0, top);
    if (bottom !== null) para.spaceAfterPx = Math.max(0, bottom);

    const mso = /\b(l\d+)\s+level(\d+)(?:\s+(lfo\d+))?/i.exec(css.get("mso-list") ?? "");
    if (mso) {
      const level = Math.min(8, Number(mso[2]) - 1);
      const key = `${mso[1]} ${mso[3] ?? ""}`.toLowerCase();
      let list = this.wordLists.get(key);
      if (list === undefined) {
        list = this.newList();
        this.wordLists.set(key, list);
      }
      this.lists[list]![level] ??= wordLevel(this.sheet.levels.get(`${mso[1]}:level${mso[2]}`.toLowerCase()), this.marker(node), level);
      return { list: { list, level }, para };
    }

    if (left && left > 0) para.indentLeftPx = left;
    if (first) para.indentFirstLinePx = first;
    return { para };
  }

  /** The bullet or number that Word writes out for programs without lists. */
  private marker(node: HtmlNode): string {
    let found = this.markers.get(node);
    if (found === undefined) this.markers.set(node, (found = this.findMarker(node)));
    return found;
  }
  private findMarker(node: HtmlNode): string {
    for (const child of Array.from(node.childNodes)) {
      if (child.nodeType !== 1) continue;
      if (this.css(child).get("mso-list")?.toLowerCase() === "ignore") return child.textContent ?? "";
      const inside = this.marker(child);
      if (inside) return inside;
    }
    return "";
  }

  /** Each is an op, which copies the lists that there are. What comes after so many goes on in the last. */
  private newList(): number {
    return this.lists.length < MAX_LISTS ? this.lists.push([]) - 1 : MAX_LISTS - 1;
  }

  private open: { list: number; level: number } | null = null;

  private list(node: HtmlNode, tag: string, style: Partial<CharStyle>, attr: (name: string) => string, css: Css): void {
    this.end();
    const items = Array.from(node.childNodes).filter((n) => n.nodeType === 1);
    const firstItem = items.find((n) => n.nodeName.toUpperCase() === "LI");
    const itemCss = firstItem ? this.css(firstItem) : new Map<string, string>();
    const aria = Number(firstItem?.getAttribute?.("aria-level") ?? firstItem?.getAttribute?.("data-aria-level"));
    const outer = this.open;
    const level = Math.min(8, aria > 0 ? aria - 1 : outer ? outer.level + 1 : 0);
    const type = attr("type") || (css.get("list-style-type") ?? itemCss.get("list-style-type") ?? "");
    const start = Number(attr("start"));
    const spec: PastedLevel = tag === "UL" ? { format: "bullet" } : { format: CSS_FORMATS[type] ?? "decimal", ...(start > 1 ? { start } : {}) };

    const last = this.lastList;
    // Word on the web makes a list of every item.
    const goesOn =
      last?.at === this.out.length &&
      (level > 0 || start > 1 || tag === "UL") &&
      (this.lists[last.list]![level]?.format ?? spec.format) === spec.format;
    const list = outer?.list ?? (goesOn ? last.list : this.newList());
    this.lists[list]![level] ??= spec;
    this.open = { list, level };
    for (const item of items) {
      if (item.nodeName.toUpperCase() === "LI") this.item(item, style, { list, level });
      else this.node(item, style, false);
    }
    this.end();
    this.open = outer;
    this.lastList = { list, level, at: this.out.length };
  }

  private item(node: HtmlNode, style: Partial<CharStyle>, at: { list: number; level: number }): void {
    this.end();
    const from = this.out.length;
    this.node(node, style, false);
    // The first paragraph of an item has the bullet, the others stand under it.
    const mine = this.out.slice(from).filter((b): b is PastedText => b.kind === "text" && !b.list);
    mine.forEach((b, i) => {
      if (i === 0) b.list = at;
      else b.para.indentLeftPx = levelIndentPx(at.level);
    });
  }

  private image(src: string, attr: (name: string) => string, css: Css): void {
    const [widthPx, heightPx] = (["width", "height"] as const).map((side) => sizePx(css.get(side), attr(side)));
    if ((widthPx ?? 9) <= 2 || (heightPx ?? 9) <= 2) return; // a pixel that counts visitors
    if (!/^data:image\//i.test(src)) {
      this.missingImages++;
      return;
    }
    const { next } = this;
    this.end();
    const { comments: _, ...rest } = next;
    this.next = { ...rest, para: { ...next.para } };
    const alt = attr("alt").trim();
    this.out.push({ kind: "image", src, ...(widthPx ? { widthPx } : {}), ...(heightPx ? { heightPx } : {}), ...(alt ? { alt } : {}) });
  }

  private table(node: HtmlNode, style: Partial<CharStyle>, attr: (name: string) => string): void {
    this.end();
    const rows: HtmlNode[] = [];
    const cols: HtmlNode[] = [];
    const ruler: HtmlNode[] = [];
    const find = (n: HtmlNode): void => {
      for (const child of Array.from(n.childNodes)) {
        const tag = child.nodeName.toUpperCase();
        // Office ends a table whose cells don't line up with an empty row that only has the widths.
        if (tag === "TR" && child.getAttribute?.("height") === "0" && !child.textContent?.trim() && !hasPicture(child)) ruler.push(child);
        else if (tag === "TR") rows.push(child);
        else if (tag === "COL") cols.push(child);
        else if (/^(THEAD|TBODY|TFOOT|COLGROUP)$/.test(tag)) find(child);
        else if (tag === "CAPTION") this.node(child, style, false);
      }
    };
    find(node);
    this.end();
    const cellsOf = (row: HtmlNode): HtmlNode[] => Array.from(row.childNodes).filter((n) => /^T[DH]$/i.test(n.nodeName));
    if (cols.length === 0) cols.push(...ruler.flatMap(cellsOf));
    const total = rows.reduce((n, r) => n + cellsOf(r).length, 0);
    // A page that is laid out with tables isn't a table.
    if (total <= 1 || /^(presentation|none)$/.test(attr("role"))) {
      for (const row of rows) for (const c of cellsOf(row)) this.children(c, style, false), this.end();
      return;
    }
    const css = this.css(node);
    const base = charOf("TABLE", css, style, null);
    const heights: RowProps["height"][] = [];
    const out = rows.map((row, i) => {
      const rowCss = this.css(row);
      const rowAttr = (name: string): string => row.getAttribute?.(name) ?? "";
      const rowStyle = charOf("TR", rowCss, base, null);
      const made = cellsOf(row).map((c) => this.cell(c, rowStyle, fillOf(rowCss, rowAttr("bgcolor")), attr("cellpadding")));
      heights[i] = heightOf(rowCss, rowAttr("height"), this.office ? 0 : Math.max(0, ...made.map((c) => (c.padding?.top ?? 0) + (c.padding?.bottom ?? 0))));
      return made;
    });
    // A table of Word's without lines says nothing of them.
    const lined =
      /^Mso/i.test(attr("class")) ||
      out.some((r) => r.some((c) => Object.keys(c.borders!).length > 0)) ||
      rows.some((r) => cellsOf(r).some((c) => /border(-(top|right|bottom|left|style))?:\s*none/i.test(c.getAttribute?.("style") ?? "")));
    if (!lined) for (const c of out.flat()) delete c.borders;
    const count = out.reduce((most, r) => Math.max(most, r.reduce((n, c) => n + (c.colSpan ?? 1), 0)), 0);
    const spans = cols.map((c) => spanOf(c.getAttribute?.("span")));
    const fits = count <= MAX_SPAN && spans.reduce((n, span) => n + span, 0) === count;
    const widths = fits ? cols.flatMap((c, i) => new Array<number | undefined>(spans[i]!).fill(widthOf(this.css(c), c.getAttribute?.("width") ?? "").widthPx)) : [];
    const known = widths.length === count && widths.every((w) => w !== undefined);
    const sides = partsOf(css.get("margin"));
    const right = css.get("margin-right")?.toLowerCase() ?? sides[1] ?? sides[0];
    const left = css.get("margin-left")?.toLowerCase() ?? sides[3] ?? sides[1] ?? sides[0];
    const align = left === "auto" ? (right === "auto" ? "center" : "right") : attr("align").toLowerCase() || this.around;
    const rightToLeft = attr("dir").toLowerCase() === "rtl" || css.get("direction") === "rtl";
    const indentPx = round2(lengthPx(left) ?? 0);
    const cells = out.flat();
    this.out.push({
      kind: "table",
      rows: out,
      // From right to left, the right is where a table stands anyway.
      ...(align === "center" || (align === "right" && !rightToLeft) ? { align } : indentPx ? { indentPx } : {}),
      ...(rightToLeft ? { rightToLeft } : {}),
      ...(heights.some(Boolean) ? { heights } : {}),
      ...(known ? { widthsPx: widths as number[] } : {}),
      ...(cells.some((c) => c.widthPercent) && !cells.some((c) => c.widthPx) ? { percent: Math.min(100, widthOf(css, attr("width")).widthPercent ?? 100) } : {}),
    });
  }

  private cell(node: HtmlNode, style: Partial<CharStyle>, behind: string | null, cellpadding: string): PastedCell {
    const css = this.css(node);
    const attr = (name: string): string => node.getAttribute?.(name) ?? "";
    const outside = { out: this.out, open: this.open };
    this.out = [];
    this.open = this.lastList = null;
    this.next = this.paragraph("TD", new Map([...css].filter(([k]) => k === "text-align")), attr, node);
    const { align } = this.next.para;
    this.children(node, charOf(node.nodeName.toUpperCase(), css, style, null), false);
    this.end();
    // A table in a cell becomes its lines.
    const blocks = this.out.flatMap((b) => (b.kind === "table" ? b.rows.flatMap((r) => r.flatMap((c) => c.blocks)) : b.kind === "bibliography" ? [] : b.kind === "equation" ? [{ kind: "text" as const, runs: [formulaRun(b.equation)], para: b.align ? { align: b.align } : {} }] : [b]));
    this.out = outside.out;
    this.open = outside.open;
    this.lastList = null;
    if (align) for (const b of blocks) if (b.kind === "text") b.para.align ??= align;
    const cell: PastedCell = { blocks, borders: linesOf(css), ...widthOf(css, attr("width")) };
    const [colSpan, rowSpan] = [spanOf(attr("colspan")), spanOf(attr("rowspan"), MAX_ROWS)];
    if (colSpan > 1) cell.colSpan = colSpan;
    if (rowSpan > 1) cell.rowSpan = rowSpan;
    const fill = fillOf(css, attr("bgcolor")) ?? behind;
    if (fill && fill !== "#ffffff") cell.shading = fill;
    // Excel has some for browsers, which its own style sheet says to ignore.
    const padding = this.sheet.rules.get("td")?.has("mso-ignore") ? undefined : paddingOf(css, cellpadding);
    if (padding) cell.padding = padding;
    const vertical = css.get("vertical-align") ?? attr("valign");
    if (vertical === "middle") cell.vAlign = "center";
    // Excel says "bottom" of every cell, which only shows in a tall one.
    if (vertical === "bottom" && !this.office) cell.vAlign = "bottom";
    return cell;
  }
}

const MAX_LISTS = 1000;
/** As many columns and rows as a cell can have in a browser. */
const [MAX_SPAN, MAX_ROWS] = [1000, 65534];
const spanOf = (value: string | null | undefined, max = MAX_SPAN): number => Math.min(max, Math.max(1, Math.floor(Number(value)) || 1));

function headingStyle(style: Partial<CharStyle>): Partial<CharStyle> {
  const { italic, underline, strikethrough, verticalAlign, link, fieldId, equation, footnoteRef, endnoteRef, noteMark } = style;
  return {
    ...(italic ? { italic } : {}),
    ...(underline ? { underline } : {}),
    ...(strikethrough ? { strikethrough } : {}),
    ...(verticalAlign ? { verticalAlign } : {}),
    ...(link ? { link } : {}),
    ...(fieldId ? { fieldId } : {}),
    ...(equation ? { equation } : {}),
    ...(footnoteRef ? { footnoteRef } : {}),
    ...(endnoteRef ? { endnoteRef } : {}),
    ...(noteMark ? { noteMark } : {}),
  };
}

/** Anybody can write to the clipboard, so this may be anything. */
function parsed(json: string): unknown {
  try {
    return json ? JSON.parse(json) : undefined;
  } catch {
    return undefined;
  }
}

function parseTargets(json: string): PasteTarget[] | undefined {
  if (!json) return undefined;
  try {
    const all = JSON.parse(json) as PasteTarget[];
    const good = all.filter((t) => typeof t.name === "string" && isHiddenBookmark(t.name) && Number.isInteger(t.start) && Number.isInteger(t.end) && t.start >= 0 && t.end > t.start);
    return good.length > 0 ? good : undefined;
  } catch {
    return undefined;
  }
}

function findAll(node: HtmlNode, tag: string, test: (n: HtmlNode) => boolean = () => true, out: HtmlNode[] = []): HtmlNode[] {
  for (const child of Array.from(node.childNodes)) {
    if (child.nodeName.toUpperCase() === tag && test(child)) out.push(child);
    else findAll(child, tag, test, out);
  }
  return out;
}

/** `root` is the whole document of the HTML; null if there is nothing in it to paste. */
export function readPasted(root: HtmlNode, html: string, math: MathReader | null = null): Pasted | null {
  const office = /urn:schemas-microsoft-com|class="?Mso/i.test(html);
  // Only Office describes its text in a style sheet; a browser writes it on the elements.
  const sheet = readSheet(office ? findAll(root, "STYLE").map((s) => s.textContent ?? "").join("\n") : "");
  const pasted = new Reader(sheet, office, math).read(findAll(root, "BODY")[0] ?? root);
  return pasted.blocks.length > 0 || pasted.missingImages > 0 ? pasted : null;
}

export const parsePasted = (html: string, math: MathReader | null): Pasted | null => readPasted(new DOMParser().parseFromString(html, "text/html"), html, math);
