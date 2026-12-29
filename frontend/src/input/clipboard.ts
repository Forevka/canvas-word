// Clipboard bridge.
// Copy/cut: serialize the selected model fragment to text/html + text/plain —
// the HTML flavor is what makes paste into real Word / Google Docs keep styles.
// Paste is in pasteHtml.ts.

import type { Block, BookmarkRange, CarriedObject, CharStyle, CustomBlock, Document, GridRect, GridSlot, ListDefinition, ListLevel, ListNumberFormat, ParaStyle, Paragraph, ReviewLayer, Run, TableBlock, TableCell, TableRow } from "@cw/shared";
import type { DocPosition, MathEquation } from "@cw/shared";
import { BAND_CONTAINERS, bakeSuggestions, bandParagraphIds, blockById, bodyParagraphs, buildTableGrid, bytesToBase64, citationItems, containerBlocks, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, displayDocument, headingLevels, isAddinField, isCollapsed, isHiddenBookmark, isHiddenParagraph, markerPattern, markerText, mathToPlainText, normalizeRect, paragraphsOf, shapeTextParagraphIds, sliceRuns, sourcesOf, toShownOffset, withTableLines, withTokensShown } from "@cw/shared";
import { textOfRuns } from "@cw/shared";
import { headingLevelOf } from "../a11y/mirror";
import { shapeAccessibleName } from "../a11y/shapeAnnounce";
import { findTableById } from "../editor/commands";
import { cellCss, read, safeLink, type Marker, type Note, type Reading } from "../export/text/common";
import { bodyRoom, columnWidths, DEFAULT_CELL_MARGIN, eachTable, textWidth } from "../import/docx/tableWidth";
import type { ShowToken } from "../layout/tokens";
import { serializeMathml } from "../mathml/serialize";
import { mathToLatex } from "../mathml/toLatex";
import { mediaStore } from "../media/store";
import type { PasteTarget } from "./pasteHtml";

export interface FragmentBlock {
  runs: Run[];
  style: ParaStyle;
  /** What cross-references point at in it. */
  targets?: PasteTarget[];
}

export interface DocFragment {
  blocks: FragmentBlock[];
  /** True for a partial single paragraph (inline paste, no paragraph breaks). */
  inline: boolean;
}

// ---------------------------------------------------------------------------
// What is copied. Suggestions count as made: a struck word isn't part of the text any more,
// and elsewhere nothing would say so.

export interface Flavors {
  html: string;
  text: string;
  /** Hidden text was left out, which cutting takes away all the same. */
  hidden?: true;
}

/** The clipboard flavors of the text between two places. `pages` has the page numbers that the
 *  entries of a table of contents show. `all`: everything is selected, also what stands before the
 *  first letter and after the last. */
export function copyRange(model: Document, review: ReviewLayer, start: DocPosition, end: DocPosition, pages?: ReadonlyMap<string, string>, show?: ShowToken, all = false): Flavors {
  const made = bakeSuggestions(model, review, "accept");
  let [doc, from, to] = [made.doc, made.mapPosition(start), made.mapPosition(end)];
  if (isCollapsed({ anchor: from, focus: to })) [doc, from, to] = [model, start, end]; // only struck words are selected, so they are meant
  // A selection in the body passes over text boxes, headers and footers.
  const [boxes, bands] = [shapeTextParagraphIds(doc), bandParagraphIds(doc)];
  const paras = paragraphsOf(doc).filter((p) => boxes.has(p.id) === boxes.has(from.blockId) && bands.has(p.id) === bands.has(from.blockId) && !isHiddenParagraph(p));
  return rangeToClipboard(doc, paras, from, to, pages, show, all);
}

/** The clipboard flavors of a rectangle of cells. */
export function copyCells(model: Document, review: ReviewLayer, tableId: string, rect: GridRect, show?: ShowToken): Flavors | null {
  const now = displayDocument(bakeSuggestions(model, review, "accept").doc).doc;
  const doc = show ? withTokensShown(now, (p, t) => show(t, p.id)).doc : now;
  const found = findTableById(doc, tableId);
  return found && tableRectToClipboard(found.table, rect, doc);
}

/** The clipboard flavors of selected objects. What only this editor can draw is its text, or its name. */
export function copyObjects(model: Document, review: ReviewLayer, ids: ReadonlySet<string>, show?: ShowToken): Flavors {
  const made = bakeSuggestions(model, review, "accept").doc;
  const { doc: reads, entries } = displayDocument(made);
  const doc = show ? withTokensShown(reads, (p, t) => show(t, p.id)).doc : reads;
  const named = (text: string): Paragraph => ({ kind: "paragraph", id: "", revision: 0, runs: [{ text, style: DEFAULT_CHAR_STYLE }], style: DEFAULT_PARA_STYLE });
  const shown = (b: Block): Block[] => {
    if (!ids.has(b.id) && !ids.has(entries.get(b.id) ?? "")) return b.kind === "table" ? b.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks.flatMap(shown))) : [];
    if (b.kind === "shape") return b.text?.blocks.some((x) => textOfRuns(x.runs)) ? b.text.blocks : [named(shapeAccessibleName(b))];
    if (b.kind !== "custom") return [b];
    const { label, alt } = (b.data ?? {}) as Partial<CarriedObject>;
    return [named([label, alt].filter((x) => typeof x === "string" && x).join(": ") || b.customType)];
  };
  const blocks = (["body", ...BAND_CONTAINERS] as const).flatMap((where) => containerBlocks(doc, where).flatMap(shown));
  const c = copied(doc, blocks);
  return flavors(blocksToHtml(blocks, c), blocksToText(blocks.filter((b) => b.kind !== "image"), c), c);
}

// ---------------------------------------------------------------------------
// Extraction

const hasPlace = (b: Block, at: DocPosition): boolean => b.id === at.blockId || (b.kind === "table" && b.rows.some((r) => rowHasPlace(r, at)));
const rowHasPlace = (r: TableRow, at: DocPosition): boolean => r.cells.some((c) => c.blocks.some((b) => hasPlace(b, at)));

/** What is between two places of one text, or up to its end: a part of the first and last
 *  paragraph, and of a table the rows, unless both are in the same cell. The cells before the
 *  first place and after the last are empty: they aren't marked on the page, and stay when what
 *  is selected is deleted. */
function between(blocks: Block[], from: DocPosition | null, to: DocPosition | null): Block[] {
  const first = from ? blocks.findIndex((b) => hasPlace(b, from)) : 0;
  const last = to ? blocks.findIndex((b) => hasPlace(b, to)) : blocks.length - 1;
  return blocks.slice(first, last + 1).flatMap((b, i): Block[] => {
    const start = i === 0 ? from : null;
    const end = i === last - first ? to : null;
    if (b.kind === "paragraph") return [{ ...b, runs: sliceRuns(b.runs, start?.offset ?? 0, end?.offset ?? textOfRuns(b.runs).length) }];
    if (b.kind !== "table" || !(start || end)) return [b];
    const cells = b.rows.flatMap((r) => r.cells);
    const cellOf = (at: DocPosition): TableCell | undefined => cells.find((c) => c.blocks.some((x) => hasPlace(x, at)));
    const [head, tail] = [start ? cellOf(start) : cells[0], end ? cellOf(end) : cells.at(-1)];
    if (!head || !tail) return [];
    if (start && end && head === tail) return between(head.blocks, start, end);
    const selected = new Map(cells.slice(cells.indexOf(head), cells.indexOf(tail) + 1).map((c) => [c, between(c.blocks, c === head ? start : null, c === tail ? end : null)]));
    const row = (c: TableCell): number => b.rows.findIndex((r) => r.cells.includes(c));
    const grid = buildTableGrid(b);
    const { r0, r1 } = normalizeRect(grid, { r0: row(head), c0: 0, r1: row(tail), c1: grid.cols - 1 });
    return [{ ...b, rows: b.rows.slice(r0, r1 + 1).map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: selected.get(c) ?? [] })) })) }];
  });
}

/** The hidden bookmarks within one paragraph, by paragraph. */
const hiddenIn = new WeakMap<object, Map<string, [string, BookmarkRange][]>>();
function hiddenBookmarks(doc: Document): Map<string, [string, BookmarkRange][]> {
  const all = doc.bookmarks ?? {};
  let found = hiddenIn.get(all);
  if (found) return found;
  hiddenIn.set(all, (found = new Map()));
  for (const [name, r] of Object.entries(all)) {
    if ((!r.whole && r.start.blockId !== r.end.blockId) || !isHiddenBookmark(name)) continue;
    const same = found.get(r.start.blockId);
    if (same) same.push([name, r]);
    else found.set(r.start.blockId, [[name, r]]);
  }
  return found;
}

const shownRuns = (runs: Run[]): Run[] => runs.filter((r) => !r.style.hidden);

/** The hidden bookmarks that are all in `p`, which is a paragraph from the place `from` on. */
function targetsIn(doc: Document, p: Paragraph, from: number): PasteTarget[] {
  const length = textOfRuns(blockById(doc, p.id)?.runs ?? []).length;
  const to = from + textOfRuns(p.runs).length;
  const at = (offset: number): number => textOfRuns(shownRuns(sliceRuns(p.runs, 0, offset - from))).length;
  return (hiddenBookmarks(doc).get(p.id) ?? []).flatMap(([name, r]) => {
    const [start, end] = r.whole ? [0, length] : [r.start.offset, r.end.offset];
    return start >= from && end <= to && at(end) > at(start) ? [{ name, start: at(start), end: at(end), ...(r.whole ? { whole: true as const } : {}) }] : [];
  });
}

// ---------------------------------------------------------------------------
// Serialization (export)

const escapeHtml = (s: string): string =>
  s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

const attribute = (name: string, value: string | undefined): string =>
  value === undefined ? "" : ` ${name}="${escapeHtml(value).replace(/"/g, "&quot;")}"`;

/** What all that is copied together shares. Fields, what a cross-reference points at, and the
 *  sources of citations, each with the first that cites it, keep captions, cross-references and
 *  citations alive when they are put down elsewhere. */
interface Copied {
  /** As it reads. */
  doc: Document;
  /** Where it begins, if within a paragraph. */
  from: DocPosition | undefined;
  given: Set<string>;
  /** Of the lists of sources that other programs made, those that all of is there. */
  whole: ReadonlySet<string>;
  /** The lists of sources, by the paragraphs that are their entries. */
  lists: ReadonlyMap<string, CustomBlock>;
  reading: Reading;
  headingLevel: ReturnType<typeof headingLevels>;
  /** The notes that it refers to. */
  notes: Set<Note>;
  numbering: Numbering[];
  /** How wide the columns of each table are, in px. */
  widths: ReadonlyMap<string, number[]>;
  /** See Flavors. */
  hidden: boolean;
}

/** `blocks` is what is copied, `story` the text that it is from, for the numbers of lists. */
function copied(doc: Document, blocks: Block[], story: Block[] = doc.blocks, from?: DocPosition, lists: ReadonlyMap<string, CustomBlock> = new Map()): Copied {
  const lengths = (paras: Paragraph[]): Map<string, number> => {
    const out = new Map<string, number>();
    for (const { style, text } of paras.flatMap((p) => p.runs)) {
      const def = style.fieldId !== undefined ? doc.fields?.[style.fieldId] : undefined;
      if (def?.kind === "custom" && isAddinField(def)) out.set(def.id, (out.get(def.id) ?? 0) + text.length);
    }
    return out;
  };
  const here = lengths(bodyParagraphs({ ...doc, blocks }));
  const all = here.size > 0 ? lengths(paragraphsOf(doc)) : here;
  const whole = new Set([...here].filter(([id, n]) => n === all.get(id)).map(([id]) => id));
  const widths = new Map<string, number[]>();
  eachTable(story, story === doc.blocks ? bodyRoom(doc) : () => textWidth(doc.section), (t, room) => {
    if (t.widthMode !== "autofitContents") widths.set(t.id, columnWidths(t, room).widths.map((w) => w / 15));
  });
  return { doc, from, given: new Set(), whole, lists, reading: read({ ...doc, blocks: story }), headingLevel: headingLevels(doc), notes: new Set(), numbering: [], widths, hidden: false };
}
function sourcesAttribute(fieldId: string | undefined, { doc, given }: Copied): string {
  const tags = citationItems(doc, fieldId)?.map((it) => it.tag).filter((t) => sourcesOf(doc).has(t) && !given.has(t)) ?? [];
  if (tags.length === 0) return "";
  tags.forEach((t) => given.add(t));
  return attribute("data-cw-sources", JSON.stringify([...new Set(tags)].map((t) => sourcesOf(doc).get(t))));
}
function targetsAttribute(p: Paragraph, { doc, from }: Copied): string {
  const targets = targetsIn(doc, p, p.id === from?.blockId ? from.offset : 0);
  return attribute("data-cw-targets", targets.length ? JSON.stringify(targets) : undefined);
}

function charCss(s: CharStyle): string {
  const css: string[] = [
    `font-family:${s.fontFamily}`,
    `font-size:${s.fontSizePx}px`,
    `color:${s.color}`,
  ];
  if (s.bold) css.push("font-weight:700");
  if (s.italic) css.push("font-style:italic");
  if (s.highlightColor) css.push(`background-color:${s.highlightColor}`);
  if (s.verticalAlign) css.push(`vertical-align:${s.verticalAlign}`);
  const deco: string[] = [];
  if (s.underline) deco.push("underline");
  if (s.strikethrough) deco.push("line-through");
  if (deco.length) css.push(`text-decoration:${deco.join(" ")}`);
  return css.join(";");
}

/** The name of an object that only another program can read, such as a formula of MathType. */
const nameOf = (e: MathEquation): string | undefined => (e.object ? mathToPlainText(e.root) : undefined);

function runToHtml(run: Run, c: Copied): string {
  const s = run.style;
  // Soft line breaks ("\v") become <br> inside the span, and Word has a way to write tabs.
  const inner = s.equation && !s.equation.object ? serializeMathml(s.equation) : escapeHtml(s.equation ? nameOf(s.equation)! : run.text).replace(/\v/g, "<br>").replace(/\t/g, '<span style="mso-tab-count:1">&nbsp;&nbsp; </span>');
  const field = s.fieldId !== undefined ? c.doc.fields?.[s.fieldId] : undefined;
  const lives = field && (field.spec || (isAddinField(field) && (field.kind === "builtin" || c.whole.has(field.id))));
  const span = `<span${attribute("style", charCss(s))}${attribute("data-cw-field", lives ? `${field.id}|${field.instruction}` : undefined)}${sourcesAttribute(s.fieldId, c)}>${inner}</span>`;
  const note = c.reading.noteOf(run);
  if (note) {
    c.notes.add(note);
    return noteMark(note, "ref", span);
  }
  const link = safeLink(s.link);
  return link ? `<a${attribute("href", link)}>${span}</a>` : span;
}
function innerHtml(p: Paragraph, c: Copied): string {
  const shown = shownRuns(p.runs);
  if (shown.length < p.runs.length) c.hidden = true;
  // Word leaves out a blank after a formula, unless it is written like this.
  return shown.map((r) => runToHtml(r, c)).join("").replace(/(<\/math>(?:<[^>]*>)*) /g, "$1&#32;");
}

// Notes, in the way that Word writes them and takes them for notes. Elsewhere they are numbers
// that lead to the note at the end, and back.

const noteName = ({ kind, label }: Note): string => (kind === "footnote" ? `ftn${label}` : `edn${label.slice(1)}`);

/** The number of a note: in the text ("ref"), or at the note itself. */
function noteMark(note: Note, at: "ref" | "", number: string): string {
  const [name, id] = [noteName(note), noteName(note).slice(3)];
  const [here, there] = at ? [`_${name.slice(0, 3)}ref${id}`, `_${name}`] : [`_${name}`, `_${name.slice(0, 3)}ref${id}`];
  return `<a style="mso-${note.kind}-id:${name};text-decoration:none" href="#${there}" name="${here}">${number}</a>`;
}

function notesToHtml(c: Copied): string {
  return (["footnote", "endnote"] as const)
    .map((kind) => {
      const notes = c.reading.notes.filter((n) => n.kind === kind && c.notes.has(n));
      if (notes.length === 0) return "";
      const all = notes.map((n) => {
        const mark = `${noteMark(n, "", `<sup>${noteName(n).slice(3)}</sup>`)} `;
        return `<div style="mso-element:${kind}" id="${noteName(n)}">${blocksToHtml(n.paragraphs, c, mark)}</div>`;
      });
      // Word has a line of its own there.
      return `<div style="mso-element:${kind}-list"><![if !supportFootnotes]><hr align="left" size="1" width="33%"><![endif]>${all.join("")}</div>`;
    })
    .join("");
}

// Lengths in points, which pasteHtml.ts takes as the spacing of a printed page, and which Word
// doesn't round down as it does the pixels of a line.
const pt = (px: number): string => `${Math.round(px * 75) / 100}pt`;
const paraCss = (s: ParaStyle): string =>
  `text-align:${s.align};line-height:${s.lineHeight};margin-top:${pt(s.spaceBeforePx)};margin-bottom:${pt(s.spaceAfterPx)}` +
  (s.list ? "" : `;margin-left:${pt(s.indentLeftPx)};text-indent:${pt(s.indentFirstLinePx)}`);

// --- a range of the document ------------------------------------------------

const LIST_TYPES: Partial<Record<ListNumberFormat, string>> = { lowerLetter: "a", upperLetter: "A", lowerRoman: "i", upperRoman: "I" };

/** Whether a web page can have such a list: with bullets, or numbers and a full stop. */
const isPlainList = (def: ListDefinition): boolean => def.levels.every((l, i) => l.format === "bullet" || l.text === `%${i + 1}.`);

/** A list as Word describes it, which is the only way to say that a heading has a number, or
 *  that an item has "1.1" or "a)". */
interface Numbering {
  def: ListDefinition;
  /** Of each level the number that its first item has, and the last one that was given. */
  starts: number[];
  last: number[];
}
const WORD_FORMATS: Partial<Record<ListNumberFormat, string>> = { bullet: "bullet", lowerLetter: "alpha-lower", upperLetter: "alpha-upper", lowerRoman: "roman-lower", upperRoman: "roman-upper" };

/** The list that counts on to this item, or a new one that begins there: what is between them
 *  need not be copied. */
function numberingOf({ def, level, numbers }: Marker, { numbering }: Copied): number {
  let i = numbering.map((n) => n.def).lastIndexOf(def);
  const list = numbering[i];
  const next = (k: number): number | undefined => (list?.last[k] === undefined ? list?.starts[k] : list.last[k] + (k === level ? 1 : 0));
  if (!list || numbers.some((n, k) => (next(k) ?? n) !== n)) i = numbering.push({ def, starts: [], last: [] }) - 1;
  numbers.forEach((n, k) => (numbering[i]!.starts[k] ??= n));
  numbering[i]!.last = numbers;
  return i;
}
const indentCss = (p: ParaStyle | undefined, l: ListLevel | undefined): string => `margin-left:${pt((p?.indentLeftPx ?? 0) + (l?.indentLeftPx ?? 0))};text-indent:${pt(-(l?.hangingPx ?? 0))}`;

function numberingCss({ numbering }: Copied): string {
  const rules = numbering.flatMap(({ def, starts }, i) => [
    `@list l${i}{mso-list-id:${i + 1}}`,
    ...starts.map((start, k) => {
      const level = def.levels[Math.min(k, def.levels.length - 1)]!;
      const text = (level.format === "bullet" ? markerText(def, k, []) : markerPattern(level)).replace(/[^\w%]/g, (c) => `\\${c.charCodeAt(0).toString(16).padStart(4, "0")}`);
      return `@list l${i}:level${k + 1}{mso-level-number-format:${WORD_FORMATS[level.format] ?? "arabic"};mso-level-start-at:${start};mso-level-text:"${text}";${indentCss(undefined, level)}}`;
    }),
  ]);
  return rules.length > 0 ? `<style>${rules.join("")}</style>` : "";
}

/** `mark` is put before the text of the first paragraph. */
function blocksToHtml(blocks: Block[], c: Copied, mark = ""): string {
  const { doc } = c;
  const out: string[] = [];
  let sources: CustomBlock | undefined;
  let open: { listId: string; tags: { tag: string; item: boolean }[] } | null = null;
  const closeTo = (depth: number): void => {
    while (open && open.tags.length > depth) {
      const { tag, item } = open.tags.pop()!;
      out.push(`${item ? "</li>" : ""}</${tag}>`);
    }
    if (depth === 0) open = null;
  };
  for (const b of blocks) {
    if (b.kind === "paragraph" && isHiddenParagraph(b)) continue;
    const entryOf = c.lists.get(b.id);
    if (entryOf !== sources) {
      closeTo(0);
      out.push(`${sources ? "</div>" : ""}${entryOf ? `<div${attribute("data-cw-bibliography", JSON.stringify(entryOf.data))}>` : ""}`);
      sources = entryOf;
    }
    const heading = b.kind === "paragraph" ? c.headingLevel(b.style.namedStyle) : null;
    const item = c.reading.markers.get(b.id);
    const plain = item && !heading && isPlainList(item.def) ? item : undefined;
    if (!plain || (open && open.listId !== plain.listId)) closeTo(0);
    if (b.kind === "table") {
      out.push(tableToHtml(b, wholeOf(b), c));
    } else if (b.kind === "image") {
      const media = b.mediaId ? mediaStore().get(b.mediaId) : undefined;
      if (media) out.push(`<img${attribute("src", `data:${media.mime};base64,${bytesToBase64(media.bytes)}`)}${attribute("width", `${b.widthPx}`)}${attribute("height", `${b.heightPx}`)}${attribute("alt", b.alt ?? "")}>`);
    }
    else if (b.kind === "equation") out.push(`<p${attribute("style", `text-align:${b.align ?? "center"}`)}>${serializeMathml({ ...b.equation, display: true })}</p>`);
    if (b.kind !== "paragraph") continue;
    const inner = mark + innerHtml(b, c);
    mark = "";
    const kept = targetsAttribute(b, c);
    if (plain) {
      const { level, number, def } = plain;
      open ??= { listId: plain.listId, tags: [] };
      closeTo(level + 1);
      if (open.tags[level]?.item) out.push("</li>");
      while (open.tags.length <= level) {
        const { format } = def.levels[Math.min(open.tags.length, def.levels.length - 1)]!;
        const tag = format === "bullet" ? "ul" : "ol";
        const start = tag === "ol" && open.tags.length === level && number !== 1 ? ` start="${number}"` : "";
        out.push(`<${tag}${attribute("type", LIST_TYPES[format])}${start}>`);
        open.tags.push({ tag, item: false });
      }
      open.tags[level]!.item = true;
      out.push(`<li${attribute("style", paraCss(b.style))}${kept}>${inner}`);
      continue;
    }
    let [css, number] = [paraCss(b.style), ""];
    if (item) css += `;${indentCss(b.style, item.def.levels[Math.min(item.level, item.def.levels.length - 1)])}`;
    if (item?.text) {
      const i = numberingOf(item, c);
      css += `;mso-list:l${i} level${item.level + 1} lfo${i + 1}`;
      number = `<span${attribute("style", `mso-list:Ignore;${charCss((b.runs[0] ?? { style: DEFAULT_CHAR_STYLE }).style)}`)}>${escapeHtml(item.text)}&nbsp;&nbsp;</span>`;
    }
    if (heading) out.push(`<h${Math.min(6, heading)}${attribute("style", css)}${kept}>${number}${inner}</h${Math.min(6, heading)}>`);
    else if (b.style.borders?.bottom && textOfRuns(b.runs) === "") out.push("<hr>");
    else out.push(`<p${attribute("class", headingLevelOf(doc, b.style.namedStyle) === 0 ? "MsoTitle" : item ? "MsoListParagraph" : undefined)}${attribute("style", css)}${kept}>${number}${inner || "<br>"}</p>`);
  }
  closeTo(0);
  if (sources) out.push("</div>");
  return out.join("");
}

function blocksToText(blocks: Block[], c: Copied): string {
  return blocks
    .flatMap((b): string[] => {
      if (b.kind === "table") return [tableToText(b, wholeOf(b), c)];
      if (b.kind === "equation") return [mathToLatex(b.equation.root)];
      if (b.kind !== "paragraph" || isHiddenParagraph(b)) return [];
      const item = c.reading.markers.get(b.id);
      return [`${item?.text ? `${"  ".repeat(item.level)}${item.text} ` : ""}${lineOf(b, c)}`];
    })
    .join("\n");
}
function lineOf(p: Paragraph, c: Copied): string {
  return shownRuns(p.runs)
    .map((r) => {
      const note = c.reading.noteOf(r);
      if (note) c.notes.add(note);
      const { equation } = r.style;
      return note ? `[${note.label}]` : equation ? nameOf(equation) ?? mathToLatex(equation.root) : r.text.replace(/\v/g, "\n");
    })
    .join("");
}

/** Both flavors, with the notes at the end. */
function flavors(html: string, text: string, c: Copied): Flavors {
  const notes = notesToHtml(c);
  const lines = c.reading.notes.filter((n) => c.notes.has(n)).map((n) => `[${n.label}] ${blocksToText(n.paragraphs, c)}`);
  return { html: numberingCss(c) + html + notes, text: [text, ...(lines.length > 0 ? ["", ...lines] : [])].join("\n"), ...(c.hidden ? { hidden: true } : {}) };
}

/** The clipboard flavors of what is selected, as it reads. `paras` is the story's paragraph
 *  list; the places are in the model. */
export function rangeToClipboard(model: Document, paras: Paragraph[], from: DocPosition, to: DocPosition, pages?: ReadonlyMap<string, string>, show?: ShowToken, all = false): Flavors {
  const { doc: reads, ranges, entries } = displayDocument(model);
  const { doc, ranges: tokens } = show ? withTokensShown(reads, (p, t) => show(t, p.id)) : { doc: reads, ranges: undefined };
  if (doc !== model) {
    const now = new Map(paragraphsOf(doc).map((p) => [p.id, p]));
    paras = paras.map((p) => now.get(p.id) ?? p);
    [from, to] = [from, to].map((at) => ({ ...at, offset: toShownOffset(tokens?.get(at.blockId), toShownOffset(ranges.get(at.blockId), at.offset)) })) as [DocPosition, DocPosition];
  }
  // A selection that goes on into the notes has all the text up to them, and they come with it.
  const notes = read(doc).notes.flatMap((n) => n.paragraphs);
  const stories = [doc.blocks, ...BAND_CONTAINERS.map((where) => containerBlocks(doc, where))];
  const whole = stories.find((blocks) => blocks.some((b) => hasPlace(b, from)));
  const story = whole ?? (notes.some((b) => hasPlace(b, from)) ? notes : paras);
  const blocks = all && whole ? whole : between(story, from, story.some((b) => hasPlace(b, to)) ? to : null);
  const lists = new Map([...entries].flatMap(([id, list]) => model.blocks.filter((x): x is CustomBlock => x.id === list && x.kind === "custom").map((x) => [id, x] as const)));
  const c = copied(doc, blocks, story, from, lists);
  const [only] = blocks;
  if (from.blockId === to.blockId && blocks.length === 1 && only?.kind === "paragraph") {
    return flavors(`<p${attribute("style", paraCss(only.style))}${targetsAttribute(only, c)}>${innerHtml(only, c)}</p>`, lineOf(only, c), c); // a piece of a line
  }
  const shown = blocks.map((b) => {
    const page = pages?.get(b.id);
    return page !== undefined && b.kind === "paragraph" ? { ...b, runs: [...b.runs, { text: `\t${page}`, style: b.runs[0]!.style }] } : b;
  });
  return flavors(blocksToHtml(shown, c), blocksToText(shown, c), c);
}

// --- rectangular table-cell selection --------------------------------------
// A whole-cell / multi-cell copy serializes to an HTML <table> (so paste into
// Word / Google Docs / Sheets keeps the grid) plus tab-separated plain text
// (rows on their own line — the de-facto format spreadsheets parse into cells).

const wholeOf = (t: TableBlock): GridRect => ({ r0: 0, c0: 0, r1: t.rows.length - 1, c1: buildTableGrid(t).cols - 1 });

/** The cells of a rectangle, which are whole merged cells: each at the place where it begins,
 *  and null where it goes on. Undefined where the table has no cell. */
function cellsIn(table: TableBlock, rect: GridRect): (GridSlot | null | undefined)[][] {
  const grid = buildTableGrid(table);
  const { r0, c0, r1, c1 } = normalizeRect(grid, rect);
  return grid.slots.slice(r0, r1 + 1).map((row, i) =>
    Array.from({ length: c1 - c0 + 1 }, (_, k) => {
      const s = row[c0 + k];
      return s && (s.originRow !== r0 + i || s.originCol !== c0 + k) ? null : s;
    }),
  );
}


function tableToHtml(source: TableBlock, rect: GridRect, c: Copied): string {
  const table = withTableLines(source);
  const { r0, c0, c1 } = normalizeRect(buildTableGrid(table), rect);
  const widths = c.widths.get(table.id);
  const wide = (from: number, to: number): string[] => (widths ? [`width:${pt(widths.slice(from, to).reduce((a, b) => a + b, 0))}`] : []);
  const cell = (s: GridSlot | undefined): string => {
    if (!s) return "<td></td>";
    const span = (name: string, n: number): string => attribute(name, n > 1 ? `${n}` : undefined);
    // A cell that says nothing of its lines has none; said, or the program that pastes may add some.
    const { margin = DEFAULT_CELL_MARGIN, borders = {} } = s.cell;
    const padding = (["top", "right", "bottom", "left"] as const).map((side) => pt(margin[side])).join(" ");
    const css = ["vertical-align:top", ...cellCss({ ...s.cell, borders }, pt), `padding:${padding}`, ...wide(s.originCol, s.originCol + s.colSpan)];
    return `<td${span("colspan", s.colSpan)}${span("rowspan", s.rowSpan)}${attribute("style", css.join(";"))}>${blocksToHtml(s.cell.blocks, c)}</td>`;
  };
  const rows = cellsIn(table, rect).map((row, i) => {
    const height = table.rows[r0 + i]!.props?.height;
    const css = height && `height:${pt(height.value)};mso-height-rule:${height.rule === "exact" ? "exactly" : "at-least"}`;
    return `<tr${attribute("style", css)}>${row.flatMap((s) => (s === null ? [] : [cell(s)])).join("")}</tr>`;
  });
  const cols = widths?.slice(c0, c1 + 1).map((_, i) => `<col style="${wide(c0 + i, c0 + i + 1).join("")}">`) ?? [];
  const css = ["border-collapse:collapse", ...wide(c0, c1 + 1), ...(table.indentPx ? [`margin-left:${pt(table.indentPx)}`] : [])];
  const html = `<table${table.bidiVisual ? ' dir="rtl"' : ""} style="${css.join(";")}">${cols.join("")}${rows.join("")}</table>`;
  return table.align && table.align !== "left" ? `<div${attribute("align", table.align)}>${html}</div>` : html;
}

/** A line for each row, also of a cell with several paragraphs, and a tab for each column. */
const tableToText = (table: TableBlock, rect: GridRect, c: Copied): string =>
  cellsIn(table, rect).map((row) => row.map((s) => (s ? blocksToText(s.cell.blocks, c).replace(/\n/g, " ").trim() : "")).join("\t")).join("\n");

/** The clipboard flavors of a rectangle of a table. `doc` is the document that it is in, as
 *  it reads. */
export function tableRectToClipboard(table: TableBlock, rect: GridRect, doc: Document): Flavors {
  const cells = cellsIn(table, rect).flatMap((row) => row.flatMap((s) => (s ? s.cell.blocks : [])));
  const c = copied(doc, cells);
  return flavors(tableToHtml(table, rect, c), tableToText(table, rect, c), c);
}
