// Clipboard bridge.
// Copy/cut: serialize the selected model fragment to text/html + text/plain —
// the HTML flavor is what makes paste into real Word / Google Docs keep styles.
// Paste is in pasteHtml.ts.

import type { Block, BookmarkRange, CustomBlock, Document, GridRect, ListNumberFormat, ParaStyle, Paragraph, ReviewLayer, Run, TableBlock } from "@cw/shared";
import type { DocPosition } from "@cw/shared";
import { bakeSuggestions, bandParagraphIds, blockById, buildTableGrid, bytesToBase64, citationItems, containerBlocks, containerOf, displayDocument, isAddinField, isCollapsed, isHiddenBookmark, isHiddenParagraph, normalizeRect, paragraphsOf, shapeTextParagraphIds, sliceRuns, sourcesOf, toShownOffset } from "@cw/shared";
import { textOfRuns } from "@cw/shared";
import { headingLevelOf } from "../a11y/mirror";
import { findTableById } from "../editor/commands";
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

/** The clipboard flavors of the text between two places. */
export function copyRange(model: Document, review: ReviewLayer, start: DocPosition, end: DocPosition): { html: string; text: string } {
  const made = bakeSuggestions(model, review, "accept");
  let [doc, from, to] = [made.doc, made.mapPosition(start), made.mapPosition(end)];
  if (isCollapsed({ anchor: from, focus: to })) [doc, from, to] = [model, start, end]; // only struck words are selected, so they are meant
  // A selection in the body passes over text boxes, headers and footers.
  const [boxes, bands] = [shapeTextParagraphIds(doc), bandParagraphIds(doc)];
  const paras = paragraphsOf(doc).filter((p) => boxes.has(p.id) === boxes.has(from.blockId) && bands.has(p.id) === bands.has(from.blockId) && !isHiddenParagraph(p));
  return rangeToClipboard(doc, paras, from, to);
}

/** The clipboard flavors of a rectangle of cells. */
export function copyCells(model: Document, review: ReviewLayer, tableId: string, rect: GridRect): { html: string; text: string } | null {
  const { doc } = displayDocument(bakeSuggestions(model, review, "accept").doc);
  const found = findTableById(doc, tableId);
  return found && tableRectToClipboard(found.table, rect, doc);
}

// ---------------------------------------------------------------------------
// Extraction

/** `paras` is the story's paragraph list (body incl. cells, or one band). */
function extractFragment(paras: Paragraph[], from: DocPosition, to: DocPosition): DocFragment {
  const blocks = paras;
  const fi = paras.findIndex((b) => b.id === from.blockId);
  const ti = paras.findIndex((b) => b.id === to.blockId);
  const out: FragmentBlock[] = [];
  for (let i = fi; i <= ti; i++) {
    const block = blocks[i]!;
    const len = textOfRuns(block.runs).length;
    const start = i === fi ? from.offset : 0;
    const end = i === ti ? to.offset : len;
    out.push({
      runs: sliceRuns(block.runs, start, end),
      style: { ...block.style },
    });
  }
  return { blocks: out, inline: out.length === 1 };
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

/** The hidden bookmarks that are all in this part of a paragraph, counted from its start. */
function targetsIn(doc: Document, blockId: string, from: number, to: number): PasteTarget[] {
  const length = textOfRuns(blockById(doc, blockId)?.runs ?? []).length;
  return (hiddenBookmarks(doc).get(blockId) ?? []).flatMap(([name, r]) => {
    const [start, end] = r.whole ? [0, length] : [r.start.offset, r.end.offset];
    return start >= from && end <= to && end > start ? [{ name, start: start - from, end: end - from, ...(r.whole ? { whole: true as const } : {}) }] : [];
  });
}

// ---------------------------------------------------------------------------
// Serialization (export)

const escapeHtml = (s: string): string =>
  s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

const attribute = (name: string, value: string | undefined): string =>
  value === undefined ? "" : ` ${name}="${escapeHtml(value).replace(/"/g, "&quot;")}"`;

/** What keeps captions, cross-references and citations alive when they are put down elsewhere:
 *  the fields, what a cross-reference points at, and the sources of citations, each with the
 *  first that cites it. */
interface Fields {
  doc: Document | undefined;
  given: Set<string>;
  /** Of the lists of sources that other programs made, those that all of is there. */
  whole: ReadonlySet<string>;
}
function fieldsOf(doc: Document | undefined, copied: readonly { runs: readonly Run[] }[] = []): Fields {
  const lengths = (paras: readonly { runs: readonly Run[] }[]): Map<string, number> => {
    const out = new Map<string, number>();
    for (const { style, text } of paras.flatMap((p) => p.runs)) {
      const def = style.fieldId !== undefined ? doc?.fields?.[style.fieldId] : undefined;
      if (def?.kind === "custom" && isAddinField(def)) out.set(def.id, (out.get(def.id) ?? 0) + text.length);
    }
    return out;
  };
  const here = lengths(copied);
  const all = here.size > 0 ? lengths(paragraphsOf(doc!)) : here;
  return { doc, given: new Set(), whole: new Set([...here].filter(([id, n]) => n === all.get(id)).map(([id]) => id)) };
}
function sourcesAttribute(fieldId: string | undefined, { doc, given }: Fields): string {
  const tags = (doc && citationItems(doc, fieldId))?.map((it) => it.tag).filter((t) => sourcesOf(doc!).has(t) && !given.has(t)) ?? [];
  if (tags.length === 0) return "";
  tags.forEach((t) => given.add(t));
  return attribute("data-cw-sources", JSON.stringify([...new Set(tags)].map((t) => sourcesOf(doc!).get(t))));
}
const targetsAttribute = (targets: PasteTarget[] | undefined): string => attribute("data-cw-targets", targets?.length ? JSON.stringify(targets) : undefined);

function runToHtml(run: Run, fields: Fields): string {
  const s = run.style;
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
  // Soft line breaks ("\v") become <br> inside the span.
  const inner = run.text.split("\v").map(escapeHtml).join("<br>");
  const field = s.fieldId !== undefined ? fields.doc?.fields?.[s.fieldId] : undefined;
  const lives = field && (field.spec || (isAddinField(field) && (field.kind === "builtin" || fields.whole.has(field.id))));
  const span = `<span style="${css.join(";")}"${attribute("data-cw-field", lives ? `${field.id}|${field.instruction}` : undefined)}${sourcesAttribute(s.fieldId, fields)}>${inner}</span>`;
  return s.link ? `<a${attribute("href", s.link)}>${span}</a>` : span;
}

// Lengths in points, which pasteHtml.ts takes as the spacing of a printed page.
const pt = (px: number): string => `${Math.round(px * 7.5) / 10}pt`;
const paraCss = (s: ParaStyle): string =>
  `text-align:${s.align};line-height:${s.lineHeight};margin-top:${pt(s.spaceBeforePx)};margin-bottom:${pt(s.spaceAfterPx)}` +
  (s.list ? "" : `;margin-left:${pt(s.indentLeftPx)};text-indent:${pt(s.indentFirstLinePx)}`);

function fragmentToHtml(fragment: DocFragment, doc?: Document): string {
  const fields = fieldsOf(doc, fragment.blocks);
  const paras = fragment.blocks.map((b) => {
    return `<p style="${paraCss(b.style)}"${targetsAttribute(b.targets)}>${b.runs.map((r) => runToHtml(r, fields)).join("")}</p>`;
  });
  return paras.join("");
}

function fragmentToPlainText(fragment: DocFragment): string {
  // Soft breaks ("\v") read as newlines in plain text.
  return fragment.blocks.map((b) => textOfRuns(b.runs).replace(/\v/g, "\n")).join("\n");
}

// --- a range of the document ------------------------------------------------

const LIST_TYPES: Partial<Record<ListNumberFormat, string>> = { lowerLetter: "a", upperLetter: "A", lowerRoman: "i", upperRoman: "I" };

/** `lists` has the lists of sources that `blocks` have the entries of. */
function blocksToHtml(doc: Document, blocks: Block[], targets: ReadonlyMap<string, PasteTarget[]>, lists: ReadonlyMap<string, CustomBlock>): string {
  const out: string[] = [];
  const fields = fieldsOf(doc, blocks.filter((b) => b.kind === "paragraph"));
  let sources: CustomBlock | undefined;
  let open: { listId: string; tags: string[] } | null = null;
  const closeTo = (depth: number): void => {
    while (open && open.tags.length > depth) out.push(`</li></${open.tags.pop()!}>`);
    if (depth === 0) open = null;
  };
  for (const b of blocks) {
    const entryOf = lists.get(b.id);
    if (entryOf !== sources) {
      closeTo(0);
      out.push(`${sources ? "</div>" : ""}${entryOf ? `<div${attribute("data-cw-bibliography", JSON.stringify(entryOf.data))}>` : ""}`);
      sources = entryOf;
    }
    const list = b.kind === "paragraph" ? b.style.list : undefined;
    if (!list || (open && open.listId !== list.listId)) closeTo(0);
    if (b.kind === "table") {
      out.push(tableRectToClipboard(b, { r0: 0, c0: 0, r1: b.rows.length - 1, c1: buildTableGrid(b).cols - 1 }, doc).html);
    } else if (b.kind === "image") {
      const media = b.mediaId ? mediaStore().get(b.mediaId) : undefined;
      if (media) out.push(`<img src="data:${media.mime};base64,${bytesToBase64(media.bytes)}" width="${b.widthPx}" height="${b.heightPx}"${attribute("alt", b.alt ?? "")}>`);
    }
    if (b.kind !== "paragraph") continue;
    const inner = b.runs.map((r) => runToHtml(r, fields)).join("");
    const kept = targetsAttribute(targets.get(b.id));
    if (list) {
      const level = doc.lists?.[list.listId]?.levels[list.level];
      open ??= { listId: list.listId, tags: [] };
      if (open.tags.length > list.level) {
        closeTo(list.level + 1);
        out.push("</li>");
      }
      while (open.tags.length <= list.level) {
        const type = level && LIST_TYPES[level.format];
        const tag = level?.format === "bullet" ? "ul" : "ol";
        out.push(`<${tag}${type ? ` type="${type}"` : ""}>${open.tags.length < list.level ? "<li>" : ""}`);
        open.tags.push(tag);
      }
      out.push(`<li style="${paraCss(b.style)}"${kept}>${inner}`);
      continue;
    }
    const heading = headingLevelOf(doc, b.style.namedStyle);
    const css = paraCss(b.style);
    if (heading) out.push(`<h${Math.min(6, heading)} style="${css}"${kept}>${inner}</h${Math.min(6, heading)}>`);
    else if (b.style.borders?.bottom && textOfRuns(b.runs) === "") out.push("<hr>");
    else out.push(`<p${heading === 0 ? ' class="MsoTitle"' : ""} style="${css}"${kept}>${inner || "<br>"}</p>`);
  }
  closeTo(0);
  if (sources) out.push("</div>");
  return out.join("");
}

/** The clipboard flavors of what is selected, as it reads. `paras` is the story's paragraph
 *  list; the places are in the model. */
export function rangeToClipboard(model: Document, paras: Paragraph[], from: DocPosition, to: DocPosition): { html: string; text: string } {
  const { doc, ranges, entries } = displayDocument(model);
  if (doc !== model) {
    const now = new Map(paragraphsOf(doc).map((p) => [p.id, p]));
    paras = paras.map((p) => now.get(p.id) ?? p);
    [from, to] = [from, to].map((at) => ({ ...at, offset: toShownOffset(ranges.get(at.blockId), at.offset) })) as [DocPosition, DocPosition];
  }
  const fragment = extractFragment(paras, from, to);
  const first = paras.findIndex((p) => p.id === from.blockId);
  const targets = new Map<string, PasteTarget[]>();
  fragment.blocks.forEach((b, i) => {
    const { id } = paras[first + i]!;
    const start = i === 0 ? from.offset : 0;
    b.targets = targetsIn(doc, id, start, start + textOfRuns(b.runs).length);
    targets.set(id, b.targets);
  });
  const [a, b] = [containerOf(doc, from.blockId), containerOf(doc, to.blockId)];
  if (fragment.inline || !a || !b || a.where !== b.where || a.index >= b.index) return { html: fragmentToHtml(fragment, doc), text: fragmentToPlainText(fragment) };
  const blocks = containerBlocks(doc, a.where).slice(a.index, b.index + 1).map((block, i, all): Block => {
    if (block.kind !== "paragraph" || (i > 0 && i < all.length - 1)) return block;
    const [start, end] = i === 0 ? [from.offset, textOfRuns(block.runs).length] : [0, to.offset];
    return { ...block, runs: sliceRuns(block.runs, start, end) };
  });
  const text = blocks.flatMap((block) => {
    if (block.kind === "paragraph") return [textOfRuns(block.runs).replace(/\v/g, "\n")];
    if (block.kind !== "table") return [];
    return [tableRectToClipboard(block, { r0: 0, c0: 0, r1: block.rows.length - 1, c1: buildTableGrid(block).cols - 1 }).text];
  });
  const lists = new Map([...entries].flatMap(([id, list]) => model.blocks.filter((x): x is CustomBlock => x.id === list && x.kind === "custom").map((x) => [id, x] as const)));
  return { html: blocksToHtml(doc, blocks, targets, lists), text: text.join("\n") };
}

// --- rectangular table-cell selection --------------------------------------
// A whole-cell / multi-cell copy serializes to an HTML <table> (so paste into
// Word / Google Docs / Sheets keeps the grid) plus tab-separated plain text
// (rows on their own line — the de-facto format spreadsheets parse into cells).

const cellParas = (blocks: Block[]): Paragraph[] => blocks.filter((b): b is Paragraph => b.kind === "paragraph");

function cellToHtml(blocks: Block[], doc: Document | undefined): string {
  const paras = cellParas(blocks).map((p) => ({ ...p, targets: doc && targetsIn(doc, p.id, 0, Infinity) }) as FragmentBlock);
  return fragmentToHtml({ blocks: paras, inline: false }, doc);
}

function cellToPlainText(blocks: Block[]): string {
  // Multiple paragraphs in one cell collapse to spaces so each table row stays a
  // single tab-delimited line (keeps columns aligned when pasted into a sheet).
  return cellParas(blocks)
    .map((b) => textOfRuns(b.runs).replace(/\v/g, " "))
    .join(" ")
    .trim();
}

/** Serialize a (possibly merged-cell-spanning) grid rectangle of a table to the
 *  text/html + text/plain clipboard flavors. `rect` is the raw anchor/focus
 *  rectangle; it is normalized to whole merged cells here. `doc` is the document that the
 *  table is in, as it reads, for its fields and what cross-references point at. */
export function tableRectToClipboard(table: TableBlock, rect: GridRect, doc?: Document): { html: string; text: string } {
  const grid = buildTableGrid(table);
  const r = normalizeRect(grid, rect);
  const trs: string[] = [];
  const lines: string[] = [];
  for (let ri = r.r0; ri <= r.r1; ri++) {
    const tds: string[] = [];
    const cells: string[] = [];
    for (let ci = r.c0; ci <= r.c1; ci++) {
      const s = grid.slots[ri]![ci];
      // Emit each cell once, at its grid origin; continuation slots of a
      // colSpan/rowSpan cell contribute nothing (HTML) / an empty column (text).
      const atOrigin = s !== undefined && s.originRow === ri && s.originCol === ci;
      if (atOrigin) {
        const cspan = s.colSpan > 1 ? ` colspan="${s.colSpan}"` : "";
        const rspan = s.rowSpan > 1 ? ` rowspan="${s.rowSpan}"` : "";
        tds.push(`<td${cspan}${rspan}>${cellToHtml(s.cell.blocks, doc)}</td>`);
        cells.push(cellToPlainText(s.cell.blocks));
      } else if (!s) {
        tds.push("<td></td>"); // ragged hole
        cells.push("");
      } else {
        cells.push(""); // continuation slot: blank column keeps tab alignment
      }
    }
    trs.push(`<tr>${tds.join("")}</tr>`);
    lines.push(cells.join("\t"));
  }
  return { html: `<table>${trs.join("")}</table>`, text: lines.join("\n") };
}
