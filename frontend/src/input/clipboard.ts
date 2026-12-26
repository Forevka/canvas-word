// Clipboard bridge.
// Copy/cut: serialize the selected model fragment to text/html + text/plain —
// the HTML flavor is what makes paste into real Word / Google Docs keep styles.
// Paste is in pasteHtml.ts.

import type { Block, Document, GridRect, ListNumberFormat, ParaStyle, Paragraph, Run, TableBlock } from "@cw/shared";
import type { DocPosition } from "@cw/shared";
import { buildTableGrid, bytesToBase64, containerBlocks, containerOf, normalizeRect, sliceRuns } from "@cw/shared";
import { textOfRuns } from "@cw/shared";
import { headingLevelOf } from "../a11y/mirror";
import { mediaStore } from "../media/store";

export interface FragmentBlock {
  runs: Run[];
  style: ParaStyle;
}

export interface DocFragment {
  blocks: FragmentBlock[];
  /** True for a partial single paragraph (inline paste, no paragraph breaks). */
  inline: boolean;
}

// ---------------------------------------------------------------------------
// Extraction

/** `paras` is the story's paragraph list (body incl. cells, or one band). */
export function extractFragment(paras: Paragraph[], from: DocPosition, to: DocPosition): DocFragment {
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

// ---------------------------------------------------------------------------
// Serialization (export)

const escapeHtml = (s: string): string =>
  s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

const escapeAttr = (s: string): string => escapeHtml(s).replace(/"/g, "&quot;");

function runToHtml(run: Run): string {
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
  const span = `<span style="${css.join(";")}">${inner}</span>`;
  return s.link ? `<a href="${escapeAttr(s.link)}">${span}</a>` : span;
}

// Lengths in points, which pasteHtml.ts takes as the spacing of a printed page.
const pt = (px: number): string => `${Math.round(px * 7.5) / 10}pt`;
const paraCss = (s: ParaStyle): string =>
  `text-align:${s.align};line-height:${s.lineHeight};margin-top:${pt(s.spaceBeforePx)};margin-bottom:${pt(s.spaceAfterPx)}` +
  (s.list ? "" : `;margin-left:${pt(s.indentLeftPx)};text-indent:${pt(s.indentFirstLinePx)}`);

export function fragmentToHtml(fragment: DocFragment): string {
  const paras = fragment.blocks.map((b) => {
    return `<p style="${paraCss(b.style)}">${b.runs.map(runToHtml).join("")}</p>`;
  });
  return paras.join("");
}

export function fragmentToPlainText(fragment: DocFragment): string {
  // Soft breaks ("\v") read as newlines in plain text.
  return fragment.blocks.map((b) => textOfRuns(b.runs).replace(/\v/g, "\n")).join("\n");
}

// --- a range of the document ------------------------------------------------

const LIST_TYPES: Partial<Record<ListNumberFormat, string>> = { lowerLetter: "a", upperLetter: "A", lowerRoman: "i", upperRoman: "I" };

function blocksToHtml(doc: Document, blocks: Block[]): string {
  const out: string[] = [];
  let open: { listId: string; tags: string[] } | null = null;
  const closeTo = (depth: number): void => {
    while (open && open.tags.length > depth) out.push(`</li></${open.tags.pop()!}>`);
    if (depth === 0) open = null;
  };
  for (const b of blocks) {
    const list = b.kind === "paragraph" ? b.style.list : undefined;
    if (!list || (open && open.listId !== list.listId)) closeTo(0);
    if (b.kind === "table") {
      out.push(tableRectToClipboard(b, { r0: 0, c0: 0, r1: b.rows.length - 1, c1: buildTableGrid(b).cols - 1 }).html);
    } else if (b.kind === "image") {
      const media = b.mediaId ? mediaStore().get(b.mediaId) : undefined;
      if (media) out.push(`<img src="data:${media.mime};base64,${bytesToBase64(media.bytes)}" width="${b.widthPx}" height="${b.heightPx}" alt="${escapeAttr(b.alt ?? "")}">`);
    }
    if (b.kind !== "paragraph") continue;
    const inner = b.runs.map(runToHtml).join("");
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
      out.push(`<li style="${paraCss(b.style)}">${inner}`);
      continue;
    }
    const heading = headingLevelOf(doc, b.style.namedStyle);
    const css = paraCss(b.style);
    if (heading) out.push(`<h${Math.min(6, heading)} style="${css}">${inner}</h${Math.min(6, heading)}>`);
    else if (b.style.borders?.bottom && textOfRuns(b.runs) === "") out.push("<hr>");
    else out.push(`<p${heading === 0 ? ' class="MsoTitle"' : ""} style="${css}">${inner || "<br>"}</p>`);
  }
  closeTo(0);
  return out.join("");
}

/** The clipboard flavors of what is selected. `paras` is the story's paragraph list. */
export function rangeToClipboard(doc: Document, paras: Paragraph[], from: DocPosition, to: DocPosition): { html: string; text: string } {
  const fragment = extractFragment(paras, from, to);
  const [a, b] = [containerOf(doc, from.blockId), containerOf(doc, to.blockId)];
  if (fragment.inline || !a || !b || a.where !== b.where || a.index >= b.index) return { html: fragmentToHtml(fragment), text: fragmentToPlainText(fragment) };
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
  return { html: blocksToHtml(doc, blocks), text: text.join("\n") };
}

// --- rectangular table-cell selection --------------------------------------
// A whole-cell / multi-cell copy serializes to an HTML <table> (so paste into
// Word / Google Docs / Sheets keeps the grid) plus tab-separated plain text
// (rows on their own line — the de-facto format spreadsheets parse into cells).

const cellParas = (blocks: Block[]): FragmentBlock[] =>
  blocks.filter((b): b is Paragraph => b.kind === "paragraph").map((p) => ({ runs: p.runs, style: p.style }));

function cellToHtml(blocks: Block[]): string {
  return fragmentToHtml({ blocks: cellParas(blocks), inline: false });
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
 *  rectangle; it is normalized to whole merged cells here. */
export function tableRectToClipboard(table: TableBlock, rect: GridRect): { html: string; text: string } {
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
        tds.push(`<td${cspan}${rspan}>${cellToHtml(s.cell.blocks)}</td>`);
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
