// Puts what the clipboard held (input/pasteHtml.ts) into the document, as one step.

import {
  applyOp,
  BIBLIOGRAPHY_BLOCK,
  blockById,
  buildTableGrid,
  containerBlocks,
  DEFAULT_BULLET_LIST_ID,
  DEFAULT_CHAR_STYLE,
  DEFAULT_PARA_STYLE,
  defaultListDefinition,
  defaultStylesheet,
  fileAuthor,
  freshId,
  isAddinField,
  isCollapsed,
  itemsOf,
  locateParagraph,
  parseFieldInstruction,
  parseFieldSpec,
  resolveStyle,
  typingStyleAt,
  textOfRuns,
  type Block,
  type CharStyle,
  type Comment,
  type Container,
  type CustomBlock,
  type DocPosition,
  type EquationBlock,
  type Document,
  type GridSlot,
  type ImageBlock,
  type ListDefinition,
  type Op,
  type ParaStyle,
  type Paragraph,
  type ReviewAnchor,
  type ReviewOp,
  type Run,
  type Stylesheet,
  type TableBlock,
  type TableCell,
  type TableGrid,
  type TableRow,
  type UserInfo,
  userDisplayName,
  insertedSpacing,
  withTableLines,
  pageToken,
} from "@cw/shared";
import { struckIn, unstruck } from "../review/struck";
import { DEFAULT_CELL_MARGIN } from "../import/docx/tableWidth";
import { formulaRun, readable, type Pasted, type PastedBlock, type PastedEquation, type PastedImage, type PastedLevel, type PastedRun, type PastedTable, type PastedText } from "../input/pasteHtml";
import { addSourceOps, citationDef } from "./citations";
import { headingStyle, withSelectionDeleted } from "./commands";
import type { Command, EditorState } from "./state";
import { canGo, secondHalf, splitBreakOps } from "./sectionOps";

/** Text without formatting: every line a paragraph that looks like the one at the caret. */
export function plainLines(text: string): PastedText[] {
  return text
    .replace(/\r\n?/g, "\n")
    .replace(/\uFFFC/g, "") // it stands for something that text can't hold
    .split("\n")
    .map((line) => ({ kind: "text", runs: [{ text: line, style: {} }], para: {} }));
}

/** Rows of a spreadsheet that came as text, or null for other text. */
export function plainTable(text: string): PastedTable | null {
  const lines = text.replace(/\r\n?/g, "\n").replace(/\n$/, "").split("\n");
  if (!lines.every((l) => l.includes("\t"))) return null;
  return { kind: "table", rows: lines.map((l) => l.split("\t").map((t) => ({ blocks: plainLines(t) }))) };
}

const imagesIn = (b: PastedBlock): PastedImage[] =>
  b.kind === "image" ? [b] : b.kind === "table" ? b.rows.flatMap((r) => r.flatMap((c) => c.blocks.flatMap(imagesIn))) : [];
export const pastedImages = (p: Pasted): PastedImage[] => p.blocks.flatMap(imagesIn);

const textOf = (b: PastedText): string => b.runs.map((r) => r.text).join("");

/** What a cell keeps for its text when its column gets narrow. */
const MIN_TEXT = 24;

/** A table as lines with tabs, for a place that can't hold one. */
const asLines = (t: PastedTable): PastedText[] =>
  t.rows.map((r) => {
    const [runs, comments]: [PastedText["runs"], NonNullable<PastedText["comments"]>] = [[], []];
    let length = 0;
    const add = (more: PastedText["runs"]): void => more.forEach((run) => (runs.push(run), (length += run.text.length)));
    r.forEach((c, i) => {
      if (i > 0) add([{ text: "\t", style: {} }]);
      readable(c.blocks).forEach((b, k) => {
        if (b.kind !== "text") return;
        if (k > 0) add([{ text: " ", style: {} }]);
        const at = length;
        add(b.runs);
        for (const { key, start, end } of b.comments ?? []) comments.push({ key, start: Math.min(at + start, length), end: Math.min(at + end, length) });
      });
    });
    return { kind: "text", para: {}, runs, ...(comments.length > 0 ? { comments } : {}) };
  });

/** How wide the columns are, from cells that may cover several; null if that leaves one open. */
function columnWidths(grid: TableGrid, width: (s: GridSlot) => number | undefined): number[] | null {
  const edges: number[] = [0];
  // A row may only make sense with the ones below it.
  for (let pass = 0; pass < 3; pass++) {
    for (const s of grid.slots.flat()) {
      const w = s && width(s);
      if (!w) continue;
      const [from, to] = [s.originCol, s.originCol + s.colSpan];
      if (edges[from] !== undefined) edges[to] ??= edges[from] + w;
      else if (edges[to] !== undefined) edges[from] = edges[to] - w;
    }
  }
  const widths = Array.from({ length: grid.cols }, (_, i) => edges[i + 1]! - edges[i]!);
  return widths.every((w) => w > 0) ? widths : null;
}

/** Whether a table is nearly all gaps, which would be filled with empty cells: one row of
 *  thousands of cells above thousands of rows with one makes millions. */
function isSparse(t: PastedTable): boolean {
  const cells = t.rows.reduce((n, r) => n + r.length, 0);
  const cols = t.rows.reduce((most, r) => Math.max(most, r.reduce((n, c) => n + (c.colSpan ?? 1), 0)), 0);
  return cols * t.rows.length > 10_000 + 10 * cells;
}

function listDefinition(levels: PastedLevel[], doc: Document): ListDefinition {
  const bullets = defaultListDefinition("bullet");
  if (levels.every((l) => l === undefined || (l.format === "bullet" && !l.bulletChar))) {
    return doc.lists?.[DEFAULT_BULLET_LIST_ID] ?? bullets;
  }
  const numbers = defaultListDefinition("decimal");
  return {
    id: `list-${freshId()}`,
    levels: numbers.levels.map((own, i) => {
      const l = levels[i];
      if (!l) return own;
      if (l.format === "bullet") return { ...bullets.levels[i]!, ...(l.bulletChar ? { bulletChar: l.bulletChar } : {}) };
      return { ...own, format: l.format, text: l.text ?? own.text, start: l.start ?? 1 };
    }),
  };
}

/** What a run at the caret looks like, without what belongs to one place only. */
function plainStyle(style: CharStyle): CharStyle {
  const { link: _l, fieldId: _i, ...rest } = style;
  return rest;
}

/** Pasted runs of a field are a field of their own, not more of the one they came from.
 *  Citations come with their sources, which may have another tag here, or as mere text. */
function withOwnFields(pasted: Pasted, { doc, shared }: EditorState, citations = true): { pasted: Pasted; ops: Op[] } {
  const { ops, tags } = addSourceOps(doc, (citations && pasted.sources) || [], shared, true);
  if (!pasted.fields) return { pasted, ops };
  const ids = new Map<string, string>();
  const tokens = new Map<string, string>();
  for (const [old, instruction] of Object.entries(pasted.fields)) {
    const spec = parseFieldSpec(parseFieldInstruction(instruction), DEFAULT_CHAR_STYLE);
    const id = freshId();
    if (!spec && isAddinField({ id, instruction, name: "ADDIN", kind: "builtin" })) {
      // What it holds besides stays behind in the document. EndNote's is nothing without that.
      const here = doc.fields?.[old];
      const data = here?.instruction === instruction ? here.data : undefined;
      if (!data && /\{\s*ADDIN EN\.CITE\.DATA/i.test(instruction)) continue;
      ids.set(old, id);
      const several = pasted.blocks.filter((b) => b.kind === "text" && b.runs.some((r) => r.style.fieldId === old)).length > 1;
      ops.push({ type: "setField", id, def: { id, instruction, name: "ADDIN", kind: several ? "custom" : "builtin", ...(data ? { data } : {}) } });
      continue;
    }
    if (!spec || (spec.type === "CITATION" && !citations)) continue;
    ids.set(old, id);
    const def = spec.type === "CITATION"
      ? citationDef(id, itemsOf(spec).map((it) => ({ ...it, tag: tags.get(it.tag) ?? it.tag })), spec.lcid, doc.fields?.[old]?.instruction === instruction && doc.fields[old].locked)
      : { id, instruction, name: spec.type, kind: "builtin" as const, spec };
    if (spec.type === "PAGE" || spec.type === "NUMPAGES") tokens.set(id, pageToken(spec));
    ops.push({ type: "setField", id, def });
  }
  const own = ({ text, style: { fieldId, ...style } }: PastedRun): PastedRun => {
    const id = fieldId !== undefined ? ids.get(fieldId) : undefined;
    const token = id !== undefined ? tokens.get(id) : undefined; // the number was that of the page it came from
    return { text: token ?? text, style: id !== undefined ? { ...style, fieldId: id } : style };
  };
  return { pasted: withRuns(pasted, own), ops };
}

/** With `change` made to each piece of text, also in notes. */
function withRuns(pasted: Pasted, change: (r: PastedRun) => PastedRun): Pasted {
  const changed = <B extends PastedBlock>(b: B): B => {
    if (b.kind === "table") return { ...b, rows: b.rows.map((r) => r.map((cell) => ({ ...cell, blocks: cell.blocks.map(changed) }))) };
    return b.kind === "text" ? { ...b, runs: b.runs.map(change) } : b;
  };
  const { notes } = pasted;
  return {
    ...pasted,
    blocks: pasted.blocks.map(changed),
    ...(notes ? { notes: Object.fromEntries(Object.entries(notes).map(([key, n]) => [key, { ...n, blocks: n.blocks.map(changed) }])) } : {}),
  };
}

/** The notes under ids of their own. Only the text and its tables have notes: elsewhere they are
 *  text at the end, under a line, and what refers to them is a number. */
function withOwnNotes(pasted: Pasted, { doc, selection }: EditorState): Pasted {
  const { notes, ...rest } = pasted;
  if (!notes) return pasted;
  const loc = selection && locateParagraph(doc, selection.focus.blockId);
  const refOf = ({ footnoteRef, endnoteRef }: PastedRun["style"]): string | undefined => footnoteRef ?? endnoteRef;
  if (loc?.kind === "top" || (loc?.kind === "cell" && loc.where === "body")) {
    const ids = new Map(Object.entries(notes).map(([key, { kind }]) => [key, `${kind === "footnote" ? "fn" : "en"}_${freshId()}`]));
    const own = withRuns(pasted, (r) => {
      const id = ids.get(refOf(r.style) ?? "");
      return id === undefined ? r : { ...r, style: { ...r.style, [r.style.footnoteRef ? "footnoteRef" : "endnoteRef"]: id } };
    });
    return { ...own, notes: Object.fromEntries(Object.entries(own.notes!).map(([key, n]) => [ids.get(key)!, n])) };
  }
  const marks = new Map<string, string>();
  const plain = withRuns(rest, (r) => {
    const { footnoteRef: _f, endnoteRef: _e, noteMark: own, ...style } = r.style;
    const key = refOf(r.style);
    if (key === undefined) return r;
    const text = own ? r.text : `[${r.text}]`;
    marks.set(key, own ? "" : `${text} `); // a mark of its own is in the text of the note
    return { text, style };
  });
  const atEnd = Object.entries(notes).flatMap(([key, { blocks }]) => {
    const [first = { kind: "text", runs: [], para: {} } satisfies PastedText, ...more] = blocks;
    return [{ ...first, runs: [{ text: marks.get(key) ?? "", style: {} }, ...first.runs] }, ...more];
  });
  const line: PastedText = { kind: "text", runs: [{ text: "", style: {} }], para: { borders: { bottom: { color: "#808080", widthPx: 1 } } } };
  return { ...plain, blocks: [...plain.blocks, line, ...atEnd], inline: false };
}

/** Ops that make the notes, before the text that refers to them. */
const noteOps = (pasted: Pasted, doc: Document, listOf?: (b: PastedText) => Pick<ParaStyle, "list">): Op[] => {
  const { char } = resolveStyle(doc.stylesheet ?? defaultStylesheet(), (doc.stylesheet ?? defaultStylesheet()).defaultStyleId);
  return Object.entries(pasted.notes ?? {}).map(([noteId, { kind, blocks }]) => {
    const paras = (blocks.length > 0 ? blocks : [{ kind: "text", runs: [{ text: "", style: {} }], para: {} } satisfies PastedText]).map((b): Paragraph => ({
      kind: "paragraph", id: freshId(), revision: 0,
      runs: runsOf(b, { ...DEFAULT_CHAR_STYLE, ...char, fontSizePx: 12 }),
      style: { align: "left", lineHeight: 1.4, spaceBeforePx: 0, spaceAfterPx: 2, indentFirstLinePx: 0, indentLeftPx: 0, ...b.para, ...listOf?.(b) },
    }));
    return { type: kind === "footnote" ? "setFootnote" : "setEndnote", noteId, paras };
  });
};

/** Where a pasted paragraph went. */
interface Placed {
  from: PastedText;
  at: DocPosition;
}

/** After a caption or a heading was cut and pasted, what referred to it follows it. After
 *  a copy it stays with the original. `before` is the document without what was selected. */
function targetOps(before: Document, after: Document, placed: Placed[]): Op[] {
  return placed.flatMap(({ from, at }) => (from.targets ?? []).flatMap((t): Op[] => {
    const now = before.bookmarks?.[t.name];
    const p = now && blockById(before, now.start.blockId);
    const isThere = p && (now.whole ? textOfRuns(p.runs) !== "" : now.start.blockId !== now.end.blockId || now.end.offset > now.start.offset);
    const { length } = textOf(from);
    if (!now || isThere || t.start >= length) return [];
    const whole = t.whole && textOfRuns(blockById(after, at.blockId)?.runs ?? []).length === length;
    const place = (n: number): DocPosition => ({ blockId: at.blockId, offset: at.offset + Math.min(n, length) });
    return [{ type: "setBookmark", name: t.name, range: { start: place(t.start), end: place(t.end), ...(whole ? { whole: true as const } : {}) } }];
  }));
}

const runsOf = (b: PastedText, base: CharStyle): Run[] =>
  b.runs.filter((r, i) => r.text !== "" || i === 0).map((r) => ({ text: r.text, style: { ...base, ...r.style } }));

/** Whether a paragraph brings a look of its own, or only text for the one at the caret. */
const isPlain = (b: PastedText): boolean => !b.named && !b.list;

export interface PasteOptions {
  /** New paragraphs look like the one at the caret. */
  plain?: boolean;
  maxImageWidthPx?: number;
  /** False: citations become mere text. */
  citations?: boolean;
  /** Who pastes, in a document that others see: comments are under this name then, and say whose they were. */
  author?: UserInfo | undefined;
}

/** The comments on what was pasted. */
function commentOps({ comments = {} }: Pasted, placed: Placed[], author: UserInfo | undefined): { reviewOps?: ReviewOp[] } {
  const anchors = new Map<string, ReviewAnchor>();
  for (const { from, at } of placed) {
    const { length } = textOf(from);
    for (const { key, start, end } of from.comments ?? []) {
      const [first, last] = [start, end].map((n) => ({ blockId: at.blockId, offset: at.offset + Math.min(n, length) })) as [DocPosition, DocPosition];
      anchors.set(key, { start: anchors.get(key)?.start ?? first, end: last });
    }
  }
  const style = DEFAULT_CHAR_STYLE;
  const made = (key: string): Comment => {
    const { author: name, createdAt, text } = comments[key]!;
    const theirs = fileAuthor(name);
    return { id: freshId(), author: author ?? theirs, body: [{ text: author ? `${userDisplayName(theirs)}: ${text}` : text, style }], createdAt };
  };
  const rootOf = (key: string, seen = new Set([key])): string => {
    const { parent } = comments[key]!;
    return parent === undefined || !anchors.has(parent) || seen.has(parent) ? key : rootOf(parent, seen.add(parent));
  };
  const threads = new Map<string, string[]>();
  for (const key of anchors.keys()) if (comments[key]) threads.set(rootOf(key), [...(threads.get(rootOf(key)) ?? []), key]);
  const reviewOps = [...threads].map(([root, keys]): ReviewOp => ({
    type: "addThread",
    t: { id: freshId(), anchor: anchors.get(root)!, status: "open", comments: [root, ...keys.filter((k) => k !== root)].map(made) },
  }));
  return reviewOps.length > 0 ? { reviewOps } : {};
}

export function insertPasted(source: Pasted, options: PasteOptions = {}): Command {
  return (state) => {
    const { pasted, ops: fieldOps } = withOwnFields(withOwnNotes({ ...source, blocks: source.blocks.flatMap((b) => (b.kind === "table" && isSparse(b) ? asLines(b) : [b])) }, state), state, options.citations);
    const only = pasted.blocks.length === 1 ? pasted.blocks[0]! : null;
    if (only?.kind === "table") {
      const filled = fillCells(state, only, [...fieldOps, ...noteOps(pasted, state.doc)], (placed) => commentOps(pasted, placed, options.author));
      if (filled) return filled;
    }
    const base = withSelectionDeleted(state);
    if (!base) return null;
    const { ops, at } = base;
    let doc = ops.reduce((d, op) => applyOp(d, op).doc, state.doc);
    const before = doc;
    const placed: Placed[] = [];
    const add = (op: Op): void => {
      ops.push(op);
      doc = applyOp(doc, op).doc;
    };
    const here = blockById(doc, at.blockId);
    const loc = locateParagraph(doc, at.blockId);
    if (!here || !loc) return null;
    const finish = (blockId: string, offset: number) => ({
      ops: [...ops, ...targetOps(before, doc, placed)],
      selectionAfter: { anchor: { blockId, offset }, focus: { blockId, offset } },
      origin: "paste" as const,
      ...commentOps(pasted, placed, options.author),
    });

    fieldOps.forEach(add);
    const hereStyle = plainStyle({ ...(typingStyleAt(here.runs, at.offset) ?? DEFAULT_CHAR_STYLE), ...state.pendingStyle });
    if (pasted.inline && only?.kind === "text") {
      const runs = runsOf(only, hereStyle).filter((r) => r.text !== "");
      if (runs.length === 0) return null;
      noteOps(pasted, doc).forEach(add);
      add({ type: "insertRuns", at, runs });
      placed.push({ from: only, at });
      return finish(at.blockId, at.offset + textOfRuns(runs).length);
    }

    const { sectionBreak: _, ...likeHere } = here.style; // a section ends once
    let sheet: Stylesheet = doc.stylesheet ?? defaultStylesheet();
    const lists = pasted.lists.map((levels) => listDefinition(levels, doc));
    const styleOf = (b: PastedText): string => {
      const level = Number(/^heading (\d)$/.exec(b.named ?? "")?.[1]);
      if (level) {
        const heading = headingStyle(sheet, level);
        if (!sheet.styles.includes(heading)) sheet = { ...sheet, styles: [...sheet.styles, heading] };
        return heading.id;
      }
      return (b.named && sheet.styles.find((s) => s.name.toLowerCase() === b.named)?.id) || sheet.defaultStyleId;
    };
    const looks = (b: PastedText, inCell = false): { para: ParaStyle; char: CharStyle } => {
      if (options.plain) return { para: likeHere, char: hereStyle };
      const id = styleOf(b);
      const own = resolveStyle(sheet, id);
      const list = b.list && { listId: lists[b.list.list]!.id, level: b.list.level };
      return {
        char: { ...DEFAULT_CHAR_STYLE, ...own.char },
        para: {
          ...DEFAULT_PARA_STYLE,
          ...own.para,
          // Space between paragraphs would only make the rows of a table high.
          ...(inCell ? { spaceBeforePx: 0, spaceAfterPx: 0 } : {}),
          ...b.para,
          ...(list ? { list, indentFirstLinePx: 0 } : {}),
          namedStyle: id,
        },
      };
    };
    const sdtPath = here.sdtPath?.length ? { sdtPath: here.sdtPath } : {};
    const paragraph = (b: PastedText, inCell = false): Paragraph => {
      const { para, char } = looks(b, inCell);
      const id = freshId();
      if (inCell) placed.push({ from: b, at: { blockId: id, offset: 0 } });
      return { kind: "paragraph", id, revision: 0, runs: runsOf(b, char), style: para };
    };
    const image = (b: PastedImage, max: number): ImageBlock | null => {
      if (!b.mediaId || !b.widthPx || !b.heightPx) return null;
      const scale = Math.min(1, max / b.widthPx);
      return {
        kind: "image",
        id: freshId(),
        revision: 0,
        src: b.src,
        mediaId: b.mediaId,
        widthPx: Math.round(b.widthPx * scale),
        heightPx: Math.round(b.heightPx * scale),
        align: "left",
        ...(b.alt ? { alt: b.alt } : {}),
      };
    };
    /** One that isn't in a pasted table has the spacing of the paragraph it is pasted at. */
    const pictureHere = (b: PastedImage, max: number): ImageBlock | null => {
      const made = image(b, max);
      return made && { ...made, ...insertedSpacing(here) };
    };
    const bibliography = (all: boolean): CustomBlock => ({ kind: "custom", id: freshId(), revision: 0, customType: BIBLIOGRAPHY_BLOCK, data: all ? { all } : {} });
    const equation = (b: PastedEquation): EquationBlock => ({ kind: "equation", id: freshId(), revision: 0, equation: b.equation, align: b.align ?? "center", ...insertedSpacing(here) });
    const width = options.maxImageWidthPx ?? 480;
    const table = (t: PastedTable): TableBlock => {
      const built = t.rows.map((r, ri): TableRow => ({
        ...(t.heights?.[ri] ? { props: { height: t.heights[ri] } } : {}),
        cells: r.map((c): TableCell => {
          const blocks = c.blocks.flatMap((b): Block[] => {
            if (b.kind === "text") return [paragraph(b, true)];
            const img = image(b, width / Math.max(1, r.length));
            return img ? [img] : [];
          });
          // A cell needs a place for the caret.
          if (!blocks.some((b) => b.kind === "paragraph")) blocks.push(paragraph({ kind: "text", runs: [{ text: "", style: {} }], para: {} }, true));
          const margin = { ...DEFAULT_CELL_MARGIN, ...c.padding };
          return {
            id: freshId(),
            blocks,
            ...((["top", "right", "bottom", "left"] as const).some((side) => margin[side] !== DEFAULT_CELL_MARGIN[side]) ? { margin } : {}),
            ...(c.colSpan ? { colSpan: c.colSpan } : {}),
            ...(c.rowSpan ? { rowSpan: c.rowSpan } : {}),
            ...(c.shading ? { shading: c.shading } : {}),
            ...(c.vAlign ? { vAlign: c.vAlign } : {}),
            ...(c.borders ? { borders: c.borders } : {}),
          };
        }),
      }));
      const out: TableBlock = { kind: "table", id: freshId(), revision: 0, rows: built, ...(t.align ? { align: t.align } : {}), ...(t.rightToLeft ? { bidiVisual: true } : {}) };
      const grid = buildTableGrid(out);
      const widths = t.widthsPx?.length === grid.cols ? t.widthsPx : columnWidths(grid, (s) => t.rows[s.ri]![s.ci]![t.percent ? "widthPercent" : "widthPx"]);
      const lined = t.rows.some((r) => r.some((c) => c.borders));
      // Without lines on purpose.
      if (lined && t.rows.every((r) => r.every((c) => !c.borders || Object.keys(c.borders).length === 0))) out.defaultBorders = {};
      // Rows of different lengths get empty cells at their end.
      grid.slots.forEach((row, ri) => {
        for (let ci = 0; ci < grid.cols; ci++) {
          if (!row[ci]) built[ri]!.cells.push({ id: freshId(), blocks: [paragraph({ kind: "text", runs: [{ text: "", style: {} }], para: {} }, true)], ...(lined ? { borders: {} } : {}) });
        }
      });
      if (widths) {
        const total = widths.reduce((a, b) => a + b, 0);
        out.colFractions = widths.map((w) => w / total);
        if (!t.percent && total < width) out.preferredWidth = { type: "px", value: Math.max(1, Math.round(total)) };
      }
      if (t.percent) out.preferredWidth = { type: "pct", value: t.percent };
      // As far as there is room, and to the left no more than Word does to line up its text with the text above.
      const taken = out.preferredWidth ? (out.preferredWidth.type === "pct" ? (width * out.preferredWidth.value) / 100 : out.preferredWidth.value) : width;
      const indent = Math.max(-DEFAULT_CELL_MARGIN.left, Math.min(t.indentPx ?? 0, width - taken));
      if (indent) out.indentPx = indent;
      for (const s of grid.slots.flat()) {
        if (!s?.cell.margin) continue;
        const { left, right } = s.cell.margin;
        const across = out.colFractions?.slice(s.originCol, s.originCol + s.colSpan).reduce((a, b) => a + b, 0) ?? s.colSpan / grid.cols;
        const room = Math.max(0, taken * across - MIN_TEXT);
        if (left + right > room) s.cell.margin = { ...s.cell.margin, left: (left * room) / (left + right), right: (right * room) / (left + right) };
      }
      return withTableLines(out);
    };

    // Only the text itself, a header and a footer hold tables and pictures.
    const top: Container | null = loc.kind === "top" ? "body" : loc.kind === "band" ? loc.band : null;
    let index = -1; // of the paragraph after what is pasted
    const insertBefore = (id: string, block: Block): void => {
      if (!top) return;
      if (index < 0) index = containerBlocks(doc, top).findIndex((x) => x.id === id);
      add({ type: "insertBlock", index: index++, block, where: top });
    };
    const images: PastedImage[] = [];
    const blocks = pasted.blocks.flatMap((b): PastedBlock[] => {
      if (top || b.kind === "text") return [b];
      images.push(...imagesIn(b));
      return b.kind === "table" ? asLines(b) : b.kind === "equation" ? [{ kind: "text", runs: [formulaRun(b.equation)], para: {} }] : []; // and no list of sources
    });

    // Made before the ops for the lists and styles, because it may add styles.
    const known = sheet;
    const made = blocks.map((b): Block | null => (b.kind === "text" ? paragraph(b) : b.kind === "table" ? table(b) : b.kind === "image" ? pictureHere(b, width) : b.kind === "equation" ? equation(b) : bibliography(b.all)));
    if (sheet !== known) add({ type: "setStylesheet", stylesheet: sheet });
    for (const def of lists) if (!doc.lists?.[def.id]) add({ type: "setListDefinition", listId: def.id, def });
    noteOps(pasted, doc, (b) => (b.list ? { list: { listId: lists[b.list.list]!.id, level: b.list.level } } : {})).forEach(add);

    const emptyHead = at.offset === 0;
    const emptyTail = at.offset === textOfRuns(here.runs).length;
    const lastIndex = blocks.length - 1;
    // Text joins what stands before its first line and after its last.
    const single = lastIndex === 0 && blocks[0]!.kind === "text";
    const tail = blocks.length === 0 || (single && (!emptyHead || emptyTail)) ? null : freshId();
    if (tail) add({ type: "splitParagraph", at, newBlockId: tail, ...secondHalf(here), ...(here.sdtPath?.length ? { newSdtPath: here.sdtPath } : {}) });
    if (tail) splitBreakOps(here, tail).forEach(add);
    let end = at;
    blocks.forEach((b, i) => {
      const block = made[i];
      if (!block) return;
      if (b.kind === "text" && block.kind === "paragraph") {
        const text = textOf(b);
        if (i === 0 || i === lastIndex) {
          const [id, offset] = i === 0 ? [at.blockId, at.offset] : [tail!, 0];
          const joins = i === 0 ? !emptyHead : !emptyTail;
          if (text) add({ type: "insertRuns", at: { blockId: id, offset }, runs: joins ? runsOf(b, hereStyle) : block.runs });
          // Text without a style of its own stays in the list it is pasted into.
          if (!joins && !options.plain && !(i === 0 && isPlain(b) && here.style.list)) {
            add({ type: "setParaStyle", blockId: id, patch: { list: undefined, borders: undefined, ...block.style } });
          }
          placed.push({ from: b, at: { blockId: id, offset } });
          end = { blockId: id, offset: offset + text.length };
          return;
        }
        if (!top) {
          const above = { blockId: end.blockId, offset: textOfRuns(blockById(doc, end.blockId)!.runs).length };
          add({ type: "splitParagraph", at: above, newBlockId: block.id, newStyle: block.style });
          if (text) add({ type: "insertRuns", at: { blockId: block.id, offset: 0 }, runs: block.runs });
        } else insertBefore(tail!, { ...block, ...sdtPath });
        placed.push({ from: b, at: { blockId: block.id, offset: 0 } });
        end = { blockId: block.id, offset: text.length };
        return;
      }
      insertBefore(tail!, block);
      if (i === lastIndex) end = { blockId: tail!, offset: 0 };
    });
    // The empty line that a table or picture was pasted into.
    if (top && emptyHead && blocks[0]!.kind !== "text" && canGo(here, containerBlocks(doc, top)[0], blocks[0]!.kind)) {
      add({ type: "removeBlock", blockId: at.blockId });
    }

    const cell = images.length > 0 ? locateParagraph(doc, end.blockId) : null;
    if (cell?.kind === "cell") {
      const t = containerBlocks(doc, cell.where)[cell.bi] as TableBlock;
      const row = t.rows[cell.ri]!;
      const pictures = images.flatMap((b) => pictureHere(b, width / row.cells.length) ?? []);
      const cells = row.cells.map((c, i) => (i === cell.ci ? { ...c, blocks: [...c.blocks.slice(0, cell.pi + 1), ...pictures, ...c.blocks.slice(cell.pi + 1)] } : c));
      if (pictures.length > 0) add({ type: "setTableRow", tableId: t.id, rowIndex: cell.ri, row: { ...row, cells } });
    }
    return ops.length > 0 ? finish(end.blockId, end.offset) : null;
  };
}

/** Cells of a spreadsheet pasted into a table go into its cells, from the caret on, with
 *  rows added at the end as needed. Null if they don't fit. */
function fillCells(state: EditorState, from: PastedTable, fieldOps: Op[], commented: (placed: Placed[]) => ReturnType<typeof commentOps>): ReturnType<Command> {
  // Over selected cells, from the first of them on.
  const first = state.cellSelection && withSelectionDeleted(state)?.at;
  if (first) state = { ...state, cellSelection: null, selection: { anchor: first, focus: first } };
  const sel = state.selection;
  const loc = sel ? locateParagraph(state.doc, sel.focus.blockId) : null;
  if (!sel || loc?.kind !== "cell" || (!isCollapsed(sel) && sel.anchor.blockId !== sel.focus.blockId)) return null;
  const table = containerBlocks(state.doc, loc.where)[loc.bi] as TableBlock;
  const merged = (c: { colSpan?: number; rowSpan?: number }): boolean => (c.colSpan ?? 1) > 1 || (c.rowSpan ?? 1) > 1;
  if (table.rows.some((r) => r.cells.some(merged)) || from.rows.some((r) => r.some(merged))) return null;
  if (from.rows.some((r) => loc.ci + r.length > table.rows[0]!.cells.length)) return null;

  if (state.review) return suggestCells(state, table, loc, from, fieldOps, commented);
  const rows = table.rows.slice();
  const placed: Placed[] = [];
  let last = sel.focus;
  from.rows.forEach((source, i) => {
    const ri = loc.ri + i;
    // A new row looks like the one above it.
    const row = rows[ri] ?? { cells: rows[ri - 1]!.cells.map((c) => ({ ...c, id: freshId(), blocks: emptied(c) })) };
    rows[ri] = {
      ...row,
      cells: row.cells.map((c, ci) => {
        const pasted = source[ci - loc.ci];
        if (!pasted) return c;
        const [like] = emptied(c);
        const blocks = cellParagraphs(pasted, like!).map(({ from: b, p }) => {
          placed.push({ from: b, at: { blockId: p.id, offset: 0 } });
          return p;
        });
        if (blocks.length === 0) blocks.push(like!);
        last = { blockId: blocks.at(-1)!.id, offset: textOfRuns(blocks.at(-1)!.runs).length };
        return { ...c, blocks };
      }),
    };
  });
  const op: Op = { type: "setTableStructure", tableId: table.id, rows, ...(table.colFractions ? { colFractions: table.colFractions } : {}) };
  const ops = [...fieldOps, op];
  const after = ops.reduce((d, o) => applyOp(d, o).doc, state.doc);
  return { ops: [...ops, ...targetOps(state.doc, after, placed)], selectionAfter: { anchor: last, focus: last }, origin: "paste", ...commented(placed) };
}

/** The paragraphs that a pasted cell becomes, in the look of the one it goes into. */
function cellParagraphs(pasted: PastedTable["rows"][number][number], like: Paragraph): { from: PastedText; p: Paragraph }[] {
  return pasted.blocks.flatMap((b) => {
    if (b.kind !== "text") return [];
    const runs = b.runs.map((r) => {
      const { fontFamily: _f, fontSizePx: _s, color: _c, ...style } = r.style;
      return { text: r.text, style: { ...like.runs[0]!.style, ...style } };
    });
    return [{ from: b, p: { ...like, id: freshId(), runs, style: { ...like.style, ...(b.para.align ? { align: b.para.align } : {}) } } }];
  });
}

/** The same while suggesting: what the cells hold is deleted, and what is pasted stands before it. */
function suggestCells(state: EditorState, table: TableBlock, at: { ri: number; ci: number }, from: PastedTable, fieldOps: Op[], commented: Parameters<typeof fillCells>[3]): ReturnType<Command> {
  const ops = [...fieldOps];
  const placed: Placed[] = [];
  let last = state.selection!.focus;
  from.rows.forEach((source, i) => {
    const ri = at.ri + i;
    const row = table.rows[ri];
    const above = table.rows.at(-1)!;
    const cells = (row ?? above).cells.map((c, ci): TableCell => {
      const pasted = source[ci - at.ci];
      const like = emptied(c)[0]!;
      const paragraphs = pasted ? cellParagraphs(pasted, like) : [];
      if (!row) {
        const blocks = paragraphs.length > 0 ? paragraphs.map(({ p }) => p) : [like];
        if (pasted) last = { blockId: blocks.at(-1)!.id, offset: textOfRuns(blocks.at(-1)!.runs).length };
        for (const { from: b, p } of paragraphs) placed.push({ from: b, at: { blockId: p.id, offset: 0 } });
        return { ...c, id: freshId(), blocks };
      }
      const old = c.blocks.filter((b): b is Paragraph => b.kind === "paragraph");
      if (!pasted || old.length === 0) return c;
      for (const p of old) {
        for (const part of unstruck({ start: 0, end: textOfRuns(p.runs).length }, struckIn(state.review, p.id))) ops.push({ type: "deleteRange", blockId: p.id, ...part });
      }
      last = { blockId: old[0]!.id, offset: 0 };
      paragraphs.forEach(({ from: b, p }, k) => {
        if (k > 0) {
          ops.push({ type: "splitParagraph", at: last, newBlockId: p.id, ...secondHalf(old[0]) });
          last = { blockId: p.id, offset: 0 };
        }
        placed.push({ from: b, at: last });
        const { length } = textOfRuns(p.runs);
        if (length > 0) ops.push({ type: "insertRuns", at: last, runs: p.runs });
        if (b.para.align) ops.push({ type: "setParaStyle", blockId: last.blockId, patch: { align: b.para.align } });
        last = { ...last, offset: length };
      });
      return c;
    });
    if (!row) ops.push({ type: "insertTableRow", tableId: table.id, rowIndex: ri, row: { ...above, cells } });
  });
  const after = ops.reduce((d, o) => applyOp(d, o).doc, state.doc);
  return { ops: [...ops, ...targetOps(state.doc, after, placed)], selectionAfter: { anchor: last, focus: last }, origin: "paste", ...commented(placed) };
}

/** An empty paragraph that looks like the first of the cell. */
function emptied(cell: TableCell): Paragraph[] {
  const first = cell.blocks.find((b): b is Paragraph => b.kind === "paragraph");
  const style = first?.runs[0]?.style ?? DEFAULT_CHAR_STYLE;
  return [{ kind: "paragraph", id: freshId(), revision: 0, runs: [{ text: "", style: plainStyle(style) }], style: first?.style ?? { ...DEFAULT_PARA_STYLE, spaceAfterPx: 0 } }];
}
