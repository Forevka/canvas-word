// Ops on sections. A section ends at the paragraph that carries `sectionBreak`; that record
// says how the section itself began and what its page looks like, the last one's is
// `doc.section`. So a break between two sections shows up in both of them: what ends the
// upper one, and how the lower one starts.

import type { Block, Document, Op, Paragraph, ParaStyle, SectionBreakType, SectionGeometry, SectionPatch } from "@cw/shared";
import { applyOp, BAND_CONTAINERS, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE, freshId, textOfRuns } from "@cw/shared";

/** Deep-clone the columns object so per-column `cols` entries are not shared. */
function cloneColumns(columns: SectionGeometry["columns"]): SectionGeometry["columns"] {
  if (!columns) return null;
  return { ...columns, ...(columns.cols ? { cols: columns.cols.map((c) => ({ ...c })) } : {}) };
}

type Terminator = Paragraph & { style: { sectionBreak: NonNullable<Paragraph["style"]["sectionBreak"]> } };
const endsSection = (b: Block | undefined): b is Terminator => b?.kind === "paragraph" && !!b.style.sectionBreak;

/** Index of the paragraph that ends the section of block `from`; the number of blocks when
 *  it is the last section. */
function sectionEnd(doc: Document, from: number): number {
  for (let i = from; i < doc.blocks.length; i++) if (endsSection(doc.blocks[i])) return i;
  return doc.blocks.length;
}

/** Page-setup geometry of the section containing top-level block `fromIndex`. */
export function sectionGeometryAt(doc: Document, fromIndex: number): SectionGeometry {
  const s = doc.section;
  const end = doc.blocks[sectionEnd(doc, fromIndex)];
  if (endsSection(end)) {
    const { type, props: p } = end.style.sectionBreak;
    return {
      pageWidthPx: p.pageWidthPx ?? s.pageWidthPx,
      pageHeightPx: p.pageHeightPx ?? s.pageHeightPx,
      marginPx: { ...(p.marginPx ?? s.marginPx) },
      columns: cloneColumns(p.columns === undefined ? (s.columns ?? null) : p.columns),
      pageNumberStart: p.pageNumberStart ?? null, // restart is per-section, never inherited
      pageNumberFormat: p.pageNumberFormat ?? null, // nor is this
      headerDistancePx: p.headerDistancePx ?? s.headerDistancePx ?? null,
      footerDistancePx: p.footerDistancePx ?? s.footerDistancePx ?? null,
      pageColorHex: p.pageColorHex ?? s.pageColorHex ?? null,
      pageBorders: p.pageBorders ?? s.pageBorders ?? null,
      breakType: type,
      lineNumbering: p.lineNumbering ? { ...p.lineNumbering } : null,
    };
  }
  return {
    pageWidthPx: s.pageWidthPx,
    pageHeightPx: s.pageHeightPx,
    marginPx: { ...s.marginPx },
    columns: cloneColumns(s.columns ?? null),
    pageNumberStart: s.pageNumberStart ?? null,
    pageNumberFormat: s.pageNumberFormat ?? null,
    headerDistancePx: s.headerDistancePx ?? null,
    footerDistancePx: s.footerDistancePx ?? null,
    pageColorHex: s.pageColorHex ?? null,
    pageBorders: s.pageBorders ?? null,
    breakType: s.breakType ?? null,
    lineNumbering: s.lineNumbering ? { ...s.lineNumbering } : null,
  };
}

/** `own` (the section's headers and footers stay) with its page setup replaced. */
function patchFrom(doc: Document, geometry: SectionGeometry, own: SectionPatch = {}): SectionPatch {
  const props: SectionPatch = {
    ...own,
    pageWidthPx: geometry.pageWidthPx,
    pageHeightPx: geometry.pageHeightPx,
    marginPx: geometry.marginPx,
    columns: geometry.columns,
  };
  if (geometry.pageNumberStart !== null) props.pageNumberStart = geometry.pageNumberStart;
  else delete props.pageNumberStart;
  if (geometry.pageNumberFormat) props.pageNumberFormat = geometry.pageNumberFormat;
  else if (geometry.pageNumberFormat === null) delete props.pageNumberFormat;
  if (geometry.headerDistancePx !== null) props.headerDistancePx = geometry.headerDistancePx;
  else delete props.headerDistancePx;
  if (geometry.footerDistancePx !== null) props.footerDistancePx = geometry.footerDistancePx;
  else delete props.footerDistancePx;
  if (geometry.pageColorHex !== null) props.pageColorHex = geometry.pageColorHex;
  else delete props.pageColorHex;
  if (geometry.pageBorders !== null) props.pageBorders = geometry.pageBorders;
  else if (doc.section.pageBorders) props.pageBorders = { offsetFrom: "page" }; // none, and not those of the last section
  else delete props.pageBorders;
  if (geometry.lineNumbering !== null) props.lineNumbering = geometry.lineNumbering;
  else delete props.lineNumbering;
  return props;
}

const setBreak = (blockId: string, sectionBreak: Paragraph["style"]["sectionBreak"]): Op => ({ type: "setParaStyle", blockId, patch: { sectionBreak } });

/** Give the section of block `from` this page setup. */
export function setGeometryOps(doc: Document, from: number, geometry: SectionGeometry): Op[] {
  const end = doc.blocks[sectionEnd(doc, from)];
  const same = (a: unknown, b: unknown): boolean => JSON.stringify(a ?? null) === JSON.stringify(b ?? null);
  if (endsSection(end)) {
    const own = end.style.sectionBreak.props;
    // What stays as it is isn't written, for it would undo what somebody else does there.
    const now = sectionGeometryAt(doc, from);
    const stays = (k: string): boolean => k in now && same(now[k as keyof SectionGeometry], geometry[k as keyof SectionGeometry]);
    const props = Object.fromEntries([...Object.entries(own).filter(([k]) => stays(k) || !(k in now)), ...Object.entries(patchFrom(doc, geometry, own)).filter(([k]) => k in now && !stays(k))]);
    return [setBreak(end.id, { type: geometry.breakType ?? "nextPage", props })];
  }
  // Sections that leave size, margins or columns to the document's keep what they have now.
  const s = doc.section;
  const held: SectionPatch = {};
  if (geometry.pageWidthPx !== s.pageWidthPx) held.pageWidthPx = s.pageWidthPx;
  if (geometry.pageHeightPx !== s.pageHeightPx) held.pageHeightPx = s.pageHeightPx;
  if (!same(geometry.marginPx, s.marginPx)) held.marginPx = { ...s.marginPx };
  if (!same(geometry.columns, s.columns)) held.columns = cloneColumns(s.columns ?? null);
  const ops: Op[] = [];
  for (const b of doc.blocks) {
    if (!endsSection(b)) continue;
    const { type, props } = b.style.sectionBreak;
    const pinned = { ...held, ...Object.fromEntries(Object.entries(props).filter(([, v]) => v !== undefined)) };
    if (!same(pinned, props) && Object.keys(held).some((k) => props[k as keyof SectionPatch] === undefined)) ops.push(setBreak(b.id, { type, props: pinned }));
  }
  return [...ops, { type: "setSectionProps", geometry }];
}

/** Change how the section of block `from` begins, and nothing else. */
function setStartOps(doc: Document, from: number, type: SectionBreakType): Op[] {
  const end = doc.blocks[sectionEnd(doc, from)];
  if (endsSection(end)) return end.style.sectionBreak.type === type ? [] : [setBreak(end.id, { ...end.style.sectionBreak, type })];
  if ((doc.section.breakType ?? "nextPage") === type) return [];
  return [{ type: "setSectionProps", geometry: { ...sectionGeometryAt(doc, doc.blocks.length), breakType: type } }];
}

/** The section above the break at paragraph `index` becomes part of the one below: it takes
 *  that one's page setup, as in Word, but starts where and how it did. */
export function removeBreakOps(doc: Document, index: number): Op[] {
  const b = doc.blocks[index];
  if (!endsSection(b)) return [];
  return [setBreak(b.id, undefined), ...setStartOps(doc, index + 1, b.style.sectionBreak.type)];
}

/** What becomes of the breaks when the paragraphs `first`…`last` are joined into the first
 *  one: only the end of the last paragraph is left. */
export function joinedBreakOps(doc: Document, first: number, last: number): Op[] {
  const gone = doc.blocks.slice(first, last).filter(endsSection);
  const a = doc.blocks[first]!;
  const b = doc.blocks[last];
  const start = gone[0]?.style.sectionBreak.type;
  if (endsSection(b)) return [setBreak(a.id, { type: start ?? b.style.sectionBreak.type, props: b.style.sectionBreak.props })];
  return [...(endsSection(a) ? [setBreak(a.id, undefined)] : []), ...(start ? setStartOps(doc, last, start) : [])];
}

const startsPage = (b: Paragraph): boolean => !!(b.style.pageBreakBefore || b.style.columnBreakBefore);

/** `b` was split in two: the break belongs to the second half, the block `second`. */
export function splitBreakOps(b: Block | undefined, second?: string): Op[] {
  if (!endsSection(b)) return [];
  const start: Op[] = second && startsPage(b) ? [{ type: "setParaStyle", blockId: second, patch: {}, unset: ["pageBreakBefore", "pageBreakOnly", "columnBreakBefore"] }] : [];
  return [setBreak(b.id, undefined), ...start];
}

/** For the op that splits `b`: only the first half starts the page or column. Not where a section
 *  ends: `newStyle` would undo what somebody else changes in its page setup meanwhile. */
export function secondHalf(b: Block | undefined): { newStyle?: ParaStyle } {
  if (b?.kind !== "paragraph" || !startsPage(b) || endsSection(b)) return {};
  const { pageBreakBefore: _, pageBreakOnly: __, columnBreakBefore: ___, ...newStyle } = b.style;
  return { newStyle };
}

/** A copy of header or footer content that can live beside the original. */
function freshCopy<T extends Block>(blocks: T[]): T[] {
  return blocks.map((b): T => {
    const copy: Block = { ...b, id: freshId() };
    if (copy.kind === "table") {
      copy.rows = copy.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, id: freshId(), blocks: freshCopy(c.blocks) })) }));
    } else if (copy.kind === "shape" && copy.text) copy.text = { ...copy.text, blocks: freshCopy(copy.text.blocks) };
    return copy as T;
  });
}

/** What to record at a new break inside the section of block `from`, for the part above it. */
function upperPart(doc: Document, from: number, geometry = sectionGeometryAt(doc, from)): NonNullable<Paragraph["style"]["sectionBreak"]> {
  const end = doc.blocks[sectionEnd(doc, from)];
  const props = patchFrom(doc, geometry);
  if (endsSection(end)) {
    for (const key of BAND_CONTAINERS) {
      const band = end.style.sectionBreak.props[key];
      if (band) props[key] = freshCopy(band);
    }
  }
  return { type: geometry.breakType ?? "nextPage", props };
}

/** Put a break at the end of paragraph `blockId`, which is in the section of block `at`;
 *  what follows it starts as `type` says. */
export function insertBreakOps(doc: Document, blockId: string, at: number, type: SectionBreakType): Op[] {
  const geometry = sectionGeometryAt(doc, at);
  const ops = [setBreak(blockId, upperPart(doc, at, geometry))];
  // The restart of the page numbers stays with the part above.
  if (geometry.pageNumberStart !== null) return [...ops, ...setGeometryOps(doc, at, { ...geometry, breakType: type, pageNumberStart: null })];
  return [...ops, ...setStartOps(doc, at, type)];
}

/** Whether a section with setup `b` can follow one with setup `a` on the same page. */
function fitsBelow(a: SectionGeometry, b: SectionGeometry): boolean {
  const page = (g: SectionGeometry): unknown[] => [g.pageWidthPx, g.pageHeightPx, g.marginPx.top, g.marginPx.bottom, g.headerDistancePx, g.footerDistancePx, g.pageColorHex, g.pageBorders, g.pageNumberFormat ?? null];
  return b.pageNumberStart === null && JSON.stringify(page(a)) === JSON.stringify(page(b));
}

/** Change the page setup of the blocks `first`…`last` alone: breaks are put around them
 *  where a section doesn't begin or end there already, continuous ones unless the page
 *  itself changes. */
export function setRangeGeometryOps(doc: Document, first: number, last: number, change: (g: SectionGeometry) => Partial<SectionGeometry>): Op[] {
  const blocks = doc.blocks;
  const ops: Op[] = [];
  const push = (more: Op[]): void => {
    ops.push(...more);
    for (const op of more) doc = applyOp(doc, op).doc;
  };
  const carrier = (): Paragraph => ({ kind: "paragraph", id: freshId(), revision: 0, runs: [{ text: "", style: { ...DEFAULT_CHAR_STYLE } }], style: { ...DEFAULT_PARA_STYLE, spaceBeforePx: 0, spaceAfterPx: 0 } });
  const inserts: { index: number; block: Paragraph }[] = [];
  /** End a section after block `i` with this record. */
  const endAfter = (i: number, record: NonNullable<Paragraph["style"]["sectionBreak"]>): void => {
    const b = blocks[i];
    if (b?.kind === "paragraph") push([setBreak(b.id, record)]);
    else {
      const p = carrier();
      inserts.push({ index: i + 1, block: { ...p, style: { ...p.style, sectionBreak: record } } });
    }
  };

  const opens = first === 0 || endsSection(blocks[first - 1]); // the range begins with its section
  const closes = last === blocks.length - 1 || endsSection(blocks[last]);
  if (!opens) endAfter(first - 1, upperPart(doc, first));

  for (let at = first; at <= last; ) {
    const end = sectionEnd(doc, at);
    const old = sectionGeometryAt(doc, at);
    const next: SectionGeometry = { ...old, ...change(old) };
    if (at === first && !opens) {
      if (old.pageNumberStart !== null && next.pageNumberStart === old.pageNumberStart) next.pageNumberStart = null;
      if (next.breakType === old.breakType) next.breakType = fitsBelow(old, next) ? "continuous" : "nextPage";
    }
    if (end <= last || closes) push(setGeometryOps(doc, at, next));
    else {
      endAfter(last, upperPart(doc, at, next));
      const rest = { ...old, pageNumberStart: null };
      push(setGeometryOps(doc, last + 1, { ...rest, breakType: fitsBelow(next, rest) ? "continuous" : "nextPage" }));
    }
    at = end + 1;
  }
  for (const { index, block } of inserts.reverse()) ops.push({ type: "insertBlock", index, block });
  return ops;
}

/** Whether a paragraph is there only to hold a break. */
export const holdsOnlyBreak = (b: Block | undefined): boolean => endsSection(b) && textOfRuns(b.runs).length === 0;

export type ColumnPreset = "one" | "two" | "three" | "left" | "right";

/** The columns of a preset for a section: Word's half inch between them; "left" and "right"
 *  are a narrow column on that side of a wide one. */
export function columnsOf(preset: ColumnPreset, g: SectionGeometry): SectionGeometry["columns"] {
  if (preset === "one") return null;
  const gapPx = 48;
  const sep = g.columns?.sep ? { sep: true } : {};
  if (preset === "two" || preset === "three") return { count: preset === "two" ? 2 : 3, gapPx, ...sep };
  const text = g.pageWidthPx - g.marginPx.left - g.marginPx.right - gapPx;
  const narrow = { widthPx: Math.round(text / 3), spaceAfterPx: 0 };
  const wide = { widthPx: Math.round(text) - narrow.widthPx, spaceAfterPx: 0 };
  const cols = preset === "left" ? [narrow, wide] : [wide, narrow];
  cols[0]!.spaceAfterPx = gapPx;
  return { count: 2, gapPx, ...sep, cols };
}

/** Whether the empty line can go that is left above an object pasted at the start of `here`. `first`: the first block
 *  there. A break before the paragraph has to stay, and above a table at the very start there has to be a line. */
export const canGo = (here: Paragraph, first: Block | undefined, kind: string): boolean =>
  !here.style.pageBreakBefore && !here.style.columnBreakBefore && (kind === "image" || first?.id !== here.id);
