// Table-of-contents field instruction parsing + generation options. Pure and
// layout-free, so import, export, and the backend route all share it.
//
// The OOXML `TOC` field instruction (e.g. ` TOC \o "1-3" \h \z \u `) governs WHICH
// paragraphs become entries and some behaviors; the visual leader/right-tab live in
// the TOC paragraph styles, not the instruction (see TocOptions).

import type { Block, CharStyle, Document, ParaStyle, Paragraph } from "./model/document";
import { DEFAULT_CHAR_STYLE } from "./model/defaults";
import { bodyParagraphs, textOfRuns } from "./model/text";
import { sliceRuns, type Op } from "./model/ops";
import { freshId } from "./ids";
import { resolveStyle } from "./model/stylesheet";
import { displayText, listMarkers } from "./references";
import { soundDocument } from "./sound";
import { isUkrainian } from "./ukrainian";

/** Parsed `TOC` field switches. See ECMA-376 §17.16.5.68. */
export interface TocSwitches {
  /** \o "1-3" — include built-in heading levels in this (inclusive) range. */
  outlineRange?: { from: number; to: number };
  /** \u — also include paragraphs with a directly-applied outline level. */
  useOutlineLevels: boolean;
  /** \t "StyleName,level,…" — custom paragraph styles mapped to TOC levels. */
  customStyles?: Record<string, number>;
  /** \h — emit each entry as a hyperlink to its heading. */
  hyperlinks: boolean;
  /** \n "1-3" — omit page numbers for levels in this (inclusive) range. */
  hidePageNumberRange?: { from: number; to: number };
  /** \p "sep" — text between the entry label and the page number (default tab). */
  separator?: string;
  /** \z — hide tab/leader/page numbers in Web layout view (display-only). */
  hideInWeb: boolean;
  /** \c "Figure" — list the captions with this label instead of the headings. With \a
   *  instead, `textOnly`: without their label and number. */
  captions?: { label: string; textOnly?: true };
}

const rangeOf = (s: string | undefined): { from: number; to: number } | undefined => {
  if (!s) return undefined;
  const m = s.match(/^(\d+)\s*-\s*(\d+)$/);
  if (m) return { from: Number(m[1]), to: Number(m[2]) };
  const n = s.match(/^\d+$/) ? Number(s) : NaN;
  return Number.isNaN(n) ? undefined : { from: n, to: n };
};

/** Parse a `TOC` field instruction string into its switches. */
export function parseTocInstruction(instr: string): TocSwitches {
  const sw: TocSwitches = {
    useOutlineLevels: /\\u\b/.test(instr),
    hyperlinks: /\\h\b/.test(instr),
    hideInWeb: /\\z\b/.test(instr),
  };
  const oRange = rangeOf(instr.match(/\\o\s+"([^"]+)"/)?.[1]);
  if (oRange) sw.outlineRange = oRange;
  const nRange = rangeOf(instr.match(/\\n\s+"?([0-9-]+)"?/)?.[1]);
  if (nRange) sw.hidePageNumberRange = nRange;
  const sep = instr.match(/\\p\s+"([^"]*)"/)?.[1];
  if (sep !== undefined) sw.separator = sep;
  const t = instr.match(/\\t\s+"([^"]+)"/)?.[1];
  if (t) {
    const pairs = t.split(",");
    const map: Record<string, number> = {};
    for (let i = 0; i + 1 < pairs.length; i += 2) {
      const name = pairs[i]!.trim();
      const lvl = Number(pairs[i + 1]!.trim());
      if (name && lvl >= 1) map[name] = lvl;
    }
    if (Object.keys(map).length > 0) sw.customStyles = map;
  }
  const c = instr.match(/\\([ac])\s+(?:"([^"]+)"|([^\s\\]+))/);
  if (c) sw.captions = { label: (c[2] ?? c[3])!, ...(c[1] === "a" ? { textOnly: true as const } : {}) };
  return sw;
}

/** Synthesize a `TOC` field instruction from switches (inverse of
 *  parseTocInstruction; round-trips the switches it models). Switch order follows
 *  Word's own emit so a re-parse is stable. */
export function buildTocInstruction(sw: TocSwitches): string {
  const parts: string[] = ["TOC"];
  if (sw.outlineRange) parts.push(`\\o "${sw.outlineRange.from}-${sw.outlineRange.to}"`);
  if (sw.useOutlineLevels) parts.push("\\u");
  if (sw.customStyles && Object.keys(sw.customStyles).length > 0) {
    const t = Object.entries(sw.customStyles).map(([name, lvl]) => `${name},${lvl}`).join(",");
    parts.push(`\\t "${t}"`);
  }
  if (sw.hyperlinks) parts.push("\\h");
  if (sw.hidePageNumberRange) parts.push(`\\n "${sw.hidePageNumberRange.from}-${sw.hidePageNumberRange.to}"`);
  if (sw.separator !== undefined) parts.push(`\\p "${sw.separator}"`);
  if (sw.hideInWeb) parts.push("\\z");
  if (sw.captions) parts.push(`\\${sw.captions.textOnly ? "a" : "c"} "${sw.captions.label}"`);
  return ` ${parts.join(" ")} `;
}

/** Is `level` covered by an inclusive range (undefined range = no). */
export const inRange = (r: { from: number; to: number } | undefined, level: number): boolean =>
  !!r && level >= r.from && level <= r.to;

// ---------------------------------------------------------------------------
// Heading detection (shared by the editor's TOC generation and the headless
// route) — robust to opaque style ids: tries the effective outline level, then
// the resolved style NAME ("Heading 1"), then a `namedStyle` like "heading1",
// then \t custom-style mappings.

/** The friendly name of a style id, following basedOn (for opaque numeric ids). For a
 *  whole document: each style is looked at once. */
export function styleNames(doc: Document): (id: string | undefined) => string | undefined {
  const byId = new Map((doc.stylesheet?.styles ?? []).map((s) => [s.id, s]));
  const headings = new Map<string, string | undefined>(); // the heading's name that each comes to
  return (id) => {
    if (!id) return undefined;
    const path: string[] = [];
    let cur = byId.get(id);
    let found: string | undefined;
    while (cur && !headings.has(cur.id)) {
      headings.set(cur.id, undefined);
      path.push(cur.id);
      if (cur.name && /^\s*heading\s*\d/i.test(cur.name)) {
        found = cur.name;
        break;
      }
      cur = cur.basedOn ? byId.get(cur.basedOn) : undefined;
    }
    found ??= cur && headings.get(cur.id);
    for (const p of path) headings.set(p, found);
    return found ?? byId.get(id)?.name;
  };
}

/** TOC level (1-based) for a paragraph, or null if it's not a heading. For all of a
 *  document's paragraphs, give each call the same `nameOf`. */
export function tocHeadingLevel(p: Paragraph, doc: Document, sw?: TocSwitches, nameOf = styleNames(doc)): number | null {
  const named = p.style.namedStyle;
  // \t custom styles (match by opaque id or by friendly name).
  if (sw?.customStyles && named) {
    const lv = sw.customStyles[named] ?? sw.customStyles[nameOf(named) ?? ""];
    if (lv) return lv;
  }
  if (p.style.outlineLevel !== undefined) return p.style.outlineLevel + 1;
  return levelOfStyle(named, nameOf);
}

/** The level (1-based) of a heading style, by its id or name or one it is based on. */
function levelOfStyle(styleId: string | undefined, nameOf: (id: string | undefined) => string | undefined): number | null {
  const direct = styleId?.match(/^heading\s*(\d)$/i);
  if (direct) return Number(direct[1]);
  const m = nameOf(styleId)?.match(/^\s*heading\s*(\d)/i);
  return m ? Number(m[1]) : null;
}

/** The level of each of a document's styles that is one of headings. */
export function headingLevels(doc: Document): (styleId: string | undefined) => number | null {
  const nameOf = styleNames(doc);
  const levels = new Map<string | undefined, number | null>();
  return (id) => {
    let level = levels.get(id);
    if (level === undefined) levels.set(id, (level = levelOfStyle(id, nameOf)));
    return level;
  };
}

/** All TOC-eligible headings in document order (body + table cells), honoring the
 *  switches' `\o` range (when present) and `maxLevel`. */
export function detectTocHeadings(
  doc: Document,
  sw?: TocSwitches,
  maxLevel = 3,
): { block: Paragraph; level: number }[] {
  const cap = sw?.outlineRange?.to ?? maxLevel;
  const out: { block: Paragraph; level: number }[] = [];
  const nameOf = styleNames(doc);
  for (const p of bodyParagraphs(doc)) {
    const level = tocHeadingLevel(p, doc, sw, nameOf);
    if (level === null || level < 1 || level > cap) continue;
    if (sw?.outlineRange && (level < sw.outlineRange.from || level > sw.outlineRange.to)) continue;
    out.push({ block: p, level });
  }
  return out;
}

// ---------------------------------------------------------------------------
// Imported-TOC unification: an imported TOC field flattens to plain paragraphs
// (label + "#anchor" hyperlink + cached "\t<number>" text). To round-trip it as a
// LIVE field on export, mark those paragraphs as tocEntry and STRIP the cached
// number text — so the number becomes layout-driven (paint decoration), exactly
// like an editor-created TOC, and export wraps it in a real TOC/PAGEREF field.

/** The tab and page number a contents entry ends in: 12, iv, B. The number is group 1, the
 *  blanks after it group 3. */
export const TOC_ENTRY_NUMBER = /\t(\d+|(?=[ivxlc])c{0,3}(?:xc|xl|l?x{0,3})(?:ix|iv|v?i{0,3})|(?=[IVXLC])C{0,3}(?:XC|XL|L?X{0,3})(?:IX|IV|V?I{0,3})|([a-zA-Z])\2*)(\s*)$/;

/** Mark a document's imported TOC entries as tocEntry and strip their cached page
 *  numbers. Gated by the caller (only when a TOC field exists). Returns the count.
 *  An entry is a body paragraph with a "#anchor" link resolving to a bookmarked
 *  block plus a trailing "\t<number>"; level is inferred from its left indent.
 *  `tocIds` says by block id which entries belong to another list (Document.tocs). */
export function markImportedTocEntries(doc: Document, indentStepPx = 20, tocIds?: ReadonlyMap<string, string>): number {
  if (!doc.bookmarks) return 0;
  const markers = listMarkers(doc);
  const contentWidthPx = doc.section.pageWidthPx - doc.section.marginPx.left - doc.section.marginPx.right;
  let count = 0;
  for (const b of doc.blocks) {
    if (b.kind !== "paragraph" || b.style.tocEntry) continue;
    const anchor = b.runs.find((r) => r.style.link?.startsWith("#"))?.style.link?.slice(1);
    if (!anchor) continue;
    const targetId = doc.bookmarks[anchor]?.start.blockId;
    if (!targetId) continue;
    const full = textOfRuns(b.runs);
    const m = full.match(TOC_ENTRY_NUMBER);
    if (!m) continue;
    b.runs = sliceRuns(b.runs, 0, full.length - m[0].length); // drop "\t<number>"
    if (b.runs.length === 0) b.runs = [{ text: "", style: { ...TOC_BASE_CHAR } }];
    const level = Math.min(9, Math.max(1, Math.round((b.style.indentLeftPx || 0) / indentStepPx) + 1));
    const number = markers.get(targetId);
    const tocId = tocIds?.get(b.id);
    b.style.tocEntry = {
      targetId, level,
      ...(tocId !== undefined ? { tocId } : {}),
      ...(number && /^\s/.test(full.slice(number.length)) && full.startsWith(number) ? { number } : {}),
    };
    // Right-aligned dot leader so the painted/exported number aligns (if none set).
    if (!b.style.tabStops?.length && contentWidthPx > 0) {
      b.style.tabStops = [{ posPx: contentWidthPx, align: "right", leader: "dot" }];
    }
    b.revision++;
    count++;
  }
  return count;
}

// ---------------------------------------------------------------------------
// Generation options — everything that used to be hardcoded in
// buildTocParagraphs, exposed so the editor AND the backend route can pass it.

export interface TocLevelStyle {
  char?: Partial<CharStyle>;
  para?: Partial<ParaStyle>;
}

/** TOC entries default to the body font/color, one notch smaller. */
const TOC_BASE_CHAR: CharStyle = { ...DEFAULT_CHAR_STYLE, fontSizePx: 13 };

/** Per-level left-indent step (px) when none is supplied via TocOptions. */
const TOC_INDENT_STEP_PX = 20;

/** Resolve the char + paragraph style for a TOC entry at `level`. Precedence:
 *  built-in defaults < the document's own TOC style (`inherit`, from its TOC field
 *  paragraph) < caller `TocOptions`. When `inherit` is given we DON'T impose the
 *  built-in level-1 bold / size bumps — we respect the document's look (matching the
 *  source Word doc); without it, the editor's default look is used. The para carries
 *  the right-aligned leader tab stop (callers add `tocEntry`). */
export function tocEntryStyle(
  opts: TocOptions,
  level: number,
  contentWidthPx: number,
  inherit?: { char?: CharStyle | undefined; para?: ParaStyle | undefined },
): { char: CharStyle; para: ParaStyle } {
  const indentStep = opts.indentStepPx ?? TOC_INDENT_STEP_PX;
  const leader = opts.leader ?? "dot";
  // Shared paragraph base for every entry, before indent + per-level overrides.
  const paraBase = { align: "left", lineHeight: 1.5, spaceBeforePx: 0, spaceAfterPx: 2, indentFirstLinePx: 0 } as const;
  let char: CharStyle;
  let para: ParaStyle;
  if (inherit && (inherit.char || inherit.para)) {
    char = { ...TOC_BASE_CHAR, ...inherit.char, ...opts.baseChar, ...opts.levels?.[level]?.char };
    const baseIndent = inherit.para?.indentLeftPx ?? 0;
    para = {
      ...paraBase,
      ...inherit.para,
      indentLeftPx: baseIndent + (level - 1) * indentStep,
      ...opts.levels?.[level]?.para,
    };
  } else {
    const base = { ...TOC_BASE_CHAR, ...opts.baseChar };
    char = { ...base, fontSizePx: level === 1 ? 14 : 13, bold: level === 1, ...opts.levels?.[level]?.char };
    para = {
      ...paraBase,
      indentLeftPx: (level - 1) * indentStep, ...opts.levels?.[level]?.para,
    };
  }
  for (const key of ["sectionBreak", "pageBreakBefore", "pageBreakOnly", "columnBreakBefore", "markShown"] as const) delete para[key]; // of one place, not of every entry
  if (para.carried) {
    const { [READ_TARGET]: _, [READ_UNLISTED]: __, ...carried } = para.carried;
    para.carried = carried;
  }
  if (leader !== "none" && contentWidthPx > 0) para.tabStops = [{ posPx: contentWidthPx, align: "right", leader }];
  else delete para.tabStops; // leader:"none" overrides any inherited leader tab
  return { char, para };
}

/** The TOC title paragraph's resolved styles, or null when titles are disabled. Without a text in `opts` it is `text`. */
export function tocTitleStyle(opts: TocOptions, text = "Table of Contents"): { text: string; char: CharStyle; para: ParaStyle } | null {
  if (opts.title === null) return null;
  const t = opts.title ?? {};
  const base = { ...TOC_BASE_CHAR, ...opts.baseChar };
  return {
    text: t.text ?? text,
    char: { ...base, fontSizePx: 20, bold: true, ...t.char },
    para: {
      align: "left", lineHeight: 1.4, spaceBeforePx: 8, spaceAfterPx: 12,
      indentFirstLinePx: 0, indentLeftPx: 0, namedStyle: t.namedStyle ?? "tocTitle", ...t.para,
    },
  };
}

export interface TocOptions {
  /** TOC title paragraph; null to skip it. Omitted: one for contents that are new in the editor, none where the
   *  document has a place for them. Without `text` it is "Table of Contents", in a Ukrainian document "Зміст". */
  title?: { text?: string; char?: Partial<CharStyle>; para?: Partial<ParaStyle>; namedStyle?: string } | null;
  /** Base char style applied to every entry before per-level overrides. */
  baseChar?: Partial<CharStyle>;
  /** Per-level (1-based) style overrides. */
  levels?: Record<number, TocLevelStyle>;
  /** Deepest heading level to include (default 3). */
  maxLevel?: number;
  /** Per-level left indent step in px (default 20). */
  indentStepPx?: number;
  /** Dot-leader between label and page number (default "dot"). */
  leader?: "dot" | "dash" | "underscore" | "none";
  /** Show page numbers (default true). */
  includePageNumbers?: boolean;
  /** Emit entries as hyperlinks (default true). */
  hyperlink?: boolean;
}

// ---------------------------------------------------------------------------
// TOC generation — entries are REAL paragraphs tagged with `tocEntry` (so they
// lay out, paint, hit-test, and export as a live field for free). Page numbers
// are paint-only: the layout engine resolves each entry's number per relayout,
// so they never go stale. Shared by the editor (insertTocCmd) and the headless
// PDF/DOCX render path.

const TOC_LEVELS = 3;

/** What the contents have to say of a heading. */
export interface ContentsLine {
  targetId: string;
  level: number;
  text: string;
  /** Its number in a list. */
  number?: string;
}

/** A line for each heading that the contents of this document list. */
export function contentsLines(doc: Document, deepest?: number): ContentsLine[] {
  // Honor the document's own TOC field switches (\o level range, \t custom styles, …)
  // so a C#-emitted ` TOC \o "1-5" ` lists all five levels, not the default three.
  const sw = doc.tocInstruction ? parseTocInstruction(doc.tocInstruction) : undefined;
  const markers = listMarkers(doc);
  // Scan body AND table-cell paragraphs so headings inside tables are listed.
  return detectTocHeadings(doc, sw, deepest ?? sw?.outlineRange?.to ?? TOC_LEVELS).flatMap(({ block, level }) => {
    const text = displayText(doc, block, true).replace(/\v/g, " ").trim();
    const number = markers.get(block.id);
    return text.length > 0 ? [{ targetId: block.id, level, text, ...(number ? { number } : {}) }] : [];
  });
}

const entryOf = ({ targetId, level, text, number }: ContentsLine, char: CharStyle, para: ParaStyle): Paragraph => ({
  kind: "paragraph", id: freshId(), revision: 0,
  runs: [{ text: number ? `${number}\u2002${text}` : text, style: char }],
  style: { ...para, tocEntry: { targetId, level, ...(number ? { number } : {}) } },
});

/** Build TOC paragraphs (optional title + one entry per heading) from a document's
 *  headings. Every hardcoded look is an overridable `TocOptions` default. The page
 *  number is paint-only (layout post-pass); a right-aligned dot-leader tab stop
 *  right-aligns it. Mutates nothing. */
export function buildTocParagraphs(doc: Document, opts: TocOptions = {}): Paragraph[] {
  const contentWidthPx = doc.section.pageWidthPx - doc.section.marginPx.left - doc.section.marginPx.right;

  // Inherit the document's own TOC styling from the TOC field's paragraph (its pStyle,
  // e.g. "TOC 1", resolved on import → the doc's intended font/size/indent). Absent for
  // an editor-inserted TOC in a doc with no TOC field → the built-in default look.
  const anchor = doc.tocAnchorBlockId
    ? doc.blocks.find((b): b is Paragraph => b.kind === "paragraph" && b.id === doc.tocAnchorBlockId)
    : undefined;
  const inherit = anchor ? { char: anchor.runs[0]?.style, para: anchor.style } : undefined;
  // The built-in look is kerned where the document's text is.
  const kerningMinPx = !inherit && doc.stylesheet ? resolveStyle(doc.stylesheet, doc.stylesheet.defaultStyleId).char.kerningMinPx : undefined;
  if (kerningMinPx !== undefined) opts = { ...opts, baseChar: { kerningMinPx, ...opts.baseChar } };

  const out: Paragraph[] = [];

  // Title: an explicit opts.title wins; otherwise add the default title only when we're
  // NOT filling an existing TOC field (a doc with a TOC field usually has its own title
  // heading already, so a generated one would duplicate it).
  const wantTitle = opts.title !== undefined ? opts.title !== null : anchor === undefined;
  if (wantTitle) {
    const title = tocTitleStyle(opts, isUkrainian(doc) ? "Зміст" : undefined);
    if (title) {
      out.push({
        kind: "paragraph", id: freshId(), revision: 0,
        runs: [{ text: title.text, style: title.char }],
        style: title.para,
      });
    }
  }

  for (const line of contentsLines(doc, opts.maxLevel)) {
    const { char, para } = tocEntryStyle(opts, line.level, contentWidthPx, inherit);
    out.push(entryOf(line, char, para));
  }
  return out;
}

/** Is it a line of the table of contents, and not of a list of captions? */
export const isContentsEntry = (b: Block): b is Paragraph => b.kind === "paragraph" && b.style.tocEntry !== undefined && b.style.tocEntry.tocId === undefined;

const oneSpace = (text: string): string => text.replace(/\s+/g, " ").trim();

/** Where the text of a line begins, after its number. */
function labelStart(e: Paragraph): number {
  const [stored, number] = [textOfRuns(e.runs), e.style.tocEntry?.number];
  return number && stored.startsWith(number) ? number.length + (/^\s/.test(stored.slice(number.length)) ? 1 : 0) : 0;
}

/** Was it read from a file? Such a line has a link of its own, one made here has none. What it says
 *  can differ from its heading on purpose: Word leaves footnote numbers out, and people correct it. */
const isReadLabel = (e: Paragraph, from: number): boolean => sliceRuns(e.runs, from, textOfRuns(e.runs).length).some((r) => r.style.link?.startsWith("#"));

const unlinked = ({ link: _, ...style }: CharStyle): CharStyle => style;

/** In `carried` of a line that came with a file: what its heading or caption said there, and which
 *  ones the list left out. A list of Word may differ from them on purpose, so only what has changed
 *  since makes it out of date. A line that is updated has the first in its text as well: what the
 *  heading said then. */
const READ_TARGET = "cw:target";
export const READ_UNLISTED = "cw:unlisted";
const said = (text: string | undefined): string => oneSpace(text ?? "").slice(0, 300);

/** What a list has to say, by paragraph: the headings, or for a list of captions (of any label)
 *  the captions. */
function listedTexts(doc: Document, tocId: string | undefined): Map<string, string> {
  if (tocId === undefined) return new Map(contentsLines(doc).map((l) => [l.targetId, l.text]));
  const isCaption = (p: Paragraph): boolean => p.runs.some((r) => r.style.fieldId !== undefined && doc.fields?.[r.style.fieldId]?.spec?.type === "SEQ");
  return new Map(bodyParagraphs(doc).filter(isCaption).map((p) => [p.id, displayText(doc, p, true)]));
}

const linesOfList = (doc: Document, tocId: string | undefined): Paragraph[] =>
  doc.blocks.filter((b): b is Paragraph => b.kind === "paragraph" && b.style.tocEntry !== undefined && b.style.tocEntry.tocId === tocId);

/** Note in the lists of a document that was just read what they lead to. Changes `doc`. */
export function rememberListed(doc: Document): void {
  for (const tocId of [undefined, ...Object.keys(doc.tocs ?? {})]) {
    const entries = linesOfList(doc, tocId).filter((e) => e.style.tocEntry!.targetId !== "");
    if (entries.length === 0) continue;
    const now = listedTexts(doc, tocId);
    const targets = new Set(entries.map((e) => e.style.tocEntry!.targetId));
    const unlisted = [...now.keys()].filter((id) => !targets.has(id));
    entries.forEach((e, i) => {
      // At each line, as any of them may go; at fewer if it would take much room.
      const more = i < 20_000 / unlisted.length ? { [READ_UNLISTED]: unlisted.join(" ") } : {};
      e.style.carried = { ...e.style.carried, [READ_TARGET]: said(now.get(e.style.tocEntry!.targetId)), ...more };
    });
  }
}

const readTarget = (e: Paragraph): string | undefined =>
  e.style.carried?.[READ_TARGET] === undefined ? undefined : e.runs.map((r) => r.style.carried?.[READ_TARGET]).find((t) => t !== undefined) ?? e.style.carried[READ_TARGET];

/** The style for the new text of a line, with a note of it if the line came with a file. */
const noted = (e: Paragraph, style: CharStyle, text: string): CharStyle =>
  readTarget(e) === undefined ? style : { ...style, carried: { ...style.carried, [READ_TARGET]: said(text) } };

/** What has changed since a list was read from a file. One made here has it all to say. */
export function sinceRead(doc: Document, tocId: string | undefined, now = listedTexts(doc, tocId)): { madeHere: boolean; isChanged(e: Paragraph): boolean; isNew(targetId: string): boolean } {
  const entries = linesOfList(doc, tocId);
  const madeHere = !entries.some((e) => isReadLabel(e, 0) || readTarget(e) !== undefined);
  const unlisted = entries.map((e) => e.style.carried?.[READ_UNLISTED]).find((ids) => ids !== undefined)?.split(" ");
  return {
    madeHere,
    isChanged: (e) => readTarget(e) !== undefined && readTarget(e) !== said(now.get(e.style.tocEntry!.targetId)),
    isNew: (id) => madeHere || (unlisted !== undefined && !unlisted.includes(id)),
  };
}

/** Do the contents say something else than the headings, other than they did in the file they came with? */
export function contentsOutdated(doc: Document): boolean {
  const entries = doc.blocks.filter(isContentsEntry);
  if (entries.length === 0) return false;
  const order = (ids: string[]): string => ids.join(" ");
  return contentsOps(doc, [doc], doc).length > 0 ||
    (sinceRead(doc, undefined).madeHere && order(entries.map((e) => e.style.tocEntry!.targetId)) !== order(contentsLines(doc).map((l) => l.targetId)));
}

/** Do the contents say anything else than the headings, also where the file they came with had it otherwise? */
export function contentsDiffer(doc: Document): boolean {
  const entries = doc.blocks.filter(isContentsEntry);
  const of = (targetId: string, level: number, text: string): string => `${level} ${targetId} ${oneSpace(text)}`;
  const says = entries.map((e) => of(e.style.tocEntry!.targetId, e.style.tocEntry!.level, textOfRuns(e.runs).slice(labelStart(e))));
  return entries.length > 0 && says.join("\n") !== contentsLines(doc).map((l) => of(l.targetId, l.level, l.text)).join("\n");
}

/** The ops that let the contents of `doc` go along with its headings when suggestions have been
 *  settled in it. `views` are the same document with them open, and settled the other way. A
 *  line that says what its heading says in one of them says what it says now; one that says
 *  anything else was written by hand, or is out of date anyway. With `agreed`, somebody asked for
 *  it: the lines say what the headings say there, except where a file had it otherwise. */
export function contentsOps(doc: Document, views: readonly Document[], agreed?: Document): Op[] {
  const entries = doc.blocks.filter(isContentsEntry);
  const lines = contentsLines(agreed ?? doc);
  const all = [lines, ...views.map((v) => contentsLines(v))].map((ls) => new Map(ls.map((l) => [l.targetId, l])));
  const now = all[0]!;
  const width = doc.section.pageWidthPx - doc.section.marginPx.left - doc.section.marginPx.right;
  /** A line that looks like the others of its level. */
  const entry = (line: ContentsLine): Paragraph => {
    // The level of a line from a file is a guess from its indent.
    const like = entries.find((e) => all.every((v) => v.get(e.style.tocEntry!.targetId)?.level === line.level)) ?? entries.find((e) => e.style.tocEntry!.level === line.level);
    const own = like && { char: unlinked(like.runs[0]!.style), para: like.style };
    const { char, para } = tocEntryStyle(own ? { levels: { [line.level]: own } } : {}, line.level, width);
    if (own) Object.assign(para, own.para.tabStops ? { tabStops: own.para.tabStops } : {});
    return { ...entryOf(line, char, para), id: `toc-${line.targetId}` };
  };
  const since = sinceRead(doc, undefined, new Map(lines.map((l) => [l.targetId, l.text])));
  const ops: Op[] = [];
  const order = doc.blocks.map((b) => b.id);
  const place = new Map<string, Paragraph>(); // by heading
  let follow = agreed !== undefined;
  for (const e of entries) {
    const { targetId, level } = e.style.tocEntry!;
    const [stored, from] = [textOfRuns(e.runs), labelStart(e)];
    const label = oneSpace(stored.slice(from));
    const line = now.get(targetId);
    const own = agreed !== undefined && !isReadLabel(e, from) && readTarget(e) === undefined;
    if (!all.some((v) => oneSpace(v.get(targetId)?.text ?? "") === label) && !own && !(agreed && since.isChanged(e))) {
      if (line) place.set(targetId, e);
      continue;
    }
    follow = true;
    if (!line) {
      if (e.style.sectionBreak || order.length === 1) continue;
      ops.push({ type: "removeBlock", blockId: e.id });
      order.splice(order.indexOf(e.id), 1);
    } else if (line.level !== level && ((agreed && since.madeHere) || all.some((v) => v.get(targetId)?.level === level))) {
      const fresh = { ...entry(line), id: e.id };
      if (e.style.carried) fresh.style.carried = e.style.carried;
      keepTocBreaks([e], [fresh]);
      const unset = (Object.keys(e.style) as (keyof ParaStyle)[]).filter((k) => fresh.style[k] === undefined);
      ops.push({ type: "setParaStyle", blockId: e.id, patch: fresh.style, unset }, { type: "setRuns", blockId: e.id, runs: fresh.runs.map((r) => ({ ...r, style: noted(e, r.style, line.text) })), range: { start: 0, end: stored.length } });
      place.set(targetId, fresh);
    } else {
      place.set(targetId, e);
      if (label === oneSpace(line.text)) continue;
      const { style } = sliceRuns(e.runs, from, stored.length)[0] ?? e.runs[0]!;
      ops.push({ type: "setRuns", blockId: e.id, runs: [{ text: line.text, style: noted(e, unlinked(style), line.text) }], range: { start: from, end: stored.length } });
    }
  }
  if (!follow) return ops;
  // Headings that weren't there in one of the views may have no line yet.
  let index = Math.min(...entries.map((e) => order.indexOf(e.id)).filter((i) => i >= 0), order.length);
  for (const line of lines) {
    const own = place.get(line.targetId);
    if (own) index = order.indexOf(own.id) + 1;
    else if ((all.some((v) => !v.has(line.targetId)) || (agreed && since.isNew(line.targetId))) && !order.includes(`toc-${line.targetId}`)) {
      const fresh = entry(line);
      ops.push({ type: "insertBlock", index, block: fresh });
      order.splice(index++, 0, fresh.id);
    }
  }
  return ops;
}

/** Give the new paragraphs of a list the breaks before and after the ones they replace. */
export function keepTocBreaks(old: Paragraph[], fresh: Paragraph[]): void {
  const first = fresh[0];
  const last = fresh[fresh.length - 1];
  if (!first || !last) return;
  if (old[0]?.style.pageBreakBefore) first.style.pageBreakBefore = true;
  if (old[0]?.style.columnBreakBefore) first.style.columnBreakBefore = true;
  const end = old.filter((p) => p.style.sectionBreak).at(-1);
  if (end) last.style.sectionBreak = end.style.sectionBreak;
}

/** Fill an EMPTY TOC field: build entries from the document's headings and splice
 *  them at the captured field location (`doc.tocAnchorBlockId`). Page numbers stay
 *  paint-only — the layout engine resolves them on render. Returns a NEW doc (input
 *  not mutated).
 *
 *  If the TOC field ALREADY has entries (imported and marked as `tocEntry`), they are
 *  PRESERVED untouched — they carry the source document's own styling and their page
 *  numbers are recomputed by layout, so rebuilding from headings (with our defaults)
 *  would only throw the author's TOC away. No headings / nowhere to anchor → unchanged. */
export function generateTocIntoDoc(
  model: Document,
  opts: TocOptions = {},
): { doc: Document; generated: number; headings: number } {
  const doc = soundDocument(model);
  // Already populated (e.g. a Word/C#-rendered TOC) → keep it as-is.
  if (doc.blocks.some((b) => b.kind === "paragraph" && b.style.tocEntry && b.style.tocEntry.tocId === undefined)) {
    return { doc, generated: 0, headings: 0 };
  }
  if (doc.tocAnchorBlockId === undefined) return { doc, generated: 0, headings: 0 };
  const at = doc.blocks.findIndex((b) => b.id === doc.tocAnchorBlockId);
  if (at < 0) return { doc, generated: 0, headings: 0 };

  const fresh = buildTocParagraphs(doc, opts);
  const headings = fresh.reduce((n, p) => n + (p.style.tocEntry ? 1 : 0), 0);
  if (headings === 0) return { doc, generated: 0, headings: 0 };

  keepTocBreaks([doc.blocks[at] as Paragraph], fresh);
  const blocks = [...doc.blocks];
  blocks.splice(at, 1, ...fresh); // replace the empty TOC field paragraph
  return { doc: { ...doc, blocks }, generated: headings, headings };
}
