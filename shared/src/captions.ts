// Captions, what a cross-reference can point at, and numbered headings: finding them in a
// document, and the pieces that commands and dialogs put together. What their numbers are
// is worked out in references.ts.

import type { Block, Document, EquationBlock, FieldSpec, Paragraph, Run, TableBlock } from "./model/document";
import { DEFAULT_CHAR_STYLE } from "./model/defaults";
import type { ListDefinition, ListLevel, ListNumberFormat } from "./model/lists";
import type { NamedStyle, Stylesheet } from "./model/stylesheet";
import { resolveStyle } from "./model/stylesheet";
import { bodyParagraphs, saidByRuns, textOfRuns } from "./model/text";
import { freshId } from "./ids";
import { isDerivedField, listMarkers, resolveReferences } from "./references";
import { parseTocInstruction, styleNames, tocEntryStyle, tocHeadingLevel, type TocOptions } from "./toc";

/** Labels every document offers. */
export const CAPTION_LABELS: readonly string[] = ["Figure", "Table", "Equation"];
/** What a document in Ukrainian offers before them. */
const UKRAINIAN_LABELS = { figure: "Рис.", table: "Таблиця" };
/** Others that are in use there. */
const ALSO_UKRAINIAN = { figure: "Рисунок", table: "Табл." };
/** The style of captions, as Word names it. */
export const CAPTION_STYLE_ID = "Caption";

/** The name of a label's sequence, as Word makes it: "Fig." keeps its full stop, and a blank becomes "_". */
export const sequenceName = (label: string): string => {
  const name = label.trim().replace(/[^\p{L}\p{N}.]+/gu, "_");
  return /^\p{L}/u.test(name) ? name : `_${name}`;
};
/** A sequence's name as people read it. */
export const labelOfSequence = (name: string): string => name.replace(/_/g, " ").trim();

/** Is this the style of captions? Its name is the same in every Word, its id isn't. */
export const isCaptionStyle = (doc: Document, styleId: string | undefined): boolean =>
  styleId !== undefined &&
  (styleId === CAPTION_STYLE_ID || doc.stylesheet?.styles.find((s) => s.id === styleId)?.name.toLowerCase() === "caption");

/** A stylesheet that has the style of captions: this one, or with Word's added. */
export function withCaptionStyle(sheet: Stylesheet): { sheet: Stylesheet; style: NamedStyle } {
  const has = sheet.styles.find((s) => s.id === CAPTION_STYLE_ID || s.name.toLowerCase() === "caption");
  if (has) return { sheet, style: has };
  const style: NamedStyle = {
    id: CAPTION_STYLE_ID, name: "caption", basedOn: sheet.defaultStyleId,
    char: { fontSizePx: 12, italic: true, color: "#44546a" }, para: { spaceAfterPx: 13 },
  };
  return { sheet: { ...sheet, styles: [...sheet.styles, style] }, style };
}

/** What stands between the number of the chapter and that of the caption: "2-1" or "2.1". */
export type CaptionNumberSeparator = "-" | ".";
/** What stands between a caption's number and its text. */
export type CaptionTitleSeparator = ": " | ". " | " – ";
export interface CaptionSeparators {
  numberSeparator: CaptionNumberSeparator;
  titleSeparator: CaptionTitleSeparator;
}
export const DEFAULT_CAPTION_SEPARATORS: Readonly<CaptionSeparators> = { numberSeparator: "-", titleSeparator: ": " };

/** A caption's text with what stands before it, unless it brings its own. */
export const captionTextAfterNumber = (text: string, separator: CaptionTitleSeparator = DEFAULT_CAPTION_SEPARATORS.titleSeparator): string => {
  const t = text.trim();
  return t === "" ? "" : /^[:.,;)\-–—]/.test(t) ? (/^[–—-]/.test(t) ? ` ${t}` : t) : `${separator}${t}`;
};

const sameLabel = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase();

/** The same for "Рис.", "Рис" and "Рис_": earlier versions and other programs don't keep every
 *  sign of a label in the name of its sequence. */
export const labelKey = (label: string): string => label.replace(/[^\p{L}\p{N}]+/gu, "_").replace(/^_|_$/g, "").toLowerCase();

/** Is this document in Ukrainian? What is written says so, as programs mark text by the keyboard;
 *  one without any text yet is in the language that it is set up for. Unlike documentLanguage()
 *  this doesn't take other Cyrillic text for Ukrainian, and reads what is in tables. */
export function isUkrainian(doc: Document): boolean {
  let [latin, cyrillic, ukrainian, others] = [0, 0, 0, 0];
  let marked: string | undefined; // as the text is, or as an empty paragraph is
  let setUp: string | undefined;
  for (const p of bodyParagraphs(doc)) {
    for (const r of p.runs) {
      setUp ??= r.style.lang?.val;
      if (r.style.fieldId !== undefined || !/\p{L}/u.test(r.text)) continue;
      marked ??= r.style.lang?.val;
      latin += r.text.match(/[a-z]/gi)?.length ?? 0;
      cyrillic += r.text.match(/[\u0400-\u04FF]/g)?.length ?? 0;
      ukrainian += r.text.match(/[іїєґ]/gi)?.length ?? 0;
      others += r.text.match(/[ыэъёәқңғүұһө]/gi)?.length ?? 0;
    }
    if (latin + cyrillic > 3000) break;
  }
  if (latin + cyrillic === 0) {
    const { stylesheet: sheet } = doc;
    return /^uk\b/i.test(setUp ?? (sheet && resolveStyle(sheet, sheet.defaultStyleId).char.lang?.val) ?? "");
  }
  if (cyrillic <= latin) return false;
  if (/^uk\b/i.test(marked ?? "")) return ukrainian >= others;
  return ukrainian > others && (marked === undefined || /^(en|de|fr|ru)\b/i.test(marked)); // "і" is in Belarusian and Kazakh too
}

/** The body's captions as they are stored: without working out what they read now. */
const storedCaptions = (doc: Document): Omit<CaptionInfo, "text">[] =>
  Object.values(doc.fields ?? {}).some((f) => f?.spec?.type === "SEQ") ? bodyParagraphs(doc).flatMap((p) => captionIn(doc, p) ?? []) : [];

/** The usual labels in the document's language, and those that it has used. */
export function captionLabels(doc: Document): string[] {
  const own = isUkrainian(doc) ? Object.values(UKRAINIAN_LABELS) : [];
  const usual = [...own, ...CAPTION_LABELS];
  const may = new Set(own.map(labelKey)); // be written otherwise: "Рис" without a full stop
  const labels = new Map(usual.map((l) => [labelKey(l), l]));
  // As it is written in front of the number: its sequence may lack the full stop.
  for (const c of storedCaptions(doc)) {
    const key = labelKey(c.sequence);
    const written = writtenLabel(c);
    if ((!labels.has(key) || may.has(key)) && labelKey(written) === key) labels.set(key, written);
  }
  for (const f of Object.values(doc.fields ?? {})) {
    if (f?.spec?.type !== "SEQ" || !isDerivedField(f.spec)) continue;
    const key = labelKey(f.spec.label);
    if (!labels.has(key)) labels.set(key, labelOfSequence(f.spec.label));
  }
  return [...labels.values()];
}

/** What is written in front of a caption's number: "Fig." */
const writtenLabel = (c: Omit<CaptionInfo, "text">): string => textOfRuns(c.paragraph.runs).slice(0, c.numberStart).trim();

/** Does a list of this sequence have this caption in it? Also where the two are named in different
 *  ways for the same label: earlier versions called the sequence of "Fig." "Fig_". */
const isListed = (c: Omit<CaptionInfo, "text">, sequence: string): boolean => {
  if (sameLabel(c.sequence, sequence)) return true;
  if (labelKey(c.sequence) !== labelKey(sequence)) return false;
  const name = sequenceName(writtenLabel(c));
  return [name, name.replace(/[._]+/g, "_")].some((n) => sameLabel(n, sequence));
};

/** The sequence that captions with this label count in: the first one that they have in this
 *  document already, or that a list of them looks for, which a file may spell otherwise; or a new one. */
export function sequenceOf(doc: Document, label: string): string {
  const own = sequenceName(label);
  const among = (names: string[]): string | undefined => {
    const same = names.filter((s) => labelKey(s) === labelKey(label));
    return same.find((s) => sameLabel(s, own)) ?? same[0];
  };
  const captions = storedCaptions(doc);
  return captions.find((c) => labelKey(c.sequence) === labelKey(label) && sameLabel(writtenLabel(c), label.trim()))?.sequence
    ?? among(captions.map((c) => c.sequence))
    ?? among(Object.values(doc.tocs ?? {}).flatMap((t) => (typeof t?.instruction === "string" ? parseTocInstruction(t.instruction).captions?.label ?? [] : [])))
    ?? own;
}

/** The label to begin with for a picture or a table: the last one that the document used of
 *  those that fit, or else the first in its language. */
export function usualCaptionLabel(doc: Document, kind: "figure" | "table"): string {
  const english = kind === "table" ? "Table" : "Figure";
  if (!isUkrainian(doc)) return english;
  const fit = [UKRAINIAN_LABELS[kind], ALSO_UKRAINIAN[kind], english].map(labelKey);
  const key = storedCaptions(doc).map((c) => labelKey(c.sequence)).filter((k) => fit.includes(k)).at(-1) ?? fit[0];
  return captionLabels(doc).find((l) => labelKey(l) === key) ?? english;
}

/** The separators to begin with for a caption with this label: those of the last one that has
 *  them, with the same label if there is one, or else what is usual in the document's language. */
export function usualCaptionSeparators(doc: Document, label: string): CaptionSeparators {
  const all = storedCaptions(doc);
  const nearest = [...all.filter((c) => labelKey(c.sequence) !== labelKey(label)), ...all.filter((c) => labelKey(c.sequence) === labelKey(label))];
  const out: CaptionSeparators = isUkrainian(doc) ? { numberSeparator: ".", titleSeparator: ". " } : { ...DEFAULT_CAPTION_SEPARATORS };
  for (const { paragraph, separator, numberEnd } of nearest) {
    if (separator === ".") out.numberSeparator = ".";
    else if (separator === "-" || separator === "\u2011") out.numberSeparator = "-"; // Word's own is one that doesn't break
    const title = textOfRuns(paragraph.runs).slice(numberEnd).match(/^(?:\s*([:.–—])|\s+(-)\s)\s*\S/);
    if (title) out.titleSeparator = title[1] === ":" ? ": " : title[1] === "." ? ". " : " – ";
  }
  return out;
}

/** A paragraph with a caption number in it. */
export interface CaptionInfo {
  paragraph: Paragraph;
  /** The sequence, such as "Figure". */
  sequence: string;
  /** What it reads now: "Figure 2-1: A bridge". */
  text: string;
  /** Where the number begins, with the chapter if it has one, and where it ends (model offsets). */
  numberStart: number;
  numberEnd: number;
  /** What stands between the chapter's number and its own, if it has one. */
  separator?: string;
}

function captionIn(doc: Document, p: Paragraph): Omit<CaptionInfo, "text"> | null {
  let at = 0;
  let chapter: number | undefined;
  let chapterEnd = 0;
  let found: { sequence: string; id: string; start: number; end: number } | undefined;
  for (const r of p.runs) {
    if (r.text === "") continue; // left by a number that was deleted, or that Enter came after
    const start = at;
    at += r.text.length;
    const id = r.style.fieldId;
    const spec = id !== undefined ? doc.fields?.[id]?.spec : undefined;
    if (found) {
      if (id !== found.id) break;
      found.end = at;
    } else if (id !== undefined && spec?.type === "SEQ" && isDerivedField(spec) && !spec.repeat) {
      found = { sequence: spec.label, id, start, end: at };
    } else if (spec?.type === "STYLEREF" && spec.number) {
      chapter ??= start;
      chapterEnd = at;
    }
    else if (/\s/.test(r.text)) chapter = undefined; // "2-" belongs to the number, "2 and " doesn't
  }
  if (!found) return null;
  const { sequence, start, end } = found;
  return {
    paragraph: p, sequence, numberStart: chapter ?? start, numberEnd: end,
    ...(chapter !== undefined ? { separator: textOfRuns(p.runs).slice(chapterEnd, start) } : {}),
  };
}

/** The captions of the body in reading order, or those that a list of this sequence has. */
export function captionsOf(doc: Document, sequence?: string): CaptionInfo[] {
  if (!Object.values(doc.fields ?? {}).some((f) => f?.spec?.type === "SEQ")) return [];
  const now = new Map(bodyParagraphs(resolveReferences(doc).doc).map((p) => [p.id, p]));
  return bodyParagraphs(doc).flatMap((p) => {
    const caption = captionIn(doc, p);
    if (!caption || (sequence !== undefined && !isListed(caption, sequence))) return [];
    return [{ ...caption, text: saidByRuns(now.get(p.id)!.runs).replace(/[\t\v]+/g, " ").trim() }];
  });
}

/** The caption that this paragraph is, or null. */
export const captionAt = (doc: Document, blockId: string): CaptionInfo | null =>
  captionsOf(doc).find((c) => c.paragraph.id === blockId) ?? null;

/** An equation with its number at the right margin. As Word users do it: a table without
 *  borders that has the equation in the middle and the number at the right, which every
 *  program shows alike. (Tab stops would need the equation to be inline, and so smaller.) */
export function numberedEquation(equation: EquationBlock, number: Paragraph, newId: () => string): TableBlock {
  const cell = (block: Block): TableBlock["rows"][number]["cells"][number] => ({ id: newId(), blocks: [block], borders: {}, vAlign: "center" });
  return {
    kind: "table", id: newId(), revision: 0, colFractions: [0.12, 0.76, 0.12],
    rows: [{
      props: { cantSplit: true },
      cells: [
        cell({ ...number, id: newId(), runs: [{ text: "", style: { ...number.runs[0]!.style } }] }),
        cell({ ...equation, align: "center" }), // keeps its id, so that somebody editing it still finds it
        cell({ ...number, style: { ...number.style, align: "right" } }),
      ],
    }],
  };
}

// ---------------------------------------------------------------------------
// Lists of captions

/** Stands in a list that has nothing to list. */
export const NO_CAPTIONS = "No captions found.";

/** The entries of the list `tocId` (a key of `Document.tocs`), one for each caption with
 *  its label. Always at least one paragraph: without captions, one that says so. */
export function buildCaptionList(doc: Document, tocId: string, instruction: string, opts: TocOptions = {}): Paragraph[] {
  const { captions } = parseTocInstruction(instruction);
  const width = doc.section.pageWidthPx - doc.section.marginPx.left - doc.section.marginPx.right;
  const { char, para } = tocEntryStyle({ ...opts, baseChar: { ...entryChar(doc), ...opts.baseChar } }, 1, width);
  const style = { ...char, bold: opts.levels?.[1]?.char?.bold ?? false };
  const entry = (targetId: string, text: string): Paragraph => ({
    kind: "paragraph", id: freshId(), revision: 0,
    runs: [{ text, style: { ...style } }],
    style: { ...para, tocEntry: { targetId, level: 1, tocId } },
  });
  const entries = captionsOf(doc, captions?.label ?? "").flatMap((c) => {
    const text = captions?.textOnly ? captionTail(c) : c.text;
    return text ? [entry(c.paragraph.id, text)] : [];
  });
  return entries.length > 0 ? entries : [entry("", NO_CAPTIONS)];
}

/** What follows the number and its separator. */
const captionTail = (c: CaptionInfo): string => textOfRuns(c.paragraph.runs).slice(c.numberEnd).replace(/^[\s:.\-–—]+/, "").replace(/\v/g, " ").trimEnd();

const entryChar = (doc: Document): Partial<Run["style"]> => {
  const sheet = doc.stylesheet;
  return sheet ? resolveStyle(sheet, sheet.defaultStyleId).char : {};
};

// ---------------------------------------------------------------------------
// Targets of cross-references

export type ReferenceKind = "heading" | "numbered" | "caption" | "footnote" | "endnote" | "bookmark";

/** Something in the document that a cross-reference can point at. */
export interface ReferenceTarget {
  kind: ReferenceKind;
  /** The sequence of a caption. */
  sequence?: string;
  /** Its text as it reads now, to choose it by. */
  text: string;
  /** Its number in a list, if it has one. */
  number?: string;
  /** A heading's level. */
  level?: number;
  /** Its paragraph, or a bookmark's name. */
  blockId: string;
  bookmark?: string;
  /** For a caption, its number; for a note, its mark (model offsets). */
  start?: number;
  end?: number;
}

/** What a cross-reference may point at, in reading order. `agreed` is the document with its
 *  suggestions accepted: it says how they are called. */
export function referenceTargets(doc: Document, agreed = doc): ReferenceTarget[] {
  const out: ReferenceTarget[] = [];
  const markers = listMarkers(agreed);
  const captions = new Map(captionsOf(doc).map((c) => [c.paragraph.id, c]));
  const now = new Map(bodyParagraphs(resolveReferences(agreed).doc).map((p) => [p.id, saidByRuns(p.runs).replace(/[\t\v]+/g, " ").trim()]));
  const noteText = (paras: Paragraph[] | undefined): string => (paras ?? []).map((p) => textOfRuns(p.runs)).join(" ").replace(/\v/g, " ").trim();
  const nameOf = styleNames(doc);
  for (const p of bodyParagraphs(doc)) {
    if (p.style.tocEntry) continue;
    const text = now.get(p.id) ?? "";
    const number = markers.get(p.id);
    const caption = captions.get(p.id);
    const level = tocHeadingLevel(p, doc, undefined, nameOf);
    if (caption) out.push({ kind: "caption", sequence: caption.sequence, text, blockId: p.id, start: caption.numberStart, end: caption.numberEnd });
    else if (level !== null && text) out.push({ kind: "heading", text, level, blockId: p.id, ...(number ? { number } : {}) });
    if (number && level === null && !caption) out.push({ kind: "numbered", text, number, blockId: p.id });
    let at = 0;
    for (const r of p.runs) {
      const { footnoteRef, endnoteRef } = r.style;
      const id = footnoteRef ?? endnoteRef;
      if (id !== undefined) {
        const note = (footnoteRef !== undefined ? agreed.footnotes : agreed.endnotes)?.[id];
        out.push({ kind: footnoteRef !== undefined ? "footnote" : "endnote", text: noteText(note), number: r.text, blockId: p.id, start: at, end: at + r.text.length });
      }
      at += r.text.length;
    }
  }
  for (const [name, range] of Object.entries(doc.bookmarks ?? {})) {
    if (range?.start && !isHiddenBookmark(name)) out.push({ kind: "bookmark", text: name, blockId: range.start.blockId, bookmark: name });
  }
  return out;
}

/** Word hides bookmarks that begin with "_": those it makes itself, for a table of
 *  contents or a cross-reference. */
export const isHiddenBookmark = (name: string): boolean => name.startsWith("_");

/** A name for the bookmark that a cross-reference points at. */
export function freshReferenceName(doc: Document): string {
  for (;;) {
    const name = `_Ref${100000000 + Math.floor(Math.random() * 900000000)}`;
    if (!doc.bookmarks?.[name]) return name;
  }
}

/** The field for a caption's number. */
export const captionNumberSpec = (label: string, chapterLevel?: number, sequence = sequenceName(label)): FieldSpec => ({
  type: "SEQ", label: sequence, ...(chapterLevel !== undefined ? { resetLevel: chapterLevel } : {}),
});

// ---------------------------------------------------------------------------
// Numbered headings

/** How headings are numbered: 1, 1.1, 1.1.1; I., A., 1.; or Chapter 1, 1.1. */
export type HeadingNumbering = "decimal" | "outline" | "chapter";

/** The list that numbers the headings, unless a Word file brought its own. */
export const HEADING_LIST_ID = "headings";

/** The document's heading styles by level (1–9). */
export function headingStyles(doc: Document): Map<number, NamedStyle> {
  const out = new Map<number, NamedStyle>();
  for (const s of doc.stylesheet?.styles ?? []) {
    const level = Number((s.id.match(/^heading\s*(\d)$/i) ?? s.name.match(/^heading\s*(\d)$/i))?.[1]);
    if (level && !out.has(level)) out.set(level, s);
  }
  return out;
}

const OUTLINE: [ListNumberFormat, string][] = [
  ["upperRoman", "%1."], ["upperLetter", "%2."], ["decimal", "%3."], ["lowerLetter", "%4)"], ["decimal", "(%5)"],
  ["lowerLetter", "(%6)"], ["lowerRoman", "(%7)"], ["lowerLetter", "(%8)"], ["lowerRoman", "(%9)"],
];

const levelText = (kind: HeadingNumbering, i: number): [ListNumberFormat, string] => {
  if (kind === "outline") return OUTLINE[i]!;
  if (kind === "chapter" && i === 0) return ["decimal", "Chapter %1"];
  return ["decimal", Array.from({ length: i + 1 }, (_, k) => `%${k + 1}`).join(".")];
};

/** The list for a way of numbering, its indents wide enough for the headings' size. */
export function headingListDefinition(doc: Document, kind: HeadingNumbering): ListDefinition {
  const styles = headingStyles(doc);
  const levels: ListLevel[] = [];
  for (let i = 0; i < 9; i++) {
    const [format, text] = levelText(kind, i);
    const style = styles.get(i + 1);
    const size = (style && doc.stylesheet ? resolveStyle(doc.stylesheet, style.id).char.fontSizePx : undefined) ?? DEFAULT_CHAR_STYLE.fontSizePx;
    // Room for the widest usual number and a gap; the marker hangs in it.
    const longest = kind === "outline" ? 3 : text.replace(/%\d/g, "0").length + (kind === "chapter" && i === 0 ? 1 : 0);
    const room = Math.round(size * (0.56 * longest + 0.7));
    levels.push({ format, text, indentLeftPx: room, hangingPx: room, start: 1 });
  }
  return { id: HEADING_LIST_ID, levels };
}

/** The stylesheet with its heading styles numbered this way, and the level that each has. */
export function withNumberedHeadings(doc: Document & { stylesheet: Stylesheet }, kind: HeadingNumbering | "none"): { sheet: Stylesheet; levelOf: Map<string, number>; def?: ListDefinition } {
  let sheet = doc.stylesheet;
  const second = sheet.styles.find((s) => s.id === "Heading2");
  // Three levels are what people expect to find.
  if (kind !== "none" && second && !headingStyles(doc).has(3)) {
    const third: NamedStyle = { id: "Heading3", name: "Heading 3", basedOn: "Heading2", char: { fontSizePx: 17 }, para: { spaceBeforePx: 12, spaceAfterPx: 4 } };
    const at = sheet.styles.indexOf(second) + 1;
    sheet = { ...sheet, styles: [...sheet.styles.slice(0, at), third, ...sheet.styles.slice(at)] };
  }
  const now = { ...doc, stylesheet: sheet };
  const levelOf = new Map([...headingStyles(now)].map(([level, s]) => [s.id, level - 1]));
  const styles = sheet.styles.map((s): NamedStyle => {
    const level = levelOf.get(s.id);
    if (level === undefined) return s;
    const { list: _, ...para } = s.para;
    return { ...s, para: kind === "none" ? para : { ...para, list: { listId: HEADING_LIST_ID, level } } };
  });
  return { sheet: { ...sheet, styles }, levelOf, ...(kind !== "none" ? { def: headingListDefinition(now, kind) } : {}) };
}

/** How the headings are numbered now: "other" for a way that isn't one of ours. */
export function headingNumberingOf(doc: Document): HeadingNumbering | "none" | "other" {
  const style = [...headingStyles(doc)].sort(([a], [b]) => a - b).find(([, s]) => s.para.list);
  const def = style && doc.lists?.[style[1].para.list!.listId];
  if (!def) return "none";
  const is = (kind: HeadingNumbering): boolean =>
    def.levels.slice(0, 3).every((l, i) => {
      const [format, text] = levelText(kind, i);
      return l.format === format && l.text.replace(/\.$/, "") === text.replace(/\.$/, "");
    });
  return (["decimal", "outline", "chapter"] as const).find(is) ?? "other";
}
