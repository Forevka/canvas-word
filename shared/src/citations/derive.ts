// What the citations of a document say, and its list of sources.
//
// Both are worked out from the document whenever it is laid out or exported, and never written
// into its text. A number like [7] depends on every citation before it: if whoever adds one
// also rewrote the rest, two people citing at the same moment would each rewrite what the other
// had, and the texts would end up doubled or wrong. Worked out, they are right for everybody as
// soon as everybody has the same citations, and undoing, deleting or accepting a change needs
// nothing more. The text that a citation's runs hold is what it said when it was made: it is
// shown when its source is missing, and read by programs that only look at text.

import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE } from "../model/defaults";
import type { Block, CharStyle, CustomBlock, Document, Paragraph, ParaStyle, Run } from "../model/document";
import { BAND_CONTAINERS } from "../model/document";
import { defaultStylesheet, resolveStyle, type NamedStyle, type Stylesheet } from "../model/stylesheet";
import { bibliographyHeading, createCitationFormatter, type CitationFormatter } from "./format";
import { plain } from "./text";
import { DEFAULT_CITATION_STYLE, type BibliographyEntry, type CitationItem, type CitationStyleId, type RichText } from "./types";

/** The list of sources is a block of its own, which holds only what it should list. */
export const BIBLIOGRAPHY_BLOCK = "wordcanvas:bibliography";
export const BIBLIOGRAPHY_STYLE_ID = "Bibliography";
export interface BibliographyData {
  /** Also list what isn't cited. */
  all?: boolean;
}
export const isBibliography = (b: Block): b is CustomBlock => b.kind === "custom" && b.customType === BIBLIOGRAPHY_BLOCK;
const listsAll = (b: CustomBlock): boolean => (b.data as BibliographyData | undefined)?.all === true;

/** The citation that a run belongs to. */
export const citationItems = (doc: Document, fieldId: string | undefined): readonly CitationItem[] | undefined => {
  const spec = fieldId === undefined ? undefined : doc.fields?.[fieldId]?.spec;
  return spec?.type === "CITATION" ? spec.items : undefined;
};

/** Goes through the document as a reader does: tables and text boxes where they stand, a note
 *  where it is referred to. */
function walk(doc: Document, run: (r: Run) => void, custom: (b: CustomBlock) => void): void {
  const seen = new Set<string>();
  const note = (kind: string, id: string | undefined, notes: Record<string, Paragraph[]> | undefined): void => {
    if (id === undefined || seen.has(kind + id)) return;
    seen.add(kind + id);
    paragraphs(notes?.[id] ?? []);
  };
  const paragraphs = (list: readonly Paragraph[]): void => {
    for (const p of list) {
      for (const r of p.runs) {
        if (r.text) run(r);
        if (r.style.footnoteRef !== undefined) note("f", r.style.footnoteRef, doc.footnotes);
        if (r.style.endnoteRef !== undefined) note("e", r.style.endnoteRef, doc.endnotes);
      }
    }
  };
  const blocks = (list: readonly Block[]): void => {
    for (const b of list) {
      if (b.kind === "paragraph") paragraphs([b]);
      else if (b.kind === "table") for (const row of b.rows) for (const cell of row.cells) blocks(cell.blocks);
      else if (b.kind === "shape" && b.text) paragraphs(b.text.blocks);
      else if (b.kind === "custom") custom(b);
    }
  };
  blocks(doc.blocks);
  for (const band of BAND_CONTAINERS) blocks(doc.section[band] ?? []);
}

/** The tags of the cited sources, in the order they are first cited. */
export function citedTags(doc: Document): string[] {
  const tags = new Set<string>();
  walk(doc, (r) => citationItems(doc, r.style.fieldId)?.forEach((it) => tags.add(it.tag)), () => {});
  return [...tags];
}

/** The language most of the text is in, as a tag, or undefined if nothing tells. */
export function documentLanguage(doc: Document): string | undefined {
  let latin = 0;
  let cyrillic = 0;
  let ukrainian = 0;
  let russian = 0;
  let marked: string | undefined;
  for (const b of doc.blocks) {
    if (b.kind !== "paragraph") continue;
    for (const r of b.runs) {
      // A citation is in the language of what it cites.
      if (r.style.fieldId !== undefined) continue;
      if (r.text.trim()) marked ??= r.style.lang?.val;
      for (const ch of r.text) {
        if (/[a-z]/i.test(ch)) latin++;
        else if (/[\u0400-\u04FF]/.test(ch)) {
          cyrillic++;
          if (/[іїєґ]/i.test(ch)) ukrainian++;
          else if (/[ыэъё]/i.test(ch)) russian++;
        }
      }
    }
    if (latin + cyrillic > 3000) break;
  }
  // The text itself is a better witness than its marks: Word marks what is typed by the keyboard.
  if (cyrillic > latin) return marked && !/^(en|de|fr)\b/i.test(marked) ? marked : russian > ukrainian ? "ru" : "uk";
  return marked && !/^(uk|ru)\b/i.test(marked) ? marked : undefined;
}

export interface DerivedCitations {
  /** What a citation says, or undefined where its own text has to do: none of its sources is in
   *  the document. */
  citation(fieldId: string | undefined): RichText | undefined;
  /** What it would say with these sources. */
  format(items: readonly CitationItem[]): RichText;
  entries: readonly BibliographyEntry[];
  heading: string;
  style: CitationStyleId;
  language: string | undefined;
}

interface Remembered {
  key: string;
  formatter: CitationFormatter;
  entries?: BibliographyEntry[];
  texts: WeakMap<readonly CitationItem[], RichText>;
}
/** A keystroke makes a new document, and leaves its sources and citations as they were. */
const remembered = new WeakMap<object, Remembered>();
const byDocument = new WeakMap<Document, DerivedCitations>();
const NONE = {};

export function deriveCitations(doc: Document): DerivedCitations {
  const known = byDocument.get(doc);
  if (known) return known;
  const sources = doc.sources ?? NONE;
  const style = doc.citationSettings?.style ?? DEFAULT_CITATION_STYLE;
  const language = documentLanguage(doc);
  const tags = new Set<string>();
  let all = false;
  walk(doc, (r) => citationItems(doc, r.style.fieldId)?.forEach((it) => tags.add(it.tag)), (b) => {
    if (isBibliography(b) && listsAll(b)) all = true;
  });
  const cited = [...tags];
  const key = JSON.stringify([style, language, all, cited]);
  let mine = remembered.get(sources);
  if (mine?.key !== key) {
    mine = { key, formatter: createCitationFormatter(sources, { style, cited, all, ...(language ? { language } : {}) }), texts: new WeakMap() };
    remembered.set(sources, mine);
  }
  const m = mine;
  const derived: DerivedCitations = {
    citation(fieldId) {
      const items = citationItems(doc, fieldId);
      if (!items?.some((it) => doc.sources?.[it.tag])) return undefined;
      const text = m.texts.get(items) ?? m.formatter.citation(items);
      m.texts.set(items, text);
      return text;
    },
    format: (items) => m.formatter.citation(items),
    get entries() {
      return (m.entries ??= m.formatter.bibliography());
    },
    heading: bibliographyHeading(style, language),
    style,
    language,
  };
  byDocument.set(doc, derived);
  return derived;
}

/** Formatted text as runs. Italics turn upright inside italic text, as print does it. */
export const richRuns = (text: RichText, style: CharStyle, links = true): Run[] =>
  text.map((s) => ({ text: s.text, style: { ...style, italic: style.italic !== (s.italic === true), ...(links && s.link ? { link: s.link } : {}) } }));

/** The runs of a paragraph with every citation saying what it should, and where each stretch of
 *  them comes from. Undefined when there is nothing to change. */
export function displayRuns(runs: readonly Run[], derived: DerivedCitations): { runs: Run[]; stretches: Stretch[] } | undefined {
  let out: Run[] | undefined;
  const stretches: Stretch[] = [];
  let model = 0;
  let shown = 0;
  for (let i = 0; i < runs.length; ) {
    const r = runs[i]!;
    const text = r.text ? derived.citation(r.style.fieldId) : undefined;
    let j = i + 1;
    if (!text) {
      out?.push(r);
      model += r.text.length;
      shown += r.text.length;
      i = j;
      continue;
    }
    while (j < runs.length && runs[j]!.style.fieldId === r.style.fieldId) j++;
    out ??= runs.slice(0, i);
    const length = runs.slice(i, j).reduce((n, x) => n + x.text.length, 0);
    const says = richRuns(text, r.style, false);
    out.push(...says);
    const width = plain(text).length;
    stretches.push({ shown, shownEnd: shown + width, model, modelEnd: model + length });
    model += length;
    shown += width;
    i = j;
  }
  return out && { runs: out, stretches };
}

/** A citation: where it stands in the text as shown, and in the text of the model. */
export interface Stretch {
  shown: number;
  shownEnd: number;
  model: number;
  modelEnd: number;
}

/** From a place in the text as shown to one in the model. Inside a citation it goes by share,
 *  so that one that runs over two lines is selected on both. */
export function modelOffset(stretches: readonly Stretch[], shown: number): number {
  let shift = 0;
  for (const s of stretches) {
    if (shown <= s.shown) break;
    if (shown < s.shownEnd) return s.model + Math.floor(((shown - s.shown) / (s.shownEnd - s.shown)) * (s.modelEnd - s.model));
    shift = s.modelEnd - s.shownEnd;
  }
  return shown + shift;
}

/** A document as it is to be seen: citations and lists of sources filled in. */
export interface DisplayDocument {
  doc: Document;
  /** By paragraph: the citations in it. */
  stretches: ReadonlyMap<string, readonly Stretch[]>;
  /** The paragraphs of a list of sources, and the block they stand for. */
  entries: ReadonlyMap<string, string>;
}

const hash = (text: string): number => {
  let h = 0x811c9dc5;
  for (let i = 0; i < text.length; i++) h = Math.imul(h ^ text.charCodeAt(i), 0x01000193);
  return h >>> 0;
};
/** Layout keeps what it measured by a paragraph's revision, so what is shown counts as well. */
const revisionWith = (revision: number, h: number): number => (revision % 0x100000) * 0x100000000 + h;

const HANGING = 48;

/** How the entries look: the document's own "Bibliography" style, or what it would be. */
export function bibliographyLook(doc: Document): { char: CharStyle; para: ParaStyle } {
  const sheet = doc.stylesheet;
  const own = sheet?.styles.find((s) => s.id === BIBLIOGRAPHY_STYLE_ID || s.name.toLowerCase() === "bibliography");
  const base = sheet ? resolveStyle(sheet, own?.id ?? sheet.defaultStyleId) : { char: {}, para: {} };
  const char: CharStyle = { ...DEFAULT_CHAR_STYLE, ...base.char };
  const para: ParaStyle = { ...DEFAULT_PARA_STYLE, ...base.para, ...(own ? { namedStyle: own.id } : {}) };
  // Word's own style has no hanging indent: its styles sheet adds that to the entries.
  if (!para.indentFirstLinePx && !para.indentLeftPx) Object.assign(para, { indentLeftPx: HANGING, indentFirstLinePx: -HANGING });
  return { char, para };
}

/** What inserting a list of sources puts into the document: its heading, the list, and the
 *  stylesheet with a style for the entries if it has none. */
export function newBibliography(doc: Document, all: boolean, id: () => string): { stylesheet?: Stylesheet; heading: Paragraph; list: CustomBlock } {
  let sheet = doc.stylesheet ?? defaultStylesheet();
  const has = (name: string): NamedStyle | undefined => sheet.styles.find((s) => s.id === name || s.name.toLowerCase() === name.toLowerCase());
  const known = has(BIBLIOGRAPHY_STYLE_ID);
  if (!known) {
    const { para } = bibliographyLook(doc);
    sheet = {
      ...sheet,
      styles: [...sheet.styles, {
        id: BIBLIOGRAPHY_STYLE_ID, name: "Bibliography", type: "paragraph", basedOn: sheet.defaultStyleId, char: {},
        para: { indentLeftPx: para.indentLeftPx, indentFirstLinePx: para.indentFirstLinePx },
      }],
    };
  }
  const plain = resolveStyle(sheet, sheet.defaultStyleId);
  const style = has("Heading1") ?? has("heading 1");
  const look = style ? resolveStyle(sheet, style.id) : undefined;
  return {
    ...(known ? {} : { stylesheet: sheet }),
    heading: {
      kind: "paragraph", id: id(), revision: 0,
      runs: [{ text: deriveCitations(doc).heading, style: { ...DEFAULT_CHAR_STYLE, ...plain.char, ...look?.char } }],
      style: { ...DEFAULT_PARA_STYLE, ...plain.para, ...look?.para, namedStyle: style?.id ?? sheet.defaultStyleId },
    },
    list: { kind: "custom", id: id(), revision: 0, customType: BIBLIOGRAPHY_BLOCK, data: all ? { all } : {} },
  };
}

const EMPTY_LIST = "Sources you cite will be listed here.";

/** The paragraphs of a list of sources. */
export function bibliographyParagraphs(doc: Document, block: CustomBlock, derived: DerivedCitations): Paragraph[] {
  const { char, para } = bibliographyLook(doc);
  const common = { ...(block.sdtPath ? { sdtPath: block.sdtPath } : {}) };
  const make = (i: number, runs: Run[]): Paragraph => ({
    kind: "paragraph", id: `${block.id}#${i}`, revision: revisionWith(block.revision, hash(JSON.stringify([runs, para]))), runs, style: para, ...common,
  });
  if (derived.entries.length === 0) return [make(0, [{ text: EMPTY_LIST, style: { ...char, color: "#80868b" } }])];
  return derived.entries.map((e, i) => make(i, [...(e.label ? [{ text: `${e.label}\t`, style: char }] : []), ...richRuns(e.text, char)]));
}

const displays = new WeakMap<Document, DisplayDocument | null>();

/** Null when the document cites nothing, which is most of them. */
export function displayDocument(doc: Document): DisplayDocument | null {
  const known = displays.get(doc);
  if (known !== undefined) return known;
  const made = makeDisplay(doc);
  displays.set(doc, made);
  return made;
}

function makeDisplay(doc: Document): DisplayDocument | null {
  const cites = Object.values(doc.fields ?? {}).some((f) => f.spec?.type === "CITATION");
  const lists = (list: readonly Block[]): boolean => list.some((b) => isBibliography(b) || (b.kind === "table" && b.rows.some((r) => r.cells.some((c) => lists(c.blocks)))));
  if (!cites && !lists(doc.blocks)) return null;
  const derived = deriveCitations(doc);
  const stretches = new Map<string, readonly Stretch[]>();
  const entries = new Map<string, string>();

  const paragraph = (p: Paragraph): Paragraph => {
    const shown = cites ? displayRuns(p.runs, derived) : undefined;
    if (!shown) return p;
    stretches.set(p.id, shown.stretches);
    return { ...p, runs: shown.runs, revision: revisionWith(p.revision, hash(JSON.stringify(shown.runs.map((r) => [r.text, r.style.italic])))) };
  };
  /** The same list again if nothing in it changed: layout goes by that. */
  const same = <T>(list: T[], each: (t: T) => T[]): T[] => {
    let changed = false;
    const out = list.flatMap((t) => {
      const n = each(t);
      if (n.length !== 1 || n[0] !== t) changed = true;
      return n;
    });
    return changed ? out : list;
  };
  const block = (b: Block): Block[] => {
    if (b.kind === "paragraph") return [paragraph(b)];
    if (isBibliography(b)) {
      const list = bibliographyParagraphs(doc, b, derived);
      for (const p of list) entries.set(p.id, b.id);
      return list;
    }
    if (b.kind === "table") {
      let mark = "";
      const rows = same(b.rows, (row) => {
        const cells = same(row.cells, (cell) => {
          const blocks = same(cell.blocks, block);
          if (blocks === cell.blocks) return [cell];
          mark += blocks.map((x) => x.revision).join();
          return [{ ...cell, blocks }];
        });
        return [cells === row.cells ? row : { ...row, cells }];
      });
      return [rows === b.rows ? b : { ...b, rows, revision: revisionWith(b.revision, hash(mark)) }];
    }
    if (b.kind === "shape" && b.text) {
      const blocks = same(b.text.blocks, (p) => [paragraph(p)]);
      return [blocks === b.text.blocks ? b : { ...b, text: { ...b.text, blocks }, revision: revisionWith(b.revision, hash(blocks.map((x) => x.revision).join())) }];
    }
    return [b];
  };
  const notes = (all: Record<string, Paragraph[]>): Record<string, Paragraph[]> => Object.fromEntries(Object.entries(all).map(([id, list]) => [id, same(list, (p) => [paragraph(p)])]));

  const out: Document = { ...doc, blocks: same(doc.blocks, block) };
  if (doc.footnotes) out.footnotes = notes(doc.footnotes);
  if (doc.endnotes) out.endnotes = notes(doc.endnotes);
  for (const band of BAND_CONTAINERS) {
    const blocks = doc.section[band];
    if (!blocks) continue;
    const shown = same(blocks, block);
    if (shown !== blocks) out.section = { ...out.section, [band]: shown };
  }
  return { doc: out, stretches, entries };
}

/** The text of runs as a reader sees it. */
export function displayText(doc: Document, runs: readonly Run[]): string {
  const shown = doc.fields && runs.some((r) => citationItems(doc, r.style.fieldId)) ? displayRuns(runs, deriveCitations(doc)) : undefined;
  return (shown?.runs ?? runs).map((r) => r.text).join("");
}
