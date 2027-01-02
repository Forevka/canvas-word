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
import { soundDocument } from "../sound";
import { isUkrainian } from "../ukrainian";
import { hash, itemsOf, knownStyle, sourcesOf } from "./clean";
import { bibliographyHeading, formatterOf, type CitationFormatter } from "./format";
import { plain } from "./text";
import { CITATION_STYLES, type BibliographyEntry, type CitationItem, type CitationOrder, type CitationSettings, type CitationStyleId, type RichText } from "./types";

/** The list of sources is a block of its own, which holds only what it should list. */
export const BIBLIOGRAPHY_BLOCK = "wordcanvas:bibliography";
export const BIBLIOGRAPHY_STYLE_ID = "Bibliography";
export interface BibliographyData {
  /** Also list what isn't cited. */
  all?: boolean;
  /** Somebody locked it in Word, as with `FieldDef.locked`. */
  locked?: boolean;
}
export const isBibliography = (b: Block): b is CustomBlock => b.kind === "custom" && b.customType === BIBLIOGRAPHY_BLOCK;
export const listsAll = (b: Pick<CustomBlock, "data">): boolean => (b.data as BibliographyData | undefined)?.all === true;

/** The citation that a run belongs to. */
export const citationItems = (doc: Document, fieldId: string | undefined): readonly CitationItem[] | undefined => {
  const spec = fieldId === undefined ? undefined : doc.fields?.[fieldId]?.spec;
  return spec?.type === "CITATION" ? itemsOf(spec) : undefined;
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
  const sound = soundDocument(doc);
  walk(sound, (r) => citationItems(sound, r.style.fieldId)?.forEach((it) => tags.add(it.tag)), () => {});
  return [...tags];
}

/** The citations that stand in the text, by the ids of their fields. */
export function citingFields(doc: Document): Set<string> {
  const ids = new Set<string>();
  walk(doc, (r) => void (citationItems(doc, r.style.fieldId) && ids.add(r.style.fieldId!)), () => {});
  return ids;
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

/** The same for what citations say, see `CitationSettings.language`. */
function citingLanguage(doc: Document, style: CitationStyleId): string | undefined {
  const language = documentLanguage(doc);
  return style === "dstu" && doc.citationSettings?.language === "uk" && /^en\b/i.test(language ?? "") ? undefined : language;
}

/** The lists of sources, also those in tables. */
export function* listsOfSources(blocks: readonly Block[]): Generator<CustomBlock> {
  for (const b of blocks) {
    if (isBibliography(b)) yield b;
    else if (b.kind === "table") for (const row of b.rows) for (const cell of row.cells) yield* listsOfSources(cell.blocks);
  }
}

/** Whether somebody locked a citation or a list in Word. */
export function hasOwnLocks(doc: Document): boolean {
  const cites = citingFields(doc);
  if (Object.values(doc.fields ?? {}).some((def) => def.locked && (def.spec?.type !== "CITATION" || cites.has(def.id)))) return true;
  for (const list of listsOfSources(doc.blocks)) if ((list.data as BibliographyData | undefined)?.locked) return true;
  return false;
}

/** Whether Word can't make what these settings ask for. Its fields are locked then, or it would put
 *  (Smith, 2018) in the place of [6] and take the numbers off the list as soon as it updates them. */
export function lockedForWord(settings: CitationSettings | undefined): boolean {
  const style = knownStyle(settings?.style);
  return style === "dstu" || (settings?.order === "alphabet" && CITATION_STYLES.find((s) => s.id === style)!.numbered);
}

export interface DerivedCitations {
  /** What a citation says, or undefined where its own text has to do: none of its sources is in
   *  the document. */
  citation(fieldId: string | undefined): RichText | undefined;
  /** Whether this list only says that another has the same: a document can have any number of
   *  lists, and each of them is as long as its sources. */
  isRepeat(list: CustomBlock): boolean;
  /** What it would say with these sources. */
  format(items: readonly CitationItem[]): RichText;
  entries: readonly BibliographyEntry[];
  heading: string;
  style: CitationStyleId;
  /** Of the numbers; only a numbered style has any. */
  order: CitationOrder;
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
/** A citation that says more is shown with its own text. */
const MAX_CITATION = 20_000;
/** The most that is shown in a document over what it holds, by references, citations and the
 *  lists of sources after the first: this, and so many times its text. */
export const MIN_WORK = 200_000;
export const WORK_PER_CHARACTER = 4;

export function deriveCitations(doc: Document): DerivedCitations {
  const known = byDocument.get(doc);
  if (known) return known;
  const sources = sourcesOf(doc);
  const style = knownStyle(doc.citationSettings?.style);
  const order: CitationOrder = doc.citationSettings?.order === "alphabet" ? "alphabet" : "cited";
  const language = citingLanguage(doc, style);
  const tags = new Set<string>();
  let all = false;
  const lists: CustomBlock[] = [];
  let work = MIN_WORK;
  walk(doc, (r) => {
    work += WORK_PER_CHARACTER * (r.text.length + 1);
    citationItems(doc, r.style.fieldId)?.forEach((it) => tags.add(it.tag));
  }, (b) => {
    if (!isBibliography(b)) return;
    lists.push(b);
    if (listsAll(b)) all = true;
  });
  const cited = [...tags];
  const key = JSON.stringify([style, order, language, all, cited]);
  let mine = remembered.get(sources);
  if (mine?.key !== key) {
    mine = { key, formatter: formatterOf(sources, { style, cited, all, order, ...(language ? { language } : {}) }), texts: new WeakMap() };
    remembered.set(sources, mine);
  }
  const m = mine;
  let repeats: Set<CustomBlock> | undefined;
  const derived: DerivedCitations = {
    citation(fieldId) {
      const items = citationItems(doc, fieldId);
      if (!items?.some((it) => sources.has(it.tag))) return undefined;
      const text = m.texts.get(items) ?? m.formatter.citation(items);
      m.texts.set(items, text);
      return plain(text).length > MAX_CITATION ? undefined : text;
    },
    isRepeat(list) {
      if (!repeats) {
        const length = derived.entries.reduce((n, e) => n + 1 + plain(e.text).length, 0);
        repeats = new Set(lists.slice(1 + Math.floor(work / length)));
      }
      return repeats.has(list);
    },
    format: (items) => m.formatter.citation(items),
    get entries() {
      return (m.entries ??= m.formatter.bibliography());
    },
    heading: bibliographyHeading(style, language),
    style,
    order,
    language,
  };
  byDocument.set(doc, derived);
  return derived;
}

/** Formatted text as runs. Italics turn upright inside italic text, as print does it. */
export const richRuns = (text: RichText, style: CharStyle, links = true): Run[] =>
  text.map((s) => ({ text: s.text, style: { ...style, italic: style.italic !== (s.italic === true), ...(links && s.link ? { link: s.link } : {}) } }));

/** Layout keeps what it measured by a paragraph's revision, so what is shown counts as well. The
 *  revision can be one of these itself: all of it counts. */
export const revisionWith = (revision: number, shown: string): number => (hash(`${revision}#${shown}`) & 0xfffff) * 0x100000000 + hash(`${shown}#${revision}`);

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
  const { list: _, ...headingPara } = look?.para ?? {};
  return {
    ...(known ? {} : { stylesheet: sheet }),
    heading: {
      kind: "paragraph", id: id(), revision: 0,
      runs: [{ text: deriveCitations(doc).heading, style: { ...DEFAULT_CHAR_STYLE, ...plain.char, ...look?.char } }],
      // Not a chapter, so without a number, also when headings get theirs later.
      style: { ...DEFAULT_PARA_STYLE, ...plain.para, ...headingPara, listCleared: true, namedStyle: style?.id ?? sheet.defaultStyleId },
    },
    list: { kind: "custom", id: id(), revision: 0, customType: BIBLIOGRAPHY_BLOCK, data: all ? { all } : {} },
  };
}

/** What a list says that has nothing to list, in the language of the document. */
const EMPTY_LIST = { en: "Sources you cite will be listed here.", uk: "Тут будуть джерела, на які ви посилаєтеся." };
const REPEATED_LIST = { en: "The first list of sources has the same.", uk: "Те саме, що в першому списку джерел." };
export const saysEmptyList = (text: string): boolean => Object.values(EMPTY_LIST).some((says) => text.includes(says));

/** The paragraphs of a list of sources. */
export function bibliographyParagraphs(doc: Document, block: CustomBlock, derived: DerivedCitations): Paragraph[] {
  const { char, para } = bibliographyLook(doc);
  const common = { ...(block.sdtPath ? { sdtPath: block.sdtPath } : {}) };
  const make = (i: number, runs: Run[]): Paragraph => ({
    kind: "paragraph", id: `${block.id}#${i}`, revision: revisionWith(block.revision, JSON.stringify([runs, para])), runs, style: para, ...common,
  });
  const language = isUkrainian(doc) ? "uk" : "en";
  const instead = derived.entries.length === 0 ? EMPTY_LIST[language] : derived.isRepeat(block) ? REPEATED_LIST[language] : undefined;
  if (instead) return [make(0, [{ text: instead, style: { ...char, color: "#80868b" } }])];
  return derived.entries.map((e, i) => make(i, [...(e.label ? [{ text: `${e.label}\t`, style: char }] : []), ...richRuns(e.text, char)]));
}
