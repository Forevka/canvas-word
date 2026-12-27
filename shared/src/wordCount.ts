// Counting words the way Word does: a Chinese or Japanese character counts as a word, all
// other text by what stands between spaces.

import type { Block, Document, Paragraph, Run } from "./model/document";
import type { Stylesheet } from "./model/stylesheet";
import { BAND_CONTAINERS } from "./model/document";
import { isBibliography } from "./citations/derive";
import { displayDocument } from "./display";
import { TOKEN } from "./tokens";
import { withoutStruck, type StruckText } from "./references";

export interface TextCounts {
  words: number;
  /** Characters with and without spaces. */
  chars: number;
  charsNoSpaces: number;
  /** Paragraphs with something in them. */
  paragraphs: number;
}

/** What is counted besides the text itself. */
export interface CountOptions {
  /** Footnotes, endnotes and text boxes, which Word leaves out or in together. Default false. */
  notes?: boolean;
  /** Headers and footers, each once. Default false. */
  headersFooters?: boolean;
  /** Default true, as are the next two. */
  captions?: boolean;
  tables?: boolean;
  bibliography?: boolean;
}

const ONE_BY_ONE = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\u3000-\u303f\uff00-\uffef]/gu;

const nothing = (): TextCounts => ({ words: 0, chars: 0, charsNoSpaces: 0, paragraphs: 0 });

const add = (to: TextCounts, n: TextCounts): void => {
  to.words += n.words;
  to.chars += n.chars;
  to.charsNoSpaces += n.charsNoSpaces;
  to.paragraphs += n.paragraphs;
};

export function countText(text: string): TextCounts {
  if (text.trim() === "") return { ...nothing(), chars: text.length };
  let single = 0;
  // The ideographic space is a space.
  const rest = text.replace(ONE_BY_ONE, (c) => (c === "\u3000" ? " " : (single++, " ")));
  const words = single + (rest.match(/\S+/gu)?.length ?? 0);
  let [chars, spaces] = [0, 0];
  for (const c of text) {
    chars++;
    if (/\s/u.test(c)) spaces++;
  }
  return { words, chars, charsNoSpaces: chars - spaces, paragraphs: 1 };
}

/** What somebody reads of these runs: not what is hidden, a note's mark, or an equation. A page number is a digit. */
const readable = (runs: Run[]): string =>
  runs.map(({ text, style: s }) => (s.hidden || s.footnoteRef || s.endnoteRef || s.equation ? "" : s.fieldId !== undefined ? text.replace(TOKEN, "1") : text)).join("");

export const countRuns = (runs: Run[]): TextCounts => countText(readable(runs));

// Counting happens at every key. What wasn't edited is the same object as before, so only the
// block that was is counted again.
const paragraphs = new WeakMap<Paragraph, TextCounts>();
const insides = new WeakMap<Block, { all: TextCounts; boxes: TextCounts }>();

export function countParagraph(p: Paragraph): TextCounts {
  let n = paragraphs.get(p);
  if (!n) paragraphs.set(p, (n = countRuns(p.runs)));
  return n;
}

const insideOf = (b: Block): { all: TextCounts; boxes: TextCounts } => {
  let n = insides.get(b);
  if (n) return n;
  n = { all: nothing(), boxes: nothing() };
  if (b.kind === "table") {
    for (const cell of b.rows.flatMap((r) => r.cells))
      for (const inner of cell.blocks) {
        if (inner.kind === "paragraph") add(n.all, countParagraph(inner));
        else {
          const deeper = insideOf(inner);
          add(n.all, deeper.all);
          add(n.boxes, deeper.boxes);
        }
      }
  } else if (b.kind === "shape" && b.text) {
    for (const p of b.text.blocks) add(n.boxes, countParagraph(p));
  }
  insides.set(b, n);
  return n;
};

const styleSets = new WeakMap<Stylesheet, { captions: Set<string>; bibliography: Set<string> }>();
/** The styles for captions and for the list of sources, whatever ids the file gave them. */
const stylesOf = (sheet: Stylesheet | undefined): { captions: Set<string>; bibliography: Set<string> } => {
  const known = sheet && styleSets.get(sheet);
  if (known) return known;
  const named = (name: string): Set<string> =>
    new Set([name, ...(sheet?.styles ?? []).filter((s) => s.name.toLowerCase() === name.toLowerCase()).map((s) => s.id)]);
  const sets = { captions: named("Caption"), bibliography: named("Bibliography") };
  if (sheet) styleSets.set(sheet, sets);
  return sets;
};

/** Which part of the body a block belongs to. */
const partOf = (doc: Document, b: Block): "tables" | "captions" | "bibliography" | null => {
  if (b.fieldId !== undefined && /BIBL/i.test(doc.fields?.[b.fieldId]?.instruction ?? "")) return "bibliography";
  if (isBibliography(b)) return "bibliography";
  if (b.kind === "table") return "tables";
  if (b.kind !== "paragraph" || b.style.namedStyle === undefined) return null;
  const { captions, bibliography } = stylesOf(doc.stylesheet);
  return captions.has(b.style.namedStyle) ? "captions" : bibliography.has(b.style.namedStyle) ? "bibliography" : null;
};

/** Which parts the document has at all: there is no point in offering to leave out the others. */
export function countableParts(doc: Document): Record<keyof CountOptions, boolean> {
  const has = { captions: false, tables: false, bibliography: false, boxes: false };
  for (const b of doc.blocks) {
    const part = partOf(doc, b);
    if (part) has[part] = true;
    if (b.kind === "shape" && b.text) has.boxes = true;
  }
  const { boxes, ...parts } = has;
  return {
    ...parts,
    notes: boxes || Object.keys(doc.footnotes ?? {}).length + Object.keys(doc.endnotes ?? {}).length > 0,
    headersFooters: BAND_CONTAINERS.some((band) => (doc.section[band]?.length ?? 0) > 0) || doc.blocks.some((b) => b.kind === "paragraph" && b.style.sectionBreak && BAND_CONTAINERS.some((band) => b.style.sectionBreak!.props[band]?.length)),
  };
}

/** The paragraphs and tables that these options leave out, by id. */
export function leftOut(doc: Document, options: CountOptions): Set<string> {
  const ids = new Set<string>();
  for (const b of doc.blocks) {
    const part = partOf(doc, b);
    if (part && options[part] === false) ids.add(b.id);
  }
  if (!options.notes) for (const notes of [doc.footnotes, doc.endnotes]) for (const p of Object.values(notes ?? {}).flat()) ids.add(p.id);
  return ids;
}

/** `struck` is what is suggested to go, which isn't counted. */
export function countDocument(model: Document, options: CountOptions = {}, struck?: StruckText): TextCounts {
  const shown = displayDocument(model, struck); // captions, citations and so on as they read
  const { entries } = shown;
  const doc = struck ? withoutStruck(shown, struck) : shown.doc;
  const total = nothing();
  const addBlocks = (blocks: Block[]): void => {
    for (const b of blocks) {
      const part = entries.has(b.id) ? "bibliography" : partOf(doc, b);
      if (part && options[part] === false) continue;
      if (b.kind === "paragraph") add(total, countParagraph(b));
      else {
        const inside = insideOf(b);
        add(total, inside.all);
        if (options.notes) add(total, inside.boxes);
      }
      const bands = options.headersFooters && b.kind === "paragraph" ? b.style.sectionBreak?.props : undefined;
      if (bands) for (const band of BAND_CONTAINERS) addBand(bands[band]);
    }
  };
  const addBand = (blocks: Block[] | undefined): void => {
    for (const b of blocks ?? []) add(total, b.kind === "paragraph" ? countParagraph(b) : insideOf(b).all);
  };
  addBlocks(doc.blocks);
  if (options.headersFooters) for (const band of BAND_CONTAINERS) addBand(doc.section[band]);
  if (options.notes) for (const p of [doc.footnotes, doc.endnotes].flatMap((notes) => Object.values(notes ?? {}).flat())) add(total, countParagraph(p));
  return total;
}
