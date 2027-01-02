// Caption numbers, cross-references, citations and list entries: what they show now.
//
// The number of a caption depends on every caption before it, and a cross-reference on
// text somewhere else. Neither is kept up to date in the document. If it were, each
// inserted figure would rewrite paragraphs that somebody else may be typing in, and two
// people inserting at once would send corrections of each other's corrections. (Footnote
// numbers are kept that way, see insertFootnoteCmd; they are single characters that
// nobody edits.) Instead the model keeps the text a field had when it was inserted, and
// what it reads now is worked out here, from the document alone, as list markers are.
// Everyone who has the same document sees the same numbers, and no edit is made.
//
// `resolveReferences(doc).doc` is the document as it reads: for layout, for export and
// for anything that takes text out of it. Edits are always made to the model itself.
// `ranges` says where the two differ, to take a place in one to the other.
//
// Files and other programs can write anything into a field, and this runs for everyone
// who opens the document, on the server too. So a field that lacks what its type needs is
// plain text, and the work is bounded by the size of the document: what goes beyond (see
// Limits) shows the text that is stored.

import type { Block, Document, FieldSpec, PageNumFmt, Paragraph, RefShow, Run, SectionPatch, SectionProps } from "./model/document";
import { BAND_CONTAINERS } from "./model/document";
import { countListItem, formatListNumber, markerPattern, markerText, MAX_LIST_NUMBER, type ListDefinition, type ListNumberFormat } from "./model/lists";
import { noteOf } from "./model/marks";
import { sliceRuns } from "./model/ops";
import { soundDocument } from "./sound";
import { paragraphsOf, saidByRuns, textOfRuns } from "./model/text";
import type { DocPosition } from "./model/position";
import { resolveSections } from "./model/sections";
import { headingLevels, parseTocInstruction } from "./toc";
import { tokensIn, type Token } from "./tokens";
import { itemsOf } from "./citations/clean";
import { deriveCitations, MIN_WORK, richRuns, WORK_PER_CHARACTER } from "./citations/derive";
import { plain } from "./citations/text";
import type { RichText } from "./citations/types";
import { isUkrainian } from "./ukrainian";

/** Shown by a cross-reference whose target has been deleted. */
export const MISSING_REFERENCE = "[reference not found]";
/** What a reference says that has no text or number to show, in the language of the document. */
const SAYS = {
  en: { missing: MISSING_REFERENCE, above: "above", below: "below" },
  uk: { missing: "[посилання не знайдено]", above: "вище", below: "нижче" },
};

/** A stretch of a paragraph (offsets in the model) that shows `text` instead. */
export interface ShownRange {
  start: number;
  end: number;
  text: string;
  /** The text with what is italic in it, where only a part is (citations). */
  rich?: RichText;
}

export interface References {
  /** The document as it reads now. The model itself if nothing differs. */
  doc: Document;
  /** By paragraph id, the stretches that differ, in order. */
  ranges: ReadonlyMap<string, ShownRange[]>;
  /** By field id, what the field shows. */
  shown: ReadonlyMap<string, string>;
  /** Set if a header or footer names what is on its page (STYLEREF). `doc` has in it what the
   *  first page of its section would say; what each page says, only the layout knows. */
  pages?: PageReferences;
}

/** By paragraph id, the stretches that are suggested to go, in order. What refers to such a
 *  paragraph says what it will say without them. */
export type StruckText = ReadonlyMap<string, readonly { start: number; end: number }[]>;

export interface PageReferences {
  /** What the headers and footers look for, in the order of the document: the headings of a
   *  level, or what is in some style. `offset` is one in `doc`, `section` the index of the
   *  section that it is in, and `length` that of the text it would show. */
  targets: readonly (readonly { blockId: string; offset: number; section: number; length: number }[])[];
  /** A header of `doc` as it reads on a page, and where that differs from the model. `at` says
   *  which of a target's places its page shows. The same array for the same text. */
  read(band: Block[], at: (target: number, last: boolean) => number): { blocks: Block[]; ranges: ReadonlyMap<string, ShownRange[]> };
}

/** A paragraph's place in a list. */
interface ListPlace {
  def: ListDefinition;
  level: number;
  counters: number[];
}

/** A paragraph and what is known about it from the walk through the document. */
interface Place {
  p: Paragraph;
  order: number;
  /** The index of the block of the body that it is in. */
  top: number;
  list?: ListPlace;
  fields: Occurrence[];
  /** What a reference to it would show, in order. Made when one is there. */
  pieces?: Piece[];
}

/** A heading, or a stretch of text in a style, that a STYLEREF can show. */
interface Found {
  place: Place;
  from: number;
  to: number;
  text?: string | undefined;
}

/** Text that can be seen, or a field. */
interface Piece {
  start: number;
  end: number;
  text: string;
  field?: Occurrence;
}

/** The runs in one paragraph that are the result of a field. */
interface Occurrence {
  id: string;
  spec: FieldSpec;
  start: number;
  end: number;
  stored: string;
  place: Place;
  /** Of those that a STYLEREF looks for, how many came before. */
  foundBefore?: number;
  /** It is in a header or footer. */
  inBand?: boolean;
  value?: string;
  rich?: RichText;
  busy?: boolean;
}

// Limits
/** References to references to references: how many deep they are followed. */
const MAX_DEPTH = 30;
/** The most that one reference shows. */
const MAX_SHOWN = 20_000;
/** What a STYLEREF shows ends there, as in Word. */
const MAX_STYLE_TEXT = 255;

const isName = (name: unknown): boolean => typeof name === "string" && name.length > 0 && name.length <= 255;
const isIn = (n: unknown, min: number, max: number): boolean => Number.isInteger(n) && (n as number) >= min && (n as number) <= max;

/** Does this field show something that follows from the rest of the document? (The page
 *  of a PAGEREF is filled in by the layout, as that of a PAGE field is.) Not if it lacks
 *  something, or has a number that no field can have. */
export function isDerivedField(spec: FieldSpec | undefined): boolean {
  switch (spec?.type) {
    case "SEQ": return isName(spec.label) && (spec.resetLevel === undefined || isIn(spec.resetLevel, 0, 9)) && (spec.start === undefined || isIn(spec.start, 0, MAX_LIST_NUMBER));
    case "STYLEREF": return isIn(spec.level, 1, 9) || (spec.level === 0 && isName(spec.style));
    case "REF": case "NOTEREF": case "PAGEREF": return isName(spec.bookmark);
    case "CITATION": return itemsOf(spec).length > 0;
    default: return false;
  }
}

const LIST_FORMAT: Record<PageNumFmt, ListNumberFormat> = {
  arabic: "decimal", roman: "lowerRoman", Roman: "upperRoman", alpha: "lowerLetter", Alpha: "upperLetter",
};

const oneLine = (text: string): string => text.replace(/[\t\v\r\n]+/g, " ").trim();
/** The level that "Überschrift 1" means. Word writes the names of its own styles in the language
 *  it runs in, but only into fields: in the file the style is "heading 1". */
const translatedHeading = (name: string): number =>
  Number(name.match(/^(?:überschrift|titre|título|titolo|kop|rubrik|overskrift|otsikko|nagłówek|nadpis|címsor|başlık|titlu|заголовок|επικεφαλίδα|見出し|标题|標題|제목)\s*([1-9])$/)?.[1] ?? 0);

const withoutFullStop = (marker: string): string => marker.replace(/[.\s]+$/, "");

// ---------------------------------------------------------------------------
// List numbers

const listCache = new WeakMap<Document, Map<string, ListPlace>>();

/** The numbered paragraphs of the body, counted through tables as the layout does. */
function numberedParagraphs(doc: Document): Map<string, ListPlace> {
  let out = listCache.get(doc);
  if (out) return out;
  listCache.set(doc, (out = new Map()));
  const places = out;
  const counters = new Map<string, number[]>();
  const walk = (blocks: readonly Block[]): void => {
    for (const b of blocks) {
      if (b.kind === "table") for (const row of b.rows) for (const cell of row.cells) walk(cell.blocks);
      const item = b.kind === "paragraph" ? countListItem(counters, doc.lists, b.style.list) : undefined;
      if (item && item.own.format !== "bullet") places.set(b.id, { def: item.def, level: Math.min(item.level, item.def.levels.length - 1), counters: item.numbers.slice() });
    }
  };
  walk(doc.blocks);
  return places;
}

/** The list numbers of the body's paragraphs ("1.2"), by paragraph id. Without bullets. */
export function listMarkers(doc: Document): Map<string, string> {
  return new Map([...numberedParagraphs(doc)].map(([id, l]) => [id, markerText(l.def, l.level, l.counters)] as const).filter(([, m]) => m !== ""));
}

const lowestLevelIn = (l: ListPlace, level: number): number =>
  Math.min(level, ...[...markerPattern(l.def.levels[level]).matchAll(/%(\d)/g)].map((m) => Number(m[1]) - 1));

/** The marker with those of the levels above it that it doesn't contain itself, down to
 *  level `from`: "1.a)" for "a)" under "1.". */
function numberInContext(l: ListPlace, from: number): string {
  let text = markerText(l.def, l.level, l.counters);
  for (let level = lowestLevelIn(l, l.level) - 1; level >= from; level = lowestLevelIn(l, level) - 1) {
    text = markerText(l.def, level, l.counters) + text;
  }
  return withoutFullStop(text);
}

/** Only the numbers: "2" for "Chapter 2:". */
function bareNumber(l: ListPlace): string {
  const text = markerPattern(l.def.levels[l.level]).match(/%\d(?:.*%\d)?/)?.[0] ?? "";
  const levels = l.def.levels.slice(0, 9).map((level, i) => (i === l.level ? { ...level, text } : level));
  return markerText({ ...l.def, levels }, l.level, l.counters);
}

// ---------------------------------------------------------------------------

/** Nothing here depends on another paragraph. */
function isPlain(doc: Document): boolean {
  if (doc.tocs) return false;
  for (const id in doc.fields) if (isDerivedField(doc.fields[id]?.spec)) return false;
  return !doc.blocks.some((b) => b.kind === "paragraph" && b.style.tocEntry?.number !== undefined);
}

const cache = new WeakMap<Document, References>();
const struckCache = new WeakMap<StruckText, WeakMap<Document, References>>();

/** What captions, cross-references and list entries show in this document. Pure, and
 *  remembered by document, so asking again costs nothing. What the document may not hold is
 *  put right first: all that show, write or compare one begin here. */
export function resolveReferences(model: Document, struck?: StruckText): References {
  let known = struck ? struckCache.get(struck) : cache;
  let r = known?.get(model);
  if (r) return r;
  const doc = soundDocument(model);
  if (struck && isPlain(doc)) return resolveReferences(model);
  if (struck && !known) struckCache.set(struck, (known = new WeakMap()));
  r = isPlain(doc) ? { doc, ranges: new Map(), shown: new Map() } : resolve(doc, struck);
  known!.set(model, r);
  return r;
}

/** Whether every field and entry shows the same. */
export function sameShown(a: References, b: References): boolean {
  if (a.ranges === b.ranges) return true;
  if (a.ranges.size !== b.ranges.size) return false;
  for (const [id, is] of a.ranges) {
    const was = b.ranges.get(id);
    if (!was || was.length !== is.length || is.some((r, i) => r.start !== was[i]!.start || r.end !== was[i]!.end || r.text !== was[i]!.text)) return false;
  }
  return true;
}

function resolve(doc: Document, struck?: StruckText): References {
  const numbers = numberedParagraphs(doc);
  const citations = deriveCitations(doc);
  const says = () => SAYS[isUkrainian(doc) ? "uk" : "en"];
  const places = new Map<string, Place>();
  const headings: Found[][] = []; // by level
  const byStyle = new Map<string, Found[]>(); // by the id of a style
  const byName = new Map<string, Found[]>(); // and by its name in small letters, if a field has it
  for (const id in doc.fields) {
    const spec = doc.fields[id]?.spec;
    if (spec?.type === "STYLEREF" && !spec.level && isDerivedField(spec)) byName.set(spec.style!.toLowerCase(), []);
  }
  if (byName.size > 0) {
    for (const s of doc.stylesheet?.styles ?? []) {
      const all = typeof s?.name === "string" ? byName.get(s.name.toLowerCase()) : undefined;
      if (all) byStyle.set(s.id, all);
    }
    const inUse = new Set(byStyle.values());
    for (const [name, all] of byName) {
      const level = translatedHeading(name);
      if (inUse.has(all)) continue;
      if (level) byName.set(name, (headings[level] ??= []));
      else byName.delete(name); // no such style: what is stored stays
    }
  }
  const lookedFor = (spec: Extract<FieldSpec, { type: "STYLEREF" }>): Found[] | undefined =>
    spec.level ? (headings[spec.level] ??= []) : byName.get(spec.style!.toLowerCase());
  const sequences = new Map<string, { n: number; section: number }>(); // by label
  const headingLevelOf = headingLevels(doc);
  let order = 0;
  let top = Infinity;
  let section: { startBlock: number; endBlock: number; places: Place[] } | undefined; // of the header that is read
  let work = MIN_WORK; // that is left

  const next = (spec: Extract<FieldSpec, { type: "SEQ" }>): string => {
    const key = spec.label.toLowerCase();
    // Counts the headings up to that level: another one means another section.
    let section = 0;
    for (let l = 1; l <= (spec.resetLevel ?? 0); l++) section += headings[l]?.length ?? 0;
    const last = sequences.get(key);
    const before = last && (spec.resetLevel === undefined || last.section === section) ? last.n : 0;
    const n = spec.start ?? (spec.repeat ? before : before + 1);
    sequences.set(key, { n, section });
    return n < 1 ? String(n) : formatListNumber(n, LIST_FORMAT[spec.numFmt ?? "arabic"] ?? "decimal");
  };

  /** Where a STYLEREF looks from. In a header that is the first page of its section: its first
   *  heading, or else the last one before it. */
  const beforeHere = (all: Found[]): number => {
    if (!section) return all.length;
    const { startBlock, endBlock } = section;
    const first = firstWhere(all.length, (k) => all[k]!.place.top >= startBlock);
    return first < all.length && all[first]!.place.top <= endBlock ? first + 1 : first;
  };

  // First the walk in reading order: headings and sequence numbers.
  const visit = (p: Paragraph): void => {
    const place: Place = { p, order: order++, top, fields: [] };
    if (!places.has(p.id)) {
      places.set(p.id, place);
      if (section) section.places.push(place);
    }
    const list = numbers.get(p.id);
    if (list) place.list = list;
    const heading = headingLevelOf(p.style.namedStyle);
    if (heading !== null) (headings[heading] ??= []).push({ place, from: 0, to: Infinity });
    if (byStyle.size > 0) byStyle.get(p.style.namedStyle ?? doc.stylesheet?.defaultStyleId ?? "")?.push({ place, from: 0, to: Infinity });

    let at = 0;
    for (const r of p.runs) {
      const id = r.style.fieldId;
      const spec = id !== undefined ? doc.fields?.[id]?.spec : undefined;
      const last = place.fields[place.fields.length - 1];
      if (id !== undefined && spec && isDerivedField(spec) && r.text.length > 0) {
        if (last?.id === id && last.end === at) {
          last.end += r.text.length;
          last.stored += r.text;
        } else {
          const field: Occurrence = { id, spec, start: at, end: at + r.text.length, stored: r.text, place };
          if (spec.type === "SEQ") field.value = next(spec);
          else if (spec.type === "STYLEREF") field.foundBefore = beforeHere(lookedFor(spec) ?? []);
          if (section) field.inBand = true;
          place.fields.push(field);
        }
      }
      const inStyle = byStyle.size > 0 && r.style.charStyleId !== undefined && r.text.length > 0 ? byStyle.get(r.style.charStyleId) : undefined;
      const before = inStyle?.[inStyle.length - 1];
      if (before?.place === place && before.to === at) before.to += r.text.length;
      else inStyle?.push({ place, from: at, to: at + r.text.length });
      at += r.text.length;
    }
    work += WORK_PER_CHARACTER * (at + p.runs.length);
  };
  const walk = (blocks: readonly Block[]): void => {
    for (const b of blocks) {
      if (b.kind === "paragraph") visit(b);
      else if (b.kind === "table") for (const row of b.rows) for (const cell of row.cells) walk(cell.blocks);
      else if (b.kind === "shape" && b.text) walk(b.text.blocks);
    }
  };
  doc.blocks.forEach((b, i) => {
    top = i;
    walk([b]);
  });
  top = Infinity;
  for (const notes of [doc.footnotes, doc.endnotes]) for (const id in notes) walk(notes[id]!);
  // Sections that have the same header share it. Those with a STYLEREF read otherwise on each page.
  const bands = new Map<Block[], Place[]>();
  const named = Object.values(doc.fields ?? {}).some((f) => f?.spec?.type === "STYLEREF");
  const sections = named ? resolveSections(doc) : []; // where they begin matters only for those
  const withBands = named ? sections : [...doc.blocks.flatMap((b) => (b.kind === "paragraph" && b.style.sectionBreak ? [b.style.sectionBreak.props] : [])), doc.section]
    .map((props) => ({ props, startBlock: 0, endBlock: 0 }));
  for (const { props, startBlock, endBlock } of withBands) {
    for (const band of BAND_CONTAINERS) {
      const blocks = props[band];
      if (!blocks || bands.has(blocks)) continue;
      section = { startBlock, endBlock, places: [] };
      walk(blocks);
      bands.set(blocks, section.places);
    }
  }

  const piecesOf = ({ p, fields }: Place): Piece[] => {
    const pieces: Piece[] = [];
    const gone = struck?.get(p.id) ?? [];
    let at = 0;
    let next = 0;
    for (const r of p.runs) {
      const start = at;
      at += r.text.length;
      if (start === at) continue;
      while (fields[next] && fields[next]!.end <= start) next++;
      const field = fields[next];
      if (field && field.start <= start) {
        if (field.start === start && !gone.some((g) => g.start <= start && g.end >= field.end)) pieces.push({ start, end: field.end, text: field.stored, field });
      } else if (!r.style.hidden && r.style.footnoteRef === undefined && r.style.endnoteRef === undefined && !r.style.equation) {
        let from = start;
        for (const g of gone) {
          if (g.end <= from || g.start >= at) continue;
          if (g.start > from) pieces.push({ start: from, end: g.start, text: r.text.slice(from - start, g.start - start) });
          from = Math.min(at, g.end);
        }
        if (from < at) pieces.push({ start: from, end: at, text: r.text.slice(from - start) });
      }
    }
    return pieces;
  };

  // Then the rest, which may refer to anything. Undefined if it would be too much.
  let depth = 0;
  const textOf = (place: Place, from = 0, to = Infinity): string | undefined => {
    const pieces = (place.pieces ??= piecesOf(place));
    let out = "";
    for (let i = firstWhere(pieces.length, (k) => pieces[k]!.end > from); i < pieces.length && pieces[i]!.start < to; i++) {
      const { start, text, field } = pieces[i]!;
      const more = field ? valueOf(field) ?? text : text.slice(Math.max(0, from - start), to - start);
      work -= 1 + more.length;
      if (work < 0 || out.length + more.length > MAX_SHOWN) return undefined;
      out += more;
    }
    return oneLine(out);
  };
  const textOrMissing = (place: Place, from?: number, to?: number): string | undefined => {
    const text = textOf(place, from, to);
    return text === "" ? says().missing : text;
  };

  const target = (bookmark: string): { place: Place; from: number; to: number } | undefined => {
    const range = doc.bookmarks?.[bookmark];
    const place = range?.start && range.end ? places.get(range.start.blockId) : undefined;
    if (!range || !place) return undefined;
    if (range.whole) return { place, from: 0, to: Infinity };
    return { place, from: range.start.offset, to: range.end.blockId === range.start.blockId ? range.end.offset : Infinity };
  };

  /** The number of a paragraph as it is referred to from another one. */
  const numberFrom = (place: Place, list: ListPlace, show: RefShow): string => {
    if (show === "number") return withoutFullStop(markerText(list.def, list.level, list.counters));
    let from = 0;
    if (show === "relativeNumber" && place.list?.def === list.def) {
      while (from < list.level && place.list.counters[from] === list.counters[from]) from++;
    }
    return numberInContext(list, from);
  };
  const isBefore = (place: Place, at: number, f: Occurrence): boolean => (place === f.place ? at < f.start : place.order < f.place.order);

  /** What a STYLEREF says of one that it can show. */
  const ofStyle = (f: Occurrence, spec: Extract<FieldSpec, { type: "STYLEREF" }>, found: Found | undefined): string | undefined => {
    const list = found?.place.list;
    if (spec.number) return list ? bareNumber(list) : "0";
    if (!found) return says().missing;
    if (spec.show === "number" || spec.show === "fullNumber" || spec.show === "relativeNumber") return list ? numberFrom(f.place, list, spec.show) : "0";
    if (spec.show === "position" && !f.inBand) return isBefore(found.place, found.from, f) ? says().above : says().below;
    const text = (found.text ??= textOf(found.place, found.from, found.to));
    // An empty heading leaves a header empty, as in Word.
    return text === "" && !f.inBand ? says().missing : text?.slice(0, MAX_STYLE_TEXT).replace(/[\ud800-\udbff]$/, "");
  };

  const evaluate = (f: Occurrence): string | undefined => {
    const { spec, place } = f;
    if (spec.type === "STYLEREF") {
      const all = lookedFor(spec);
      return all && ofStyle(f, spec, all[f.foundBefore! - 1] ?? all[0]);
    }
    if (spec.type === "CITATION") {
      const cited = citations.citation(f.id);
      const text = cited && plain(cited);
      if (!text || (work -= 1 + text.length) < 0) return undefined;
      f.rich = cited;
      return text;
    }
    if (spec.type !== "REF" && spec.type !== "NOTEREF" && spec.type !== "PAGEREF") return undefined;
    const to = target(spec.bookmark);
    if (!to) return says().missing;
    if (spec.type === "PAGEREF") return undefined;
    if (spec.type === "NOTEREF") {
      const { runs } = to.place.p;
      work -= runs.length;
      if (work < 0) return undefined;
      const notes = sliceRuns(runs, to.from, Math.min(to.to, textOfRuns(runs).length))
        .filter((r) => r.style.footnoteRef !== undefined || r.style.endnoteRef !== undefined);
      return textOfRuns(notes) || says().missing;
    }
    const text = (): string | undefined => textOrMissing(to.place, to.from, to.to);
    if (spec.show === undefined) return text();
    if (spec.show === "position") return isBefore(to.place, to.from, f) ? says().above : says().below;
    const list = to.place.list;
    return list ? numberFrom(place, list, spec.show) : text(); // not numbered any more
  };
  function valueOf(f: Occurrence): string | undefined {
    if (f.value !== undefined) return f.value;
    if (f.busy) return ""; // it refers to itself
    if (depth >= MAX_DEPTH) return undefined;
    f.busy = true;
    depth++;
    const value = evaluate(f);
    depth--;
    f.busy = false;
    // What didn't work out once isn't tried again. (The page of a PAGEREF is the layout's.)
    return f.spec.type === "PAGEREF" && value === undefined ? undefined : (f.value = value === undefined ? f.stored : f.rich ? value : oneLine(value));
  }

  /** The text of a caption after its label and number. */
  const captionText = (place: Place): string | undefined => {
    const number = place.fields.find((f) => f.spec.type === "SEQ");
    work -= place.fields.length;
    return textOf(place, number?.end)?.replace(/^[\s:.\-–—]+/, "");
  };

  const ranges = new Map<string, ShownRange[]>();
  const shown = new Map<string, string>();
  const paragraphs = new Map<Paragraph, Paragraph>();
  const lists = new Map(Object.entries(doc.tocs ?? {}).map(([id, t]) => [id, parseTocInstruction(typeof t?.instruction === "string" ? t.instruction : "")]));
  for (const place of places.values()) {
    const { p, fields } = place;
    if (p.runs.length === 0) continue;
    const stored = textOfRuns(p.runs);
    const differ: ShownRange[] = [];
    const show = (start: number, end: number, text: string, rich?: RichText): void => {
      if (text !== stored.slice(start, end) || rich) differ.push({ start, end, text, ...(rich ? { rich } : {}) });
    };
    const entry = p.style.tocEntry;
    const entryTarget = entry && places.get(entry.targetId);
    const captions = entry?.tocId !== undefined ? lists.get(entry.tocId)?.captions : undefined;
    if (captions && entryTarget) {
      const text = captions.textOnly ? captionText(entryTarget) : textOf(entryTarget);
      if (text && text !== oneLine(stored)) show(0, stored.length, text);
    } else {
      if (typeof entry?.number === "string" && entryTarget && stored.startsWith(entry.number)) {
        const { list } = entryTarget;
        const gap = /^\s/.test(stored.slice(entry.number.length)) ? 1 : 0;
        if (list) show(0, entry.number.length, markerText(list.def, list.level, list.counters));
        else show(0, entry.number.length + gap, "");
      }
      for (const f of fields) {
        const value = valueOf(f);
        if (value === undefined) continue;
        if (!shown.has(f.id)) shown.set(f.id, value);
        // Text in one style is as good without its parts; italic ones have to be put in.
        show(f.start, f.end, value, f.rich?.some((s) => s.italic) ? f.rich : undefined);
      }
    }
    if (differ.length > 0) {
      ranges.set(p.id, differ);
      paragraphs.set(p, asShown(p, differ));
    }
  }
  const out: References = { doc: paragraphs.size === 0 ? doc : withParagraphs(doc, paragraphs, ranges), ranges, shown };

  // What a header says on each page.
  const targets: Found[][] = [];
  const fieldsOf = new Map<Block[], { model: Block[]; fields: Occurrence[]; read: Map<string, ReturnType<PageReferences["read"]>> }>();
  for (const [model, own] of bands) {
    const fields = own.flatMap((place) => place.fields);
    const looking = fields.flatMap((f) => (f.spec.type === "STYLEREF" ? lookedFor(f.spec) ?? [] : []));
    if (looking.length === 0) continue;
    for (const f of fields) {
      const all = f.spec.type === "STYLEREF" ? lookedFor(f.spec) : undefined;
      if (all && !targets.includes(all)) targets.push(all);
    }
    const band = { model, fields, read: new Map() };
    fieldsOf.set(model, band);
    fieldsOf.set(sameBand(model, replaceParagraphs(model, paragraphs)), band);
  }
  if (targets.length === 0) return out;
  const inBody = targets.map((all) => all.slice(0, firstWhere(all.length, (k) => all[k]!.place.top === Infinity)));
  out.pages = {
    targets: inBody.map((all) => all.map((t) => ({
      blockId: t.place.p.id, offset: toShownOffset(ranges.get(t.place.p.id), t.from),
      section: firstWhere(sections.length, (k) => sections[k]!.endBlock >= t.place.top),
      length: (t.text ??= textOf(t.place, t.from, t.to))?.length ?? 0,
    }))),
    read(blocks, at) {
      const band = fieldsOf.get(blocks);
      if (!band) return { blocks, ranges };
      const values = band.fields.map((f) => {
        const all = f.spec.type === "STYLEREF" ? lookedFor(f.spec) : undefined;
        const target = all ? targets.indexOf(all) : -1;
        return f.spec.type === "STYLEREF" && target >= 0 ? ofStyle(f, f.spec, inBody[target]![at(target, f.spec.last === true)]) ?? f.stored : valueOf(f);
      });
      const key = values.join("\n");
      let known = band.read.get(key);
      if (!known) {
        const here = new Map<string, ShownRange[]>();
        const now = new Map<Paragraph, Paragraph>();
        band.fields.forEach((f, i) => {
          const text = values[i];
          const rich = f.rich?.some((s) => s.italic) ? f.rich : undefined;
          if (text === undefined || (text === f.stored && !rich)) return;
          const { p } = f.place;
          here.set(p.id, [...(here.get(p.id) ?? []), { start: f.start, end: f.end, text, ...(rich ? { rich } : {}) }]);
          now.set(p, p);
        });
        for (const p of now.keys()) now.set(p, asShown(p, here.get(p.id)!));
        known = { blocks: sameBand(band.model, replaceParagraphs(band.model, now)), ranges: here };
        band.read.set(key, known);
      }
      return known;
    },
  };
  return out;
}

/** The document with the page numbers of its page references filled in, for a file: on
 *  screen the layout shows them. */
export function withPageNumbers(doc: Document, pageOf: (blockId: string) => string | undefined): Document {
  const paragraphs = new Map<Paragraph, Paragraph>();
  const all = new Map<string, ShownRange[]>();
  const pages = new Map<string, string>(); // by field id
  for (const f of Object.values(doc.fields ?? {})) {
    const at = f?.spec?.type === "PAGEREF" ? doc.bookmarks?.[f.spec.bookmark]?.start?.blockId : undefined;
    const page = at !== undefined ? pageOf(at) : undefined;
    if (page !== undefined) pages.set(f.id, page);
  }
  if (pages.size === 0) return doc;
  for (const p of paragraphsOf(doc)) {
    const ranges: ShownRange[] = [];
    let at = 0;
    let last: string | undefined;
    for (const r of p.runs) {
      const text = r.style.fieldId !== undefined && r.text !== "" ? pages.get(r.style.fieldId) : undefined;
      const end = at + r.text.length;
      if (text !== undefined && last === r.style.fieldId) ranges[ranges.length - 1]!.end = end;
      else if (text !== undefined) ranges.push({ start: at, end, text });
      last = r.style.fieldId;
      at = end;
    }
    if (ranges.length === 0) continue;
    all.set(p.id, ranges);
    paragraphs.set(p, asShown(p, ranges));
  }
  return withParagraphs(doc, paragraphs, all);
}

/** The document with what stands on the page for its tokens (tokens.ts), for copying and for text
 *  files, and where that differs. `shown` answers undefined for one that is to stay as it is. */
export function withTokensShown(doc: Document, shown: (p: Paragraph, token: Token) => string | undefined): { doc: Document; ranges: ReadonlyMap<string, ShownRange[]> } {
  const paragraphs = new Map<Paragraph, Paragraph>();
  const all = new Map<string, ShownRange[]>();
  for (const p of paragraphsOf(doc)) {
    const ranges = tokensIn(doc, p).flatMap((t): ShownRange[] => {
      const text = shown(p, t);
      return text === undefined ? [] : [{ start: t.start, end: t.end, text }];
    });
    if (ranges.length === 0) continue;
    all.set(p.id, ranges);
    paragraphs.set(p, asShown(p, ranges));
  }
  return { doc: all.size > 0 ? withParagraphs(doc, paragraphs, all) : doc, ranges: all };
}

/** The document as it reads once what is struck is gone, to count its words. */
export function withoutStruck({ doc, ranges }: References, struck: StruckText): Document {
  const paragraphs = new Map<Paragraph, Paragraph>();
  for (const p of paragraphsOf(doc)) {
    const gone = struck.get(p.id);
    if (!gone) continue;
    const differ = ranges.get(p.id);
    const runs: Run[] = [];
    let from = 0;
    for (const g of [...gone, { start: Infinity, end: Infinity }]) {
      const start = Math.min(textOfRuns(p.runs).length, toShownOffset(differ, g.start));
      if (start > from) runs.push(...sliceRuns(p.runs, from, start));
      from = Math.max(from, toShownOffset(differ, g.end));
    }
    paragraphs.set(p, { ...p, runs: runs.length > 0 ? runs : [{ text: "", style: p.runs[0]!.style }] });
  }
  return paragraphs.size > 0 ? withParagraphs(doc, paragraphs, new Map()) : doc;
}

/** The text of a paragraph of the model as it reads, or as a list of headings has it: without the
 *  numbers of its notes. */
export function displayText(doc: Document, p: Paragraph, listed = false): string {
  const ranges = resolveReferences(doc).ranges.get(p.id);
  const { runs } = ranges ? asShown(p, ranges) : p;
  return listed ? saidByRuns(runs.filter((r) => noteOf(r.style) === undefined)) : textOfRuns(runs);
}

function asShown(p: Paragraph, ranges: ShownRange[]): Paragraph {
  const visible: Run[] = [];
  let at = 0; // where the run begins
  let done = 0; // how far the text is taken over
  let next = 0;
  for (const run of p.runs) {
    const end = at + run.text.length;
    for (let r = ranges[next]; r && r.start < end; r = ranges[next]) {
      if (r.start > done) visible.push({ ...run, text: run.text.slice(done - at, r.start - at) });
      if (r.start >= at && r.text) visible.push(...(r.rich ? richRuns(r.rich, run.style, false) : [{ text: r.text, style: run.style }]));
      done = Math.min(r.end, end);
      if (r.end > end) break; // it goes on in the next run
      next++;
    }
    if (end > done) visible.push(done > at ? { ...run, text: run.text.slice(done - at) } : run);
    at = done = end;
  }
  // Text for a paragraph that has none.
  for (const r of ranges.slice(next)) if (r.text && r.start >= at) visible.push({ text: r.text, style: p.runs[0]!.style });
  return {
    ...p,
    runs: visible.length > 0 ? visible : [{ text: "", style: p.runs[0]!.style }],
    revision: revisionOf(p.revision, ranges.map((r) => `${r.start} ${r.rich ? JSON.stringify(r.rich) : r.text}`)),
  };
}

/** Lines are cached by id and revision, so what looks different needs another revision,
 *  and the same one each time it looks the same. Negative, as no edit's is. */
function revisionOf(revision: number, content: (string | number)[]): number {
  let [a, b] = [0xdeadbeef ^ revision, 0x41c6ce57 ^ revision];
  for (const ch of content.join("\n")) {
    const code = ch.codePointAt(0)!;
    a = Math.imul(a ^ code, 2654435761);
    b = Math.imul(b ^ code, 1597334677);
  }
  return -1 - (((b >>> 0) & 0xfffff) * 0x100000000 + (a >>> 0));
}

/** The blocks with other paragraphs in them. The same list again if it has none of those. */
function replaceParagraphs<B extends Block>(blocks: B[], paragraphs: ReadonlyMap<Paragraph, Paragraph>): B[] {
  let out: B[] | undefined;
  blocks.forEach((b, i) => {
    const revisions: number[] = [];
    const inside = <C extends Block>(list: C[]): C[] => {
      const changed = replaceParagraphs(list, paragraphs);
      if (changed !== list) changed.forEach((c, k) => c !== list[k] && revisions.push(k, c.revision));
      return changed;
    };
    let now: Block = b;
    if (b.kind === "paragraph") now = paragraphs.get(b) ?? b;
    else if (b.kind === "table") {
      const rows = b.rows.map((row, r) => {
        const cells = row.cells.map((cell, c) => {
          const content = inside(cell.blocks);
          if (content === cell.blocks) return cell;
          revisions.push(r, c);
          return { ...cell, blocks: content };
        });
        return cells.some((c, k) => c !== row.cells[k]) ? { ...row, cells } : row;
      });
      if (revisions.length > 0) now = { ...b, rows, revision: revisionOf(b.revision, revisions) };
    } else if (b.kind === "shape" && b.text) {
      const content = inside(b.text.blocks);
      if (revisions.length > 0) now = { ...b, text: { ...b.text, blocks: content }, revision: revisionOf(b.revision, revisions) };
    }
    if (now !== b) (out ??= blocks.slice())[i] = now as B;
  });
  return out ?? blocks;
}

const bandsAsShown = new WeakMap<Block[], Map<string, Block[]>>();

/** The same array each time a header reads the same, as the layout knows a header by it: else
 *  every key pressed would lay out those of all pages again. */
function sameBand(model: Block[], shown: Block[]): Block[] {
  if (shown === model) return model;
  let known = bandsAsShown.get(model);
  if (!known) bandsAsShown.set(model, (known = new Map()));
  const key = shown.map((b) => b.revision).join(" ");
  const before = known.get(key);
  if (before) return before;
  if (known.size >= 2000) known.clear();
  known.set(key, shown);
  return shown;
}

/** The document with other paragraphs, and its bookmarks where they are in those. */
function withParagraphs(doc: Document, paragraphs: ReadonlyMap<Paragraph, Paragraph>, ranges: ReadonlyMap<string, ShownRange[]>): Document {
  const replace = <B extends Block>(blocks: B[]): B[] => replaceParagraphs(blocks, paragraphs);
  const notes = (all: Record<string, Paragraph[]>): Record<string, Paragraph[]> =>
    Object.fromEntries(Object.entries(all).map(([id, paras]) => [id, replace(paras)]));

  const move = (p: DocPosition): DocPosition => ({ ...p, offset: toShownOffset(ranges.get(p.blockId), p.offset) });
  const bookmarks = doc.bookmarks && Object.fromEntries(Object.entries(doc.bookmarks).map(([name, r]) => [name, r?.start && r.end ? { ...r, start: move(r.start), end: move(r.end) } : r]));

  const withBands = <S extends SectionProps | SectionPatch>(section: S): S => {
    const now = { ...section };
    for (const band of BAND_CONTAINERS) if (section[band]) now[band] = sameBand(section[band], replace(section[band]));
    return BAND_CONTAINERS.some((band) => now[band] !== section[band]) ? now : section;
  };
  const blocks = replace(doc.blocks).slice();
  blocks.forEach((b, i) => {
    const end = b.kind === "paragraph" ? b.style.sectionBreak : undefined;
    if (b.kind !== "paragraph" || !end) return;
    const props = withBands(end.props);
    if (props !== end.props) blocks[i] = { ...b, style: { ...b.style, sectionBreak: { ...end, props } } };
  });
  return {
    ...doc,
    section: withBands(doc.section),
    blocks,
    ...(bookmarks ? { bookmarks } : {}),
    ...(doc.footnotes ? { footnotes: notes(doc.footnotes) } : {}),
    ...(doc.endnotes ? { endnotes: notes(doc.endnotes) } : {}),
  };
}

// ---------------------------------------------------------------------------
// Places

/** The first of `n` for which this is so, or `n`. It is so for all that follow. */
function firstWhere(n: number, isSo: (i: number) => boolean): number {
  let [from, to] = [0, n];
  while (from < to) {
    const mid = (from + to) >> 1;
    if (isSo(mid)) to = mid;
    else from = mid + 1;
  }
  return from;
}

const shownStarts = new WeakMap<readonly ShownRange[], number[]>();

/** Where each range begins in the text as shown. */
function startsOf(ranges: readonly ShownRange[]): number[] {
  let starts = shownStarts.get(ranges);
  if (starts) return starts;
  let shift = 0;
  starts = ranges.map((r) => {
    const start = r.start + shift;
    shift += r.text.length - (r.end - r.start);
    return start;
  });
  shownStarts.set(ranges, starts);
  return starts;
}

/** The model offsets of a stretch of the text as shown. A stretch within a range is that
 *  range, less its first character if it isn't where the range begins: there the caret
 *  can't be, and so each offset belongs to one line of a range that is broken over two. */
export function modelRange(ranges: readonly ShownRange[], start: number, end: number): { start: number; end: number; inRange: boolean } {
  const starts = startsOf(ranges);
  const i = firstWhere(starts.length, (k) => starts[k]! > start) - 1;
  const r = ranges[i];
  if (r) {
    const [first, last] = [starts[i]!, starts[i]! + r.text.length];
    if (end <= last && start < last) {
      const later = Math.min(r.start + 1, r.end);
      return { start: start === first ? r.start : later, end: end === last ? r.end : later, inRange: true };
    }
  }
  /** Shown minus model, after the ranges before `k`. */
  const shift = (k: number): number => (k === 0 ? 0 : starts[k - 1]! + ranges[k - 1]!.text.length - ranges[k - 1]!.end);
  return { start: start - shift(i + 1), end: end - shift(firstWhere(starts.length, (k) => starts[k]! >= end)), inRange: false };
}

/** Where a place in the text as shown is in the model. Inside a range it is the range's
 *  start, or its end if `after`. */
export function toModelOffset(ranges: readonly ShownRange[] | undefined, offset: number, after = false): number {
  if (!ranges) return offset;
  const starts = startsOf(ranges);
  let i = firstWhere(starts.length, (k) => starts[k]! >= offset) - 1;
  if (after) while (starts[i + 1] === offset && ranges[i + 1]!.text === "") i++;
  const r = ranges[i];
  if (!r) return offset;
  const last = starts[i]! + r.text.length;
  if (offset < last) return after ? r.end : r.start;
  return offset - last + r.end;
}

/** Where a place in the model is in the text as shown. */
export function toShownOffset(ranges: readonly ShownRange[] | undefined, offset: number): number {
  if (!ranges) return offset;
  const i = firstWhere(ranges.length, (k) => ranges[k]!.start >= offset) - 1;
  const r = ranges[i];
  if (!r) return offset;
  const start = startsOf(ranges)[i]!;
  return offset < r.end ? start : start + r.text.length + offset - r.end;
}
