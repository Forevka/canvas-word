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

import type { Block, Document, FieldSpec, PageNumFmt, Paragraph, Run } from "./model/document";
import { BAND_CONTAINERS } from "./model/document";
import { formatListNumber, markerText, type ListDefinition, type ListNumberFormat } from "./model/lists";
import { sliceRuns } from "./model/ops";
import { paragraphsOf, textOfRuns } from "./model/text";
import type { DocPosition } from "./model/position";
import { parseTocInstruction, styleHeadingLevel } from "./toc";
import { deriveCitations, richRuns } from "./citations/derive";
import { plain } from "./citations/text";
import type { RichText } from "./citations/types";

/** Shown by a cross-reference whose target has been deleted. */
export const MISSING_REFERENCE = "[reference not found]";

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
  list?: ListPlace;
  fields: Occurrence[];
}

/** The runs in one paragraph that are the result of a field. */
interface Occurrence {
  id: string;
  spec: FieldSpec;
  start: number;
  end: number;
  place: Place;
  /** How many headings of each level came before (STYLEREF). */
  headingsBefore?: number;
  value?: string;
  rich?: RichText;
  busy?: boolean;
}

const DERIVED: ReadonlySet<string> = new Set<FieldSpec["type"]>(["SEQ", "STYLEREF", "REF", "NOTEREF", "PAGEREF", "CITATION"]);
/** Does this field show something that follows from the rest of the document? (The page
 *  of a PAGEREF is filled in by the layout, as that of a PAGE field is.) */
export const isDerivedField = (spec: FieldSpec | undefined): boolean => spec !== undefined && DERIVED.has(spec.type);

const LIST_FORMAT: Record<PageNumFmt, ListNumberFormat> = {
  arabic: "decimal", roman: "lowerRoman", Roman: "upperRoman", alpha: "lowerLetter", Alpha: "upperLetter",
};

const oneLine = (text: string): string => text.replace(/[\t\v\r\n]+/g, " ").trim();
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
      const ref = b.kind === "paragraph" ? b.style.list : undefined;
      const def = ref && doc.lists?.[ref.listId];
      if (!ref || !def) continue;
      const level = Math.min(ref.level, def.levels.length - 1);
      const stack = counters.get(ref.listId) ?? [];
      stack[ref.level] = (stack[ref.level] ?? (def.levels[level]?.start ?? 1) - 1) + 1;
      stack.length = ref.level + 1;
      counters.set(ref.listId, stack);
      if (def.levels[level]?.format !== "bullet") places.set(b.id, { def, level, counters: stack.slice() });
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
  Math.min(level, ...[...(l.def.levels[level]?.text ?? "").matchAll(/%(\d)/g)].map((m) => Number(m[1]) - 1));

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
  const text = l.def.levels[l.level]?.text.match(/%\d(?:.*%\d)?/)?.[0] ?? "";
  const levels = l.def.levels.map((level, i) => (i === l.level ? { ...level, text } : level));
  return markerText({ ...l.def, levels }, l.level, l.counters);
}

// ---------------------------------------------------------------------------

/** Nothing here depends on another paragraph. */
function isPlain(doc: Document): boolean {
  if (doc.tocs) return false;
  for (const id in doc.fields) if (isDerivedField(doc.fields[id]!.spec)) return false;
  return !doc.blocks.some((b) => b.kind === "paragraph" && b.style.tocEntry?.number !== undefined);
}

/** All that citations say in one document: many places can show the same long one. */
const MAX_CITED = 5_000_000;

const cache = new WeakMap<Document, References>();

/** What captions, cross-references and list entries show in this document. Pure, and
 *  remembered by document, so asking again costs nothing. */
export function resolveReferences(doc: Document): References {
  let r = cache.get(doc);
  if (!r) cache.set(doc, (r = isPlain(doc) ? { doc, ranges: new Map(), shown: new Map() } : resolve(doc)));
  return r;
}

function resolve(doc: Document): References {
  const numbers = numberedParagraphs(doc);
  const citations = deriveCitations(doc);
  const places = new Map<string, Place>();
  const headings: Place[][] = []; // by level
  const sequences = new Map<string, { n: number; section: number }>(); // by label
  const headingLevels = new Map<string, number | null>(); // by style
  let order = 0;
  let room = MAX_CITED; // that is left

  const headingLevelOf = (p: Paragraph): number | null => {
    const id = p.style.namedStyle;
    if (id === undefined) return null;
    let level = headingLevels.get(id);
    if (level === undefined) headingLevels.set(id, (level = styleHeadingLevel(id, doc)));
    return level;
  };

  const next = (spec: Extract<FieldSpec, { type: "SEQ" }>): string => {
    const key = spec.label.toLowerCase();
    // Counts the headings up to that level: another one means another section.
    let section = 0;
    for (let l = 1; l <= (spec.resetLevel ?? 0); l++) section += headings[l]?.length ?? 0;
    const last = sequences.get(key);
    const before = last && (spec.resetLevel === undefined || last.section === section) ? last.n : 0;
    const n = spec.start ?? (spec.repeat ? before : before + 1);
    sequences.set(key, { n, section });
    return n < 1 ? String(n) : formatListNumber(n, LIST_FORMAT[spec.numFmt ?? "arabic"]);
  };

  // First the walk in reading order: headings and sequence numbers.
  const visit = (p: Paragraph): void => {
    const place: Place = { p, order: order++, fields: [] };
    if (!places.has(p.id)) places.set(p.id, place);
    const list = numbers.get(p.id);
    if (list) place.list = list;
    const heading = headingLevelOf(p);
    if (heading !== null) (headings[heading] ??= []).push(place);

    let at = 0;
    for (const r of p.runs) {
      const id = r.style.fieldId;
      const spec = id !== undefined ? doc.fields?.[id]?.spec : undefined;
      const last = place.fields[place.fields.length - 1];
      if (id !== undefined && spec && isDerivedField(spec) && r.text.length > 0) {
        if (last?.id === id && last.end === at) last.end += r.text.length;
        else {
          const field: Occurrence = { id, spec, start: at, end: at + r.text.length, place };
          if (spec.type === "SEQ") field.value = next(spec);
          else if (spec.type === "CITATION") {
            const says = citations.citation(id);
            const text = says && plain(says);
            if (text && (room -= text.length) >= 0) [field.rich, field.value] = [says, text];
          }
          else if (spec.type === "STYLEREF") field.headingsBefore = headings[spec.level]?.length ?? 0;
          place.fields.push(field);
        }
      }
      at += r.text.length;
    }
  };
  const walk = (blocks: readonly Block[]): void => {
    for (const b of blocks) {
      if (b.kind === "paragraph") visit(b);
      else if (b.kind === "table") for (const row of b.rows) for (const cell of row.cells) walk(cell.blocks);
      else if (b.kind === "shape" && b.text) walk(b.text.blocks);
    }
  };
  walk(doc.blocks);
  for (const notes of [doc.footnotes, doc.endnotes]) for (const id in notes) walk(notes[id]!);
  for (const band of BAND_CONTAINERS) walk(doc.section[band] ?? []);

  // Then the rest, which may refer to anything.
  const textOf = ({ p, fields }: Place, from = 0, to = Infinity): string => {
    let out = "";
    let at = 0;
    let last: Occurrence | undefined;
    for (const r of p.runs) {
      const start = at;
      at += r.text.length;
      if (at <= from || start >= to) continue;
      const field = fields.find((f) => f.start <= start && start < f.end);
      if (field) {
        if (field !== last) out += valueOf(field) ?? textOfRuns(sliceRuns(p.runs, field.start, field.end));
        last = field;
      } else if (!r.style.hidden && r.style.footnoteRef === undefined && r.style.endnoteRef === undefined && !r.style.equation) {
        out += r.text.slice(Math.max(0, from - start), to - start);
      }
    }
    return oneLine(out);
  };

  const target = (bookmark: string): { place: Place; from: number; to: number } | undefined => {
    const range = doc.bookmarks?.[bookmark];
    const place = range && places.get(range.start.blockId);
    if (!place) return undefined;
    if (range.whole) return { place, from: 0, to: Infinity };
    return { place, from: range.start.offset, to: range.end.blockId === range.start.blockId ? range.end.offset : Infinity };
  };

  const evaluate = (f: Occurrence): string | undefined => {
    const { spec, place } = f;
    if (spec.type === "STYLEREF") {
      const all = headings[spec.level] ?? [];
      const heading = all[f.headingsBefore! - 1] ?? all[0];
      if (spec.number) return heading?.list ? bareNumber(heading.list) : "0";
      return heading ? textOf(heading) || MISSING_REFERENCE : MISSING_REFERENCE;
    }
    if (spec.type !== "REF" && spec.type !== "NOTEREF" && spec.type !== "PAGEREF") return undefined;
    const to = target(spec.bookmark);
    if (!to) return MISSING_REFERENCE;
    if (spec.type === "PAGEREF") return undefined;
    if (spec.type === "NOTEREF") {
      const notes = sliceRuns(to.place.p.runs, to.from, Math.min(to.to, textOfRuns(to.place.p.runs).length))
        .filter((r) => r.style.footnoteRef !== undefined || r.style.endnoteRef !== undefined);
      return textOfRuns(notes) || MISSING_REFERENCE;
    }
    const text = (): string => textOf(to.place, to.from, to.to) || MISSING_REFERENCE;
    if (spec.show === undefined) return text();
    if (spec.show === "position") {
      const before = to.place === place ? to.from < f.start : to.place.order < place.order;
      return before ? "above" : "below";
    }
    const list = to.place.list;
    if (!list) return text(); // the target isn't numbered any more
    if (spec.show === "number") return withoutFullStop(markerText(list.def, list.level, list.counters));
    let from = 0;
    if (spec.show === "relativeNumber" && place.list?.def === list.def) {
      while (from < list.level && place.list.counters[from] === list.counters[from]) from++;
    }
    return numberInContext(list, from);
  };
  function valueOf(f: Occurrence): string | undefined {
    if (f.value !== undefined) return f.value;
    if (f.busy) return ""; // it refers to itself
    f.busy = true;
    const value = evaluate(f);
    f.busy = false;
    return value === undefined ? undefined : (f.value = oneLine(value));
  }

  /** The text of a caption after its label and number. */
  const captionText = (place: Place): string => {
    const number = place.fields.find((f) => f.spec.type === "SEQ");
    return textOf(place, number?.end ?? 0).replace(/^[\s:.\-–—]+/, "");
  };

  const ranges = new Map<string, ShownRange[]>();
  const shown = new Map<string, string>();
  const paragraphs = new Map<string, Paragraph>();
  const lists = new Map(Object.entries(doc.tocs ?? {}).map(([id, t]) => [id, parseTocInstruction(t.instruction)]));
  for (const place of places.values()) {
    const { p, fields } = place;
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
      if (entry?.number !== undefined && entryTarget && stored.startsWith(entry.number)) {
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
      paragraphs.set(p.id, asShown(p, differ));
    }
  }
  if (paragraphs.size === 0) return { doc, ranges, shown };
  return { doc: withParagraphs(doc, paragraphs, ranges), ranges, shown };
}

/** The document with the page numbers of its page references filled in, for a file: on
 *  screen the layout shows them. */
export function withPageNumbers(doc: Document, pageOf: (blockId: string) => number | undefined): Document {
  const paragraphs = new Map<string, Paragraph>();
  const all = new Map<string, ShownRange[]>();
  const pages = new Map<string, string>(); // by field id
  for (const f of Object.values(doc.fields ?? {})) {
    const at = f.spec?.type === "PAGEREF" ? doc.bookmarks?.[f.spec.bookmark]?.start.blockId : undefined;
    const page = at !== undefined ? pageOf(at) : undefined;
    if (page !== undefined) pages.set(f.id, String(page));
  }
  if (pages.size === 0) return doc;
  for (const p of paragraphsOf(doc)) {
    const ranges: ShownRange[] = [];
    let at = 0;
    let last: string | undefined;
    for (const r of p.runs) {
      const text = r.style.fieldId !== undefined ? pages.get(r.style.fieldId) : undefined;
      const end = at + r.text.length;
      if (text !== undefined && last === r.style.fieldId) ranges[ranges.length - 1]!.end = end;
      else if (text !== undefined) ranges.push({ start: at, end, text });
      last = r.style.fieldId;
      at = end;
    }
    if (ranges.length === 0) continue;
    all.set(p.id, ranges);
    paragraphs.set(p.id, asShown(p, ranges));
  }
  return withParagraphs(doc, paragraphs, all);
}

/** The text of a paragraph of the model as it reads. */
export function displayText(doc: Document, p: Paragraph): string {
  const ranges = resolveReferences(doc).ranges.get(p.id);
  return textOfRuns(ranges ? asShown(p, ranges).runs : p.runs);
}

function asShown(p: Paragraph, ranges: ShownRange[]): Paragraph {
  const runs: Run[] = [];
  let at = 0;
  for (const r of ranges) {
    runs.push(...sliceRuns(p.runs, at, r.start));
    const { style } = sliceRuns(p.runs, r.start, r.end)[0]!;
    if (r.rich) runs.push(...richRuns(r.rich, style, false));
    else if (r.text) runs.push({ text: r.text, style });
    at = r.end;
  }
  runs.push(...sliceRuns(p.runs, at, Infinity));
  const visible = runs.filter((r) => r.text.length > 0);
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

/** The document with other paragraphs, and its bookmarks where they are in those. */
function withParagraphs(doc: Document, paragraphs: ReadonlyMap<string, Paragraph>, ranges: ReadonlyMap<string, ShownRange[]>): Document {
  const replace = <B extends Block>(blocks: B[]): B[] => {
    let out: B[] | undefined;
    blocks.forEach((b, i) => {
      const revisions: number[] = [];
      const inside = <C extends Block>(list: C[]): C[] => {
        const changed = replace(list);
        if (changed !== list) changed.forEach((c, k) => c !== list[k] && revisions.push(k, c.revision));
        return changed;
      };
      let now: Block = b;
      if (b.kind === "paragraph") now = paragraphs.get(b.id) ?? b;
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
  };
  const notes = (all: Record<string, Paragraph[]>): Record<string, Paragraph[]> =>
    Object.fromEntries(Object.entries(all).map(([id, paras]) => [id, replace(paras)]));

  const move = (p: DocPosition): DocPosition => ({ ...p, offset: toShownOffset(ranges.get(p.blockId), p.offset) });
  const bookmarks = doc.bookmarks && Object.fromEntries(Object.entries(doc.bookmarks).map(([name, r]) => [name, { ...r, start: move(r.start), end: move(r.end) }]));

  const section = { ...doc.section };
  for (const band of BAND_CONTAINERS) if (section[band]) section[band] = replace(section[band]);
  return {
    ...doc,
    section: BAND_CONTAINERS.some((band) => section[band] !== doc.section[band]) ? section : doc.section,
    blocks: replace(doc.blocks),
    ...(bookmarks ? { bookmarks } : {}),
    ...(doc.footnotes ? { footnotes: notes(doc.footnotes) } : {}),
    ...(doc.endnotes ? { endnotes: notes(doc.endnotes) } : {}),
  };
}

// ---------------------------------------------------------------------------
// Places

/** The model offsets of a stretch of the text as shown. A stretch within a range is that
 *  range, less its first character if it isn't where the range begins: there the caret
 *  can't be, and so each offset belongs to one line of a range that is broken over two. */
export function modelRange(ranges: readonly ShownRange[], start: number, end: number): { start: number; end: number; inRange: boolean } {
  let shift = 0; // shown minus model
  let from: number | undefined;
  for (const r of ranges) {
    const [first, last] = [r.start + shift, r.start + shift + r.text.length];
    if (start >= first && end <= last && start < last) {
      const later = Math.min(r.start + 1, r.end);
      return { start: start === first ? r.start : later, end: end === last ? r.end : later, inRange: true };
    }
    if (from === undefined && start < first) from = start - shift;
    if (end <= first) break;
    shift = last - r.end;
  }
  return { start: from ?? start - shift, end: end - shift, inRange: false };
}

/** Where a place in the text as shown is in the model. Inside a range it is the range's
 *  start, or its end if `after`. */
export function toModelOffset(ranges: readonly ShownRange[] | undefined, offset: number, after = false): number {
  let shift = 0;
  for (const r of ranges ?? []) {
    const [first, last] = [r.start + shift, r.start + shift + r.text.length];
    if (offset <= first && !(after && first === last && offset === first)) break;
    if (offset < last) return after ? r.end : r.start;
    shift = last - r.end;
  }
  return offset - shift;
}

/** Where a place in the model is in the text as shown. */
export function toShownOffset(ranges: readonly ShownRange[] | undefined, offset: number): number {
  let shift = 0;
  for (const r of ranges ?? []) {
    if (offset <= r.start) break;
    if (offset < r.end) return r.start + shift;
    shift += r.text.length - (r.end - r.start);
  }
  return offset + shift;
}
