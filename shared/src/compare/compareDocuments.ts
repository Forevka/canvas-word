// Two versions of a document → one that has everything of both, and what came, went or
// changed in it. The way Word sees it: text is there or not, and so is the end of each
// paragraph; take away what came and the first version is left, take away what went and it
// is the second.

import { freshId } from "../ids";
import {
  BAND_CONTAINERS, type Block, type CharStyle, type Document, type FieldDef, type ImageBlock, type Paragraph, type ParaStyle, type Run, type SectionBreakType, type SectionPatch, type SectionProps, type TableBlock, type TableRow, type Watermark,
} from "../model/document";
import type { CarriedPart } from "../model/carried";
import type { ListDefinition } from "../model/lists";
import { foldRegistries, reconcileSource } from "../model/merge";
import { noteFromFile } from "../model/notes";
import { gridColumnCount, normalizeRuns, sliceRuns } from "../model/ops";
import { DEFAULT_CHAR_STYLE } from "../model/defaults";
import { effectiveSection } from "../model/sections";
import { textOfRuns } from "../model/text";
import { sourcesOf } from "../citations/clean";
import { sameSource } from "../citations/sources";
import { isAddinField } from "../fields";
import { resolveReferences } from "../references";
import { align, bagOf, columnsOf, describeBlock, describeRow, textOfBlocks, textOfRow, type Alignable } from "./align";
import type { Pair } from "./sequence";
import { sameProps, styleChange } from "./styles";
import { compareTokens, ownText, plainText, tokensOf, type Token, type TokenKeys } from "./text";

export type CompareSide = "ins" | "del";
export type CompareWhere = "body" | "header" | "footer" | "footnote" | "endnote";

/** One thing that a person would call a change. */
export interface CompareChange {
  /** "other": something that Word has no tracked change for; `what` says what. */
  kind: "insert" | "delete" | "replace" | "format" | "move" | "other";
  where: CompareWhere;
  /** What was there and what there is now, shortened. A line for each paragraph. */
  before: string;
  after: string;
  /** Where it begins, in the document with everything. For what was moved: where it is now. */
  at: { blockId: string; offset: number };
  /** For what was moved: where it was. */
  from?: { blockId: string; offset: number };
  what?: "tableFormat" | "objectFormat" | "pageSetup" | "contents" | "watermark";
  /** For "format": what it was and is, as far as it differs. Of the text, and of the paragraph. */
  text?: { before: Partial<CharStyle>; after: Partial<CharStyle> };
  paragraph?: { before: Partial<ParaStyle>; after: Partial<ParaStyle> };
}

/** Something in the document that came, went or looks different. `change` is an index. */
export type CompareMark = { change: number } & (
  | { type: "text"; side: CompareSide; blockId: string; start: number; end: number }
  | { type: "textFormat"; blockId: string; start: number; end: number; before: Partial<CharStyle> }
  /** The end of a paragraph. A whole paragraph is that and all of its text. */
  | { type: "paragraph"; side: CompareSide; blockId: string }
  | { type: "paragraphFormat"; blockId: string; before: Partial<ParaStyle> }
  | { type: "row"; side: CompareSide; tableId: string; row: number }
  /** A table, picture, shape or equation. */
  | { type: "block"; side: CompareSide; blockId: string }
);

export interface Comparison {
  /** With everything of both. */
  doc: Document;
  changes: CompareChange[];
  marks: CompareMark[];
}

export interface CompareOptions {
  /** What tells pictures apart, by their `src`. By default that is their `mediaId`. */
  imageKeys?: Readonly<Record<string, string>>;
}

export function compareDocuments(before: Document, after: Document, opts: CompareOptions = {}): Comparison {
  // Captions, cross-references and citations as they read in each.
  return new Comparer(withSourcesOf(resolveReferences(before).doc, after), resolveReferences(after).doc, opts).run();
}

/** Both are versions of one document: a source that was corrected is still the same source, and
 *  as it is now, like the style to cite in. */
function withSourcesOf(before: Document, after: Document): Document {
  const sources = new Map(sourcesOf(before));
  for (const [tag, now] of sourcesOf(after)) {
    const was = sources.get(tag);
    if (was && (sameSource(was, now) || was.title === now.title || JSON.stringify(was.author) === JSON.stringify(now.author))) sources.set(tag, now);
  }
  const settings = after.citationSettings ?? before.citationSettings;
  return { ...before, ...(before.sources ? { sources: Object.fromEntries(sources) } : {}), ...(settings ? { citationSettings: settings } : {}) };
}

const EXCERPT = 400;
/** Fewer words than this can be the same by chance, in two places. */
const MOVED_WORDS = 3;

type NoteKind = "footnote" | "endnote";
const NOTES = [["footnote", "footnotes", "footnoteRef"], ["endnote", "endnotes", "endnoteRef"]] as const;

class Comparer {
  private readonly changes: CompareChange[] = [];
  private readonly marks: CompareMark[] = [];
  private where: CompareWhere = "body";
  /** The change that goes on with what comes or goes next. */
  private edit: CompareChange | undefined;
  /** And the one that goes on if the next thing changed in the same way. */
  private restyled: { change: CompareChange; how: string } | undefined;
  /** Where the text of the second document's paragraphs ended up. */
  private readonly places = new Map<string, { from: number; to: number; blockId: string; at: number }[]>();
  private readonly noteCount = { footnote: 0, endnote: 0 };
  /** The first document's notes, by those of the second that they became. */
  private readonly notes = { footnote: new Map<string, string>(), endnote: new Map<string, string>() };
  private readonly keys: { a: TokenKeys; b: TokenKeys };
  private readonly b: ReturnType<typeof reconcileSource>;
  private readonly imageKey: (b: Pick<ImageBlock, "src" | "mediaId" | "externalSrc">) => string;
  private readonly watermark: Watermark | undefined;
  private readonly ownText = (runs: readonly Run[]): string => ownText(runs, (id) => this.b.fields[id]);

  constructor(private readonly before: Document, after: Document, opts: CompareOptions) {
    this.b = reconcileSource(before, after);
    this.watermark = after.watermark;
    this.shareLists(after);
    this.shareSourceLists(after);
    // Bookmarks keep their names (see `finish`), and so do the fields that refer to them.
    for (const [id, now] of Object.entries(this.b.idMap.fields)) {
      const def = after.fields![id]!;
      if (def.spec && "bookmark" in def.spec) this.b.fields[now] = { ...def, id: now };
    }
    this.imageKey = (b) => opts.imageKeys?.[b.src] ?? b.mediaId ?? b.externalSrc ?? b.src;
    const field = (id: string) => this.b.fields[id];
    const held = new Map<string, string>();
    const object = (sdts: Document["sdts"]) => {
      const known = new Map<string, string>(); // it can be in many places, and be large
      return (id: string): string => {
        let key = known.get(id);
        if (key === undefined) {
          const inside = JSON.stringify(heldBy(sdts?.[id]?.object?.parts));
          if (!held.has(inside)) held.set(inside, String(held.size));
          known.set(id, (key = held.get(inside)!));
        }
        return key;
      };
    };
    this.keys = {
      a: { field, object: object(before.sdts), note: (kind, id) => `${kind} ${id}` },
      b: { field, object: object(this.b.sdts), note: (kind, id) => `${kind} ${this.notes[kind].get(id) ?? `new ${id}`}` },
    };
  }

  run(): Comparison {
    this.pairNotes();
    const section = this.sectionOf(this.before.section, this.b.sourceSection) as SectionProps;
    const blocks = this.body(this.before.blocks, this.b.sourceBlocks);
    const doc = foldRegistries(this.before, this.b, section, blocks);
    const [old, now] = [this.before.watermark, this.watermark];
    const look = (w: Watermark | undefined): string => JSON.stringify(w?.kind === "picture" ? { ...w, src: this.imageKey(w), mediaId: undefined } : w);
    if (look(old) !== look(now)) this.other("watermark", "");
    if (now) doc.watermark = now;
    else delete doc.watermark;
    this.finish(doc);
    this.partSourceLists(doc);
    return { doc, changes: this.changes, marks: this.marks };
  }

  // ---- what goes with the text --------------------------------------------------------------

  /** A list that is in both is one list, or its numbers would begin again at every change. */
  private shareLists(after: Document): void {
    const mine = this.before.lists ?? {};
    const text = (def: ListDefinition): string => JSON.stringify(def.levels.map((l) => [l.format, l.text, l.bulletChar, l.start]));
    const shared = new Map<string, string>();
    const taken = new Set<string>();
    for (const same of [true, false]) {
      for (const [id, def] of Object.entries(after.lists ?? {})) {
        const now = this.b.idMap.lists[id] ?? id;
        if (shared.has(now)) continue;
        const to = same ? (mine[id] && text(mine[id]) === text(def) ? id : undefined) : Object.keys(mine).find((x) => !taken.has(x) && text(mine[x]!) === text(def));
        if (to === undefined) continue;
        taken.add(to);
        shared.set(now, to);
        if (now !== to) delete this.b.lists[now];
      }
    }
    for (const b of everyBlock([...this.b.sourceBlocks, ...bandsOf(this.b.sourceSection), ...NOTES.flatMap(([, all]) => Object.values(this.b[all]).flat())])) {
      const list = b.kind === "paragraph" ? b.style.list : undefined;
      const to = list && shared.get(list.listId);
      if (to !== undefined && to !== list!.listId) (b as Paragraph).style = { ...(b as Paragraph).style, list: { ...list!, listId: to } };
    }
  }

  /** So is a list of sources that another program made: a field of its own for what came or
   *  changed would begin in the middle of the one that is there. */
  private shareSourceLists(after: Document): void {
    const code = (def: FieldDef): string | undefined => (isAddinField(def) ? /^[^{<]*/.exec(def.instruction)![0].trim() : undefined);
    const mine = Object.values(this.before.fields ?? {});
    const shared = new Map<string, string>();
    const taken = new Set<string>();
    for (const [id, def] of Object.entries(after.fields ?? {})) {
      const now = this.b.idMap.fields[id] ?? id;
      const same = mine.filter((d) => !taken.has(d.id) && (d.kind === "custom" || def.kind === "custom") && code(def) !== undefined && code(d) === code(def));
      const was = same.find((d) => d.instruction === def.instruction) ?? same[0];
      if (!was) continue;
      taken.add(was.id);
      shared.set(now, was.id);
      if (now !== was.id) delete this.b.fields[now];
      this.b.fields[was.id] = { ...def, id: was.id, kind: "custom" };
    }
    this.sourceLists.push(...shared.values());
    if (shared.size === 0) return;
    const to = (id: string | undefined): string | undefined => (id === undefined ? undefined : shared.get(id));
    for (const b of everyBlock(this.b.sourceBlocks)) {
      const own = to(b.fieldId);
      if (own) b.fieldId = own;
      if (b.kind === "paragraph" && b.runs.some((r) => to(r.style.fieldId))) b.runs = b.runs.map((r) => ({ ...r, style: { ...r.style, fieldId: to(r.style.fieldId) ?? r.style.fieldId } }));
    }
  }

  private readonly sourceLists: string[] = [];

  /** One that is somewhere else now is two of them, or all that is between would be in it. */
  private partSourceLists(doc: Document): void {
    const side = new Map(this.marks.flatMap((m) => (m.type === "paragraph" ? [[m.blockId, m.side] as const] : [])));
    for (const id of this.sourceLists) {
      const places: Paragraph[][] = [];
      let place: Paragraph[] | undefined;
      for (const b of doc.blocks) {
        if (b.kind === "paragraph" && b.runs.some((r) => r.text && r.style.fieldId === id)) {
          if (!place) places.push((place = []));
          place.push(b);
        } else if (b.kind !== "paragraph" || (plainText(b.runs) && !side.has(b.id))) place = undefined;
      }
      const went = places.filter((ps) => ps.every((p) => side.get(p.id) === "del"));
      if (went.length === 0 || went.length === places.length) continue;
      const was = freshId();
      doc.fields![was] = { ...doc.fields![id]!, id: was };
      for (const p of went.flat()) {
        p.fieldId = was;
        p.runs = p.runs.map((r) => (r.style.fieldId === id ? { ...r, style: { ...r.style, fieldId: was } } : r));
      }
    }
  }

  private pairNotes(): void {
    for (const [kind, all, ref] of NOTES) {
      const used = (blocks: Block[]): string[] => [...new Set([...everyBlock(blocks)].flatMap((b) => (b.kind === "paragraph" ? b.runs.flatMap((r) => r.style[ref] ?? []) : [])))];
      const [as, bs] = [used(this.before.blocks), used(this.b.sourceBlocks)];
      const describe = (id: string): Alignable => {
        const text = textOfBlocks(this.b[all][id] ?? [], this.ownText);
        return { key: text, sort: "", ...bagOf(text) };
      };
      const pairs = align(as.map(describe), bs.map(describe));
      const put = (i: number, j: number): void => {
        const [was, now] = [as[i]!, bs[j]!];
        this.notes[kind].set(now, was);
        // The space after the number is in the text of a note from a file only.
        if (noteFromFile(was) === noteFromFile(now)) return;
        const [own, other] = noteFromFile(was) ? [now, was] : [was, now];
        const [first, ...rest] = this.b[all][own] ?? [];
        const space = this.b[all][other]?.[0]?.runs[0];
        if (first && space?.text.startsWith(" ") && !/^\s/.test(textOfRuns(first.runs))) this.b[all][own] = [{ ...first, runs: normalizeRuns([{ ...space, text: " " }, ...first.runs], DEFAULT_CHAR_STYLE) }, ...rest];
      };
      for (const gap of gapsOf(pairs, as.length, bs.length)) if (gap.a1 - gap.a0 === 1 && gap.b1 - gap.b0 === 1) put(gap.a0, gap.b0);
      for (const [i, j] of pairs) put(i, j);
    }
  }

  /** Headers and footers, and what the page looks like. */
  private sectionOf<S extends SectionProps | SectionPatch>(a: S, b: S, at?: string, starts: SectionBreakType[] = []): S {
    const out = { ...b };
    const where = this.where;
    for (const band of BAND_CONTAINERS) {
      if (!a[band]?.length && !b[band]?.length) continue;
      this.close();
      this.where = band.startsWith("header") ? "header" : "footer";
      out[band] = this.list(a[band] ?? [], b[band] ?? []);
    }
    this.close();
    this.where = where;
    // What a section doesn't say, it has from the document's.
    const full = at === undefined ? [a, b] : [effectiveSection(this.before.section, a), effectiveSection(this.b.sourceSection, b)].map((s, i) => ({ ...s, breakType: starts[i]! }));
    if (!sameProps(full[0]!, full[1]!, [...BAND_CONTAINERS, "carried"])) this.other("pageSetup", at ?? "");
    return out;
  }

  /** Give everything its final place. */
  private finish(doc: Document): void {
    const place = (p: { blockId: string; offset: number }): { blockId: string; offset: number } => {
      const parts = this.places.get(p.blockId);
      const part = parts?.find((x) => p.offset >= x.from && p.offset <= x.to) ?? parts?.[0];
      return part ? { blockId: part.blockId, offset: part.at + Math.min(Math.max(0, p.offset - part.from), part.to - part.from) } : p;
    };
    // One whose paragraph went is where it was.
    const isPlaced = (name: string): boolean => {
      const range = this.b.bookmarks[this.b.idMap.bookmarks[name]!];
      return !!range && this.places.has(range.start.blockId) && this.places.has(range.end.blockId);
    };
    const names = Object.fromEntries(Object.entries(this.b.idMap.bookmarks).filter(([name]) => isPlaced(name) || !this.before.bookmarks?.[name]));
    const bookmarks = Object.entries(names).flatMap(([name, now]) => {
      const range = this.b.bookmarks[now];
      return range ? [[name, { ...range, start: place(range.start), end: place(range.end) }] as const] : [];
    });
    const still = Object.entries(this.before.bookmarks ?? {}).filter(([name]) => !(name in names));
    if (bookmarks.length + still.length > 0) doc.bookmarks = Object.fromEntries([...still, ...bookmarks]);
    // What a caption or a cross-reference says stays as it is in its own version: worked out
    // here, it would have what came and what went in it. In a header it is that of each page.
    const bands = [...bandsOf(doc.section), ...doc.blocks.flatMap((b) => (b.kind === "paragraph" && b.style.sectionBreak ? bandsOf(b.style.sectionBreak.props) : []))];
    const inBands = new Set([...everyBlock(bands)].flatMap((b) => (b.kind === "paragraph" ? b.runs.map((r) => r.style.fieldId) : [])));
    for (const [id, def] of Object.entries(doc.fields ?? {})) {
      const { spec, ...rest } = def;
      if (spec?.type === "SEQ" || (spec?.type === "STYLEREF" && !spec.number && !inBands.has(id)) || (spec?.type === "REF" && !spec.show)) doc.fields![id] = rest;
    }
    const used = { footnote: new Set<string>(), endnote: new Set<string>() };
    for (const b of everyBlock([...doc.blocks, ...bandsOf(doc.section)])) {
      if (b.kind !== "paragraph") continue;
      const toc = b.style.tocEntry;
      if (toc) b.style = { ...b.style, tocEntry: { ...toc, targetId: place({ blockId: toc.targetId, offset: 0 }).blockId } };
      for (const { style } of b.runs) for (const [kind, , ref] of NOTES) if (style[ref]) used[kind].add(style[ref]);
    }
    for (const [kind, all] of NOTES) if (doc[all]) doc[all] = Object.fromEntries(Object.entries(doc[all]).filter(([id]) => used[kind].has(id)));
    const first = doc.blocks[0]?.id ?? "";
    for (const c of this.changes) {
      c.at.blockId ||= first;
      [c.before, c.after] = [shorten(c.before), shorten(c.after)];
    }
  }

  // ---- changes ------------------------------------------------------------------------------

  private close(): void {
    this.edit = this.restyled = undefined;
  }
  private add(kind: CompareChange["kind"]): CompareChange {
    const change: CompareChange = { kind, where: this.where, before: "", after: "", at: { blockId: "", offset: 0 } };
    this.changes.push(change);
    return change;
  }
  private other(what: NonNullable<CompareChange["what"]>, blockId: string): void {
    this.close();
    const change = this.add("other");
    change.what = what;
    change.at.blockId = blockId;
  }
  /** What comes or goes here, with what came or went right before it. */
  private editing(side: CompareSide, text: string): CompareChange {
    this.restyled = undefined;
    const change = (this.edit ??= this.add(side === "ins" ? "insert" : "delete"));
    if (change.kind !== (side === "ins" ? "insert" : "delete")) change.kind = "replace";
    const key = side === "ins" ? "after" : "before";
    if (change[key].length < EXCERPT * 2) change[key] += text;
    return change;
  }
  private mark(change: CompareChange, mark: DistributiveOmit<CompareMark, "change">): void {
    const index = this.changes.lastIndexOf(change);
    this.marks.push({ ...mark, change: index } as CompareMark);
    if (change.at.blockId) return;
    const blockId = "blockId" in mark ? mark.blockId : mark.tableId;
    change.at = { blockId, offset: "start" in mark ? mark.start : 0 };
  }

  // ---- blocks -------------------------------------------------------------------------------

  /** A table of contents is made from the rest of the document, and has the second one's. */
  private body(a: Block[], b: Block[]): Block[] {
    const isToc = (x: Block): boolean => x.kind === "paragraph" && !!x.style.tocEntry;
    if (!a.some(isToc) && !b.some(isToc)) return this.list(a, b, true);
    const rest = b.filter((x) => !isToc(x));
    const contents = new Map<Block | undefined, Block[]>();
    let waiting: Block[] = [];
    for (const x of [...b, undefined]) {
      if (x && isToc(x)) waiting.push(x);
      else if (waiting.length > 0) (contents.set(x, waiting), (waiting = []));
    }
    if (a.some(isToc) !== b.some(isToc)) this.other("contents", b.find(isToc)?.id ?? "");
    const out = this.list(a.filter((x) => !isToc(x)), rest, true, (next, into) => contents.get(next)?.forEach((x) => into.push(x)));
    return [...out, ...(contents.get(undefined) ?? [])];
  }

  private list(as: Block[], bs: Block[], whole = false, ahead?: (b: Block, into: Block[]) => void): Block[] {
    const [da, db] = [as, bs].map((l) => l.map((x) => describeBlock(x, this.imageKey, this.ownText))) as [Alignable[], Alignable[]];
    const pairs = align(da, db);
    const steps = this.steps(as, bs, da, db, pairs, whole);
    const out: Block[] = [];
    for (const { a, b, moved } of steps) {
      for (const x of b) ahead?.(x, out);
      if (moved) this.moved(moved, a, b, out);
      else if (a.length === 0) for (const x of b) out.push(this.whole(x, "ins"));
      else if (b.length === 0) for (const x of a) out.push(this.whole(x, "del"));
      else if (a[0]!.kind === "paragraph") out.push(...this.paragraphs(a as Paragraph[], b as Paragraph[]));
      else out.push(...this.versions(a[0]!, b[0]!));
    }
    return out;
  }

  /** What to do one after the other: what became what, what went and what came. */
  private steps(as: Block[], bs: Block[], da: Alignable[], db: Alignable[], pairs: Pair[], whole: boolean): Step[] {
    const steps: Step[] = [];
    const gone = new Map<string, { i: number; move?: CompareChange }[]>();
    const gaps = gapsOf(pairs, as.length, bs.length);
    const isText = (list: Block[], i: number): boolean => list[i]?.kind === "paragraph";
    // Paragraphs that were divided or joined: the neighbour has the words that are missing.
    const groups = pairs.map(([i, j]): Group => ({ a0: i, a1: i + 1, b0: j, b1: j + 1 }));
    gaps.forEach((gap, k) => {
      const [left, right] = [groups[k - 1], groups[k]];
      if (left && isText(as, left.a0)) {
        while (gap.a0 < gap.a1 && isText(as, gap.a0) && this.belongs(da, db, left, "a", gap.a0)) left.a1 = ++gap.a0;
        while (gap.b0 < gap.b1 && isText(bs, gap.b0) && this.belongs(da, db, left, "b", gap.b0)) left.b1 = ++gap.b0;
      }
      if (right && isText(as, right.a0)) {
        while (gap.a0 < gap.a1 && isText(as, gap.a1 - 1) && this.belongs(da, db, right, "a", gap.a1 - 1)) right.a0 = --gap.a1;
        while (gap.b0 < gap.b1 && isText(bs, gap.b1 - 1) && this.belongs(da, db, right, "b", gap.b1 - 1)) right.b0 = --gap.b1;
      }
    });
    // What went in one place and came in another.
    const moves = new Map<Block, Move>();
    if (whole) {
      for (const g of gaps) for (let i = g.a0; i < g.a1; i++) {
        if (da[i]!.size < MOVED_WORDS) continue;
        const same = gone.get(da[i]!.key);
        if (same) same.push({ i });
        else gone.set(da[i]!.key, [{ i }]);
      }
      let last: { i: number; j: number; move: Move } | undefined;
      for (const g of gaps) {
        for (let j = g.b0; j < g.b1; j++) {
          const from = gone.get(db[j]!.key)?.shift();
          if (!from) continue;
          const move: Move = last && last.i === from.i - 1 && last.j === j - 1 ? last.move : {};
          moves.set(as[from.i]!, move).set(bs[j]!, move);
          last = { i: from.i, j, move };
        }
      }
    }
    gaps.forEach((gap, k) => {
      const [goes, comes] = [as.slice(gap.a0, gap.a1), bs.slice(gap.b0, gap.b1)];
      const [ownA, ownB] = [goes.filter((x) => !moves.has(x)), comes.filter((x) => !moves.has(x))];
      // One for one: a new version of it, however different. In a table cell or a header that
      // goes for as many as there are.
      const versions = ownA.length === ownB.length && (ownA.length === 1 || !whole) && ownA.every((x, i) => x.kind === ownB[i]!.kind && (x.kind === "paragraph" || x.kind === "table"));
      for (const x of goes) {
        const move = moves.get(x);
        if (move) steps.push({ a: [x], b: [], moved: move });
        else if (!versions) steps.push({ a: [x], b: [] });
      }
      for (const x of comes) {
        const move = moves.get(x);
        if (move) steps.push({ a: [], b: [x], moved: move });
        else steps.push({ a: versions ? [ownA[ownB.indexOf(x)]!] : [], b: [x] });
      }
      const g = groups[k];
      if (g) steps.push({ a: as.slice(g.a0, g.a1), b: bs.slice(g.b0, g.b1) });
    });
    return steps;
  }

  /** Whether most of what a paragraph says is missing in what the paragraphs next to it became.
   *  If so, it is one of them from then on. */
  private belongs(da: Alignable[], db: Alignable[], g: Group, side: "a" | "b", next: number): boolean {
    const extra = (side === "a" ? da : db)[next]!;
    if (extra.size < 2) return false;
    const words = (g.words ??= { a: new Map(da[g.a0]!.words), b: new Map(db[g.b0]!.words) });
    const [mine, theirs] = side === "a" ? [words.a, words.b] : [words.b, words.a];
    let more = 0;
    for (const [w, n] of extra.words) more += Math.min(n, Math.max(0, (theirs.get(w) ?? 0) - (mine.get(w) ?? 0)));
    if (more < extra.size * 0.7) return false;
    for (const [w, n] of extra.words) mine.set(w, (mine.get(w) ?? 0) + n);
    return true;
  }

  private moved(move: Move, a: Block[], b: Block[], out: Block[]): void {
    const side = b.length > 0 ? "ins" : "del";
    this.restyled = undefined;
    this.edit = move.change ??= this.add("move");
    for (const x of [...a, ...b]) {
      const count = this.marks.length;
      const merged = this.whole(x, side);
      out.push(merged);
      const first = this.marks[count];
      if (!first) continue;
      const at = { blockId: firstParagraph(merged)?.id ?? merged.id, offset: 0 };
      if (side === "del") move.change.from ??= at;
      else if (!move.arrived) (move.change.at = at), (move.arrived = true);
    }
    move.change.kind = "move";
    this.edit = undefined;
  }

  /** A block that is only in one of them. */
  private whole(x: Block, side: CompareSide): Block {
    if (x.kind === "paragraph") {
      const text = plainText(x.runs);
      const out: Paragraph = { ...x, runs: this.numbered(x.runs) };
      if (side === "del" && !this.sourceLists.includes(out.fieldId ?? "")) delete out.fieldId; // or the field would be there twice
      else this.placed(x.id, 0, text.length, x.id, 0);
      const change = this.editing(side, `${text}\n`);
      const length = plainText(out.runs).length;
      if (length > 0) this.mark(change, { type: "text", side, blockId: x.id, start: 0, end: length });
      this.mark(change, { type: "paragraph", side, blockId: x.id });
      return out;
    }
    const out: Block = x.kind === "shape" && x.text ? { ...x, text: { ...x.text, blocks: x.text.blocks.map((p) => ({ ...p, id: freshId() })) } } : { ...x };
    if (side === "del") delete out.fieldId;
    if (out.kind === "table") out.rows = out.rows.map((r) => this.wholeRow(r));
    this.mark(this.editing(side, x.kind === "table" ? `${textOfBlocks([x])}\n` : ""), { type: "block", side, blockId: x.id });
    return out;
  }
  private wholeRow(row: TableRow): TableRow {
    const inside = (blocks: Block[]): Block[] => blocks.map((b) => {
      if (b.kind === "table") return { ...b, rows: b.rows.map((r) => this.wholeRow(r)) };
      if (b.kind !== "paragraph") return b;
      this.placed(b.id, 0, plainText(b.runs).length, b.id, 0);
      return { ...b, runs: this.numbered(b.runs) };
    });
    return { ...row, cells: row.cells.map((c) => ({ ...c, blocks: inside(c.blocks) })) };
  }

  /** Two versions of something that isn't a paragraph. */
  private versions(a: Block, b: Block): Block[] {
    if (a.kind === "table" && b.kind === "table") {
      const table = this.table(a, b);
      if (table) return [table];
      return [this.whole(a, "del"), this.whole(b, "ins")];
    }
    this.close();
    const out: Block = { ...b, id: a.id };
    this.placed(b.id, 0, 0, a.id, 0);
    if (!sameProps(a, b, ["id", "revision", "src", "mediaId", "drawingId", "text", "group", "carried", "fieldId", "sdtPath", "equation", "data"])) this.other("objectFormat", a.id);
    this.close();
    return [out];
  }

  private table(a: TableBlock, b: TableBlock): TableBlock | undefined {
    const spans = (t: TableBlock): boolean => t.rows.some((r) => r.cells.some((c) => (c.rowSpan ?? 1) > 1));
    const alike = a.rows.length === b.rows.length && a.rows.every((r, i) => columnsOf(r) === columnsOf(b.rows[i]!));
    if (!alike && (gridColumnCount(a) !== gridColumnCount(b) || spans(a) || spans(b))) return undefined;
    this.close();
    const rows: TableRow[] = [];
    const tableId = a.id;
    const only = (row: TableRow, side: CompareSide): void => {
      this.mark(this.editing(side, `${textOfRow(row)}\n`), { type: "row", side, tableId, row: rows.length });
      rows.push(this.wholeRow(row));
    };
    let restyled = !sameProps(a, b, ["id", "revision", "rows", "carried", "fieldId", "sdtPath", "colFractions", "styleId", "condOverrides"]);
    const both = (x: TableRow, y: TableRow): void => {
      if (columnsOf(x) !== columnsOf(y)) return only(x, "del"), only(y, "ins");
      restyled ||= !sameProps(x.props ?? {}, y.props ?? {}, ["carried"]);
      rows.push({
        ...y,
        cells: y.cells.map((c, i) => {
          restyled ||= !sameProps(x.cells[i]!, c, ["id", "blocks", "preferredWidth", "carried", "margin"]);
          this.close();
          const blocks = this.list(x.cells[i]!.blocks, c.blocks);
          this.close();
          return { ...c, blocks };
        }),
      });
    };
    // Merged cells hold rows together, so those can only be compared one by one.
    if (alike && spans(a)) a.rows.forEach((r, i) => both(r, b.rows[i]!));
    else {
      const [da, db] = [a, b].map((t) => t.rows.map((r) => describeRow(r, this.imageKey, this.ownText))) as [Alignable[], Alignable[]];
      const pairs = align(da, db);
      gapsOf(pairs, a.rows.length, b.rows.length).forEach((g, k) => {
        const [goes, comes] = [a.rows.slice(g.a0, g.a1), b.rows.slice(g.b0, g.b1)];
        if (goes.length === comes.length) goes.forEach((r, i) => both(r, comes[i]!));
        else {
          for (const r of goes) only(r, "del");
          for (const r of comes) only(r, "ins");
        }
        if (pairs[k]) both(a.rows[pairs[k][0]]!, b.rows[pairs[k][1]]!);
      });
    }
    if (restyled) this.other("tableFormat", rows[0]?.cells[0] ? (firstParagraph({ ...b, rows })?.id ?? tableId) : tableId);
    this.close();
    return { ...b, id: tableId, rows };
  }

  // ---- paragraphs ---------------------------------------------------------------------------

  /** Versions of the same text, in as many paragraphs as it had and has. */
  private paragraphs(as: Paragraph[], bs: Paragraph[]): Paragraph[] {
    const tokens = (ps: Paragraph[], keys: TokenKeys): Token[] => ps.flatMap((p, i) => [
      ...tokensOf(p, i, keys),
      ...(i < ps.length - 1 ? [{ text: "\n", key: "\n", start: 0, end: 0, para: i, mark: true }] : []),
    ]);
    this.edit = undefined;
    const [ofA, ofB] = [as.map((p) => slicer(p.runs)), bs.map((p) => slicer(p.runs))];
    const out: Paragraph[] = [];
    const changedNotes: [NoteKind, string][] = [];
    let line = new Line(as[0]!.id);
    const finish = (a: Paragraph | undefined, b: Paragraph | undefined): void => {
      const p = this.endOf(line, a, b);
      out.push(p);
      line = new Line("");
    };
    const change = (side: CompareSide, ts: Token[]): void => {
      const [ps, slices, own] = side === "del" ? [as, ofA, "a"] as const : [bs, ofB, "b"] as const;
      for (const [i, t] of ts.entries()) {
        if (t.key === "") continue; // went with the one before
        const p = ps[t.para]!;
        const c = this.editing(side, t.text);
        if (t.mark) {
          line.put({ type: "paragraph", side }, c);
          finish(own === "a" ? p : undefined, own === "b" ? p : undefined);
          continue;
        }
        // All of it up to the next end of a paragraph at once.
        let end = t.end;
        for (let k = i + 1; k < ts.length && !ts[k]!.mark; k++) (end = ts[k]!.end), this.editing(side, ts[k]!.text), (ts[k] = { ...ts[k]!, text: "", key: "" });
        const from = line.length;
        line.add(this.numbered(slices[t.para]!(t.start, end)));
        line.put({ type: "text", side, start: from, end: line.length }, c);
        if (side === "ins") line.places.push({ id: p.id, from: t.start, to: end, at: from });
      }
    };
    for (const hunk of compareTokens(tokens(as, this.keys.a), tokens(bs, this.keys.b))) {
      if (!hunk.same) {
        change("del", hunk.a.slice());
        change("ins", hunk.b.slice());
        continue;
      }
      hunk.b.forEach((t, k) => {
        const from = hunk.a[k]!;
        this.edit = undefined;
        if (t.mark) return finish(as[from.para], bs[t.para]);
        line.places.push({ id: bs[t.para]!.id, from: t.start, to: t.end, at: line.length });
        const now = this.numbered(ofB[t.para]!(t.start, t.end));
        const old = ofA[from.para]!(from.start, from.end);
        // Fields say what they say now; what they look like is compared by their first letter.
        const was = t.text === from.text ? old : [{ text: t.text, style: old[0]!.style }];
        this.restyle(line, was, now);
        for (const { style } of now) for (const [kind, , ref] of NOTES) if (style[ref]) changedNotes.push([kind, style[ref]]);
      });
    }
    this.edit = undefined;
    finish(as.at(-1), bs.at(-1));
    for (const [kind, id] of changedNotes) this.note(kind, id);
    return out;
  }

  private note(kind: NoteKind, id: string): void {
    const all = kind === "footnote" ? this.b.footnotes : this.b.endnotes;
    const was = all[this.notes[kind].get(id) ?? ""];
    if (!was || !all[id]) return;
    const where = this.where;
    this.close();
    this.where = kind;
    all[id] = this.list(was, all[id]) as Paragraph[];
    this.close();
    this.where = where;
  }

  /** Text that is in both, looking as it does now. */
  private restyle(line: Line, was: Run[], now: Run[]): void {
    let [i, used] = [0, 0];
    for (const run of now) {
      for (let at = 0; at < run.text.length; ) {
        const old = was[i] ?? was.at(-1)!;
        const take = i < was.length ? Math.min(old.text.length - used, run.text.length - at) : run.text.length - at;
        // A check box comes with a font of its own.
        const diff = /^[☐☑☒]$/.test(run.text) ? undefined : styleChange(old.style, run.style);
        const from = line.length;
        line.add([{ text: run.text.slice(at, at + take), style: run.style }]);
        if (diff) line.format(from, line.length, diff.inverse, diff.patch);
        at += take;
        used += take;
        if (used >= old.text.length) (i++, (used = 0));
      }
    }
  }

  private endOf(line: Line, a: Paragraph | undefined, b: Paragraph | undefined): Paragraph {
    const base = (b ?? a)!;
    const id = (a ?? b)!.id;
    const p: Paragraph = { ...base, id, runs: normalizeRuns(line.runs, base.runs[0]?.style ?? base.runs.at(-1)!.style) };
    if (!b) delete p.fieldId;
    for (const x of line.places) this.placed(x.id, x.from, x.to, id, x.at);
    if (b && line.places.length === 0) this.placed(b.id, 0, 0, id, 0);

    const style = a && b ? styleChange(a.style, b.style) : undefined;
    const looks = line.formats;
    for (const { mark, change } of line.marks) this.mark(change, { ...mark, blockId: id } as DistributiveOmit<CompareMark, "change">);
    if (style || looks.length > 0) {
      // A paragraph that looks different is one change, and so are several that all changed alike.
      const together = style !== undefined || line.marks.length === 0;
      const hows = [...new Set(looks.map((l) => JSON.stringify([l.before, l.after])))];
      const all = JSON.stringify([style ?? null, hows]);
      const shared = together && (style || hows.length === 1) ? this.restyling(all) : undefined;
      if (shared && style) shared.paragraph ??= { before: style.inverse, after: style.patch };
      for (const l of looks) {
        const change = shared ?? this.restyling(JSON.stringify([l.before, l.after]));
        change.text ??= { before: l.before, after: l.after };
        const text = plainText(sliceRuns(p.runs, l.start, l.end));
        if (change.after.length < EXCERPT * 2) change.after += text;
        this.mark(change, { type: "textFormat", blockId: id, start: l.start, end: l.end, before: l.before });
        if (!shared) this.restyled = undefined;
      }
      if (shared && style) {
        if (looks.length === 0 && shared.after.length < EXCERPT * 2) shared.after += plainText(p.runs);
        this.mark(shared, { type: "paragraphFormat", blockId: id, before: style.inverse });
      }
      if (shared) shared.after += "\n";
    } else if (plainText(p.runs)) this.restyled = undefined;

    const [was, is] = [a?.style.sectionBreak, b?.style.sectionBreak];
    if (was && is) p.style = { ...p.style, sectionBreak: { type: is.type, props: this.sectionOf(was.props, is.props, id, [was.type, is.type]) } };
    else if (a && b && (was || is)) this.other("pageSetup", id);
    return p;
  }
  private restyling(how: string): CompareChange {
    if (this.restyled?.how !== how) this.restyled = { how, change: this.add("format") };
    return this.restyled.change;
  }

  // ---- text ---------------------------------------------------------------------------------

  /** Notes have the numbers they get in the document with everything. */
  private numbered(runs: Run[]): Run[] {
    if (!runs.some((r) => r.style.footnoteRef ?? r.style.endnoteRef)) return runs;
    return runs.map((r) => {
      const kind = r.style.footnoteRef ? "footnote" : r.style.endnoteRef ? "endnote" : undefined;
      return kind && /^\d+$/.test(r.text) ? { ...r, text: String(++this.noteCount[kind]) } : r;
    });
  }
  private placed(id: string, from: number, to: number, blockId: string, at: number): void {
    const parts = this.places.get(id);
    const last = parts?.at(-1);
    if (last && last.blockId === blockId && last.to === from && last.at + last.to - last.from === at) last.to = to;
    else if (parts) parts.push({ from, to, blockId, at });
    else this.places.set(id, [{ from, to, blockId, at }]);
  }
}

type DistributiveOmit<T, K extends PropertyKey> = T extends unknown ? Omit<T, K> : never;
interface Group {
  a0: number;
  a1: number;
  b0: number;
  b1: number;
  /** What its paragraphs say, once somebody asked. */
  words?: { a: Map<string, number>; b: Map<string, number> };
}
interface Move { change?: CompareChange; arrived?: boolean }
interface Step { a: Block[]; b: Block[]; moved?: Move }

/** A paragraph being put together. */
class Line {
  readonly runs: Run[] = [];
  length = 0;
  readonly marks: { mark: object; change: CompareChange }[] = [];
  readonly formats: { start: number; end: number; before: Partial<CharStyle>; after: Partial<CharStyle> }[] = [];
  readonly places: { id: string; from: number; to: number; at: number }[] = [];
  constructor(readonly id: string) {}

  add(runs: Run[]): void {
    for (const r of runs) (this.runs.push(r), (this.length += r.text.length));
  }
  put(mark: object, change: CompareChange): void {
    this.marks.push({ mark, change });
  }
  format(start: number, end: number, before: Partial<CharStyle>, after: Partial<CharStyle>): void {
    const last = this.formats.at(-1);
    const how = JSON.stringify([before, after]);
    if (last && last.end === start && JSON.stringify([last.before, last.after]) === how) last.end = end;
    else this.formats.push({ start, end, before, after });
  }
}

/** `sliceRuns` for places that are asked for in order: goes through the runs once for all. */
function slicer(runs: Run[]): (start: number, end: number) => Run[] {
  let [first, at] = [0, 0]; // the run to begin with, and where it is
  return (start, end) => {
    while (first < runs.length - 1 && at + runs[first]!.text.length <= start) at += runs[first++]!.text.length;
    let last = first;
    for (let to = at + runs[first]!.text.length; to < end && last < runs.length - 1; ) to += runs[++last]!.text.length;
    return sliceRuns(runs.slice(first, last + 1), start - at, end - at);
  };
}

/** What is between the pairs, before the first and after the last: one more than there are pairs. */
function gapsOf(pairs: readonly Pair[], n: number, m: number): Group[] {
  const gaps: Group[] = [];
  let [i, j] = [0, 0];
  for (const [ai, bi] of [...pairs, [n, m] as Pair]) {
    gaps.push({ a0: i, a1: ai, b0: j, b1: bi });
    [i, j] = [ai + 1, bi + 1];
  }
  return gaps;
}

const bandsOf = (s: SectionProps | SectionPatch): Block[] => BAND_CONTAINERS.flatMap((k) => s[k] ?? []);

export function* everyBlock(blocks: readonly Block[]): Generator<Block> {
  for (const b of blocks) {
    yield b;
    if (b.kind === "table") for (const r of b.rows) for (const c of r.cells) yield* everyBlock(c.blocks);
    else if (b.kind === "paragraph" && b.style.sectionBreak) yield* everyBlock(bandsOf(b.style.sectionBreak.props));
  }
}

const firstParagraph = (b: Block): Paragraph | undefined => {
  for (const x of everyBlock([b])) if (x.kind === "paragraph") return x;
  return undefined;
};

const shorten = (text: string): string => {
  let length = text.length;
  while (text[length - 1] === "\n") length--;
  const t = text.slice(0, length);
  return t.length > EXCERPT ? `${t.slice(0, EXCERPT).trimEnd()}…` : t;
};

/** The bytes of an object's parts. What they are called and its own XML say nothing: Word numbers them anew. */
const heldBy = (parts: Record<string, CarriedPart> = {}): unknown[] => Object.values(parts).map((p) => [p.text ?? p.base64, heldBy(p.parts)]);

/** The pictures in it that have no content address, for {@link CompareOptions.imageKeys}. */
export function* unnamedImages(doc: Document): Generator<{ src: string }> {
  if (doc.watermark?.kind === "picture" && !doc.watermark.mediaId) yield doc.watermark;
  for (const b of everyBlock([...doc.blocks, ...bandsOf(doc.section)])) if (b.kind === "image" && !b.mediaId && !b.externalSrc) yield b;
}
