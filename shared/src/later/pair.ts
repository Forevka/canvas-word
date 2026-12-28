// Which parts of a document that comes from a file are those of the document it takes the place
// of. The two share no ids: every file numbers its own from the beginning. What is the same, or
// a later form of it, gets the id that it has in the document, so that carets, comments and what
// others are typing stay where they belong. Everything else gets a new one.

import { align, bagOf, canWeigh, describeBlock, describeRow, textOfBlocks, type Alignable } from "../compare/align";
import { ownText } from "../compare/text";
import { BAND_CONTAINERS, type Block, type Document, type FieldDef, type Paragraph, type SectionPatch, type SectionProps, type TableCell, type TableRow } from "../model/document";
import { noteFromFile } from "../model/notes";
import { READ_UNLISTED } from "../toc";

/** What has ids of its own. Cells have theirs from where blocks have them. */
const SPACES = ["blocks", "lists", "sdts", "fields", "footnotes", "endnotes", "tocs"] as const;
type Space = (typeof SPACES)[number];

/** A paragraph with fewer words is too common to be known by them in another place. */
const MOVED_WORDS = 3;

const NOTES = [["footnotes", "footnoteRef"], ["endnotes", "endnoteRef"]] as const;

type Gap = { a: [number, number]; b: [number, number] };

/** What lies between the pairs, before the first and behind the last. */
function* gaps(pairs: readonly (readonly [number, number])[], n: number, m: number): Generator<Gap> {
  let [i, j] = [0, 0];
  for (const [ai, bi] of [...pairs, [n, m] as const]) {
    if (ai > i || bi > j) yield { a: [i, ai], b: [j, bi] };
    [i, j] = [ai + 1, bi + 1];
  }
}

/** Every block in these, those in tables, text boxes, groups and the headers of sections too. */
export function* allBlocks(blocks: readonly Block[] | undefined): Generator<Block> {
  for (const b of blocks ?? []) {
    yield b;
    if (b.kind === "table") for (const r of b.rows) for (const c of r.cells) yield* allBlocks(c.blocks);
    else if (b.kind === "shape") {
      yield* allBlocks(b.text?.blocks);
      yield* allBlocks(b.group?.children.map((c) => c.shape));
    } else if (b.kind === "paragraph" && b.style.sectionBreak) for (const band of BAND_CONTAINERS) yield* allBlocks(b.style.sectionBreak.props[band]);
  }
}
/** The same for all of a document: its text, headers and footers, and notes. */
export function* blocksIn(doc: Document): Generator<Block> {
  yield* allBlocks(doc.blocks);
  for (const band of BAND_CONTAINERS) yield* allBlocks(doc.section[band]);
  for (const [all] of NOTES) for (const paras of Object.values(doc[all] ?? {})) yield* allBlocks(paras);
}

const fieldsOf = (p: Paragraph): string[] => [...new Set(p.runs.flatMap((r) => r.style.fieldId ?? []))];
const controlsOf = (p: Paragraph): string[] => [...new Set(p.runs.flatMap((r) => [...(r.style.sdtPath ?? []), ...(r.style.equation?.object ? [r.style.equation.object.objectRef] : [])]))];

class Pairing {
  /** From the file's ids to the document's. */
  readonly ids = Object.fromEntries(SPACES.map((s) => [s, new Map<string, string>()])) as Record<Space, Map<string, string>>;
  private readonly taken = Object.fromEntries(SPACES.map((s) => [s, new Set<string>()])) as Record<Space, Set<string>>;
  /** How often a paragraph of one list was paired with one of another. */
  private readonly lists = new Map<string, { theirs: string; mine: string; count: number }>();
  private readonly unpaired = { a: [] as Paragraph[], b: [] as Paragraph[] };
  /** Paragraphs that Word itself says are the same, by both ids. */
  private readonly known = new Map<Block, string>();

  constructor(private readonly was: Document, private readonly file: Document) {
    this.byWord();
    this.list(was.blocks, file.blocks, true);
    this.bands(was.section, file.section);
    for (const [all, ref] of NOTES) this.notes(all, ref);
    this.moved();
    this.shareLists();
  }

  private pair(space: Space, theirs: string | undefined, mine: string | undefined): void {
    if (theirs === undefined || mine === undefined || this.ids[space].has(theirs) || this.taken[space].has(mine)) return;
    this.ids[space].set(theirs, mine);
    this.taken[space].add(mine);
  }

  /** Word gives a paragraph an id that stays when its text changes. */
  private byWord(): void {
    const [mine, theirs] = [this.was, this.file].map((doc) => {
      const found = new Map<string, Paragraph | null>();
      for (const b of blocksIn(doc)) if (b.kind === "paragraph" && b.paraId) found.set(b.paraId, found.has(b.paraId) ? null : b);
      return found;
    });
    for (const [paraId, b] of theirs!) {
      const a = mine!.get(paraId);
      if (!a || !b) continue;
      this.known.set(a, paraId).set(b, paraId);
      this.block(a, b);
    }
  }

  private describe(b: Block, side: "was" | "file"): Alignable {
    const known = this.known.get(b);
    if (known !== undefined) return { key: `= ${known}`, sort: `= ${known}`, words: new Map(), size: 20 };
    return describeBlock(b, (i) => i.mediaId ?? i.externalSrc ?? i.src, this.textOf(side));
  }
  private readonly textOf = (side: "was" | "file") => (runs: Parameters<typeof ownText>[0]): string => ownText(runs, (id) => this[side].fields?.[id]);

  private list(as: readonly Block[] = [], bs: readonly Block[] = [], whole = false): void {
    const [mine, theirs] = [as.map((x) => this.describe(x, "was")), bs.map((x) => this.describe(x, "file"))];
    const pairs = align(mine, theirs);
    for (const [i, j] of pairs) this.block(as[i]!, bs[j]!);
    for (const { a, b } of gaps(pairs, as.length, bs.length)) {
      const [goes, comes] = [as.slice(...a), bs.slice(...b)].map((l) => l.filter((x) => !this.known.has(x))) as [Block[], Block[]];
      // One for one: a new version of it, however different. In a table cell or a header that
      // goes for as many as there are. (As compareDocuments has it.) And where there were too many
      // to tell which are alike, as in a translation.
      const versions = goes.length === comes.length && (goes.length === 1 || !whole || !canWeigh(mine.slice(...a), theirs.slice(...b))) && goes.every((x, i) => x.kind === comes[i]!.kind);
      if (versions) goes.forEach((x, i) => this.block(x, comes[i]!));
      else {
        this.unpaired.a.push(...goes.filter((x) => x.kind === "paragraph"));
        this.unpaired.b.push(...comes.filter((x) => x.kind === "paragraph"));
      }
    }
  }

  private block(a: Block, b: Block): void {
    this.pair("blocks", b.id, a.id);
    if (a.kind !== b.kind) return;
    this.fields([a.fieldId ?? []].flat(), [b.fieldId ?? []].flat());
    this.controls(a.sdtPath ?? [], b.sdtPath ?? []);
    if (a.kind === "paragraph" && b.kind === "paragraph") {
      this.fields(fieldsOf(a), fieldsOf(b));
      this.controls(controlsOf(a), controlsOf(b));
      this.pair("tocs", b.style.tocEntry?.tocId, a.style.tocEntry?.tocId);
      this.sameList(a.style.list?.listId, b.style.list?.listId);
      if (a.style.sectionBreak && b.style.sectionBreak) this.bands(a.style.sectionBreak.props, b.style.sectionBreak.props);
    } else if (a.kind === "table" && b.kind === "table") this.rows(a.rows, b.rows);
    else if (a.kind === "shape" && b.kind === "shape") {
      this.list(a.text?.blocks, b.text?.blocks);
      const [ours, theirs] = [a.group?.children ?? [], b.group?.children ?? []];
      if (ours.length === theirs.length) ours.forEach((c, i) => this.block(c.shape, theirs[i]!.shape));
    }
  }

  private bands(a: SectionProps | SectionPatch, b: SectionProps | SectionPatch): void {
    for (const band of BAND_CONTAINERS) if (a[band] && b[band]) this.list(a[band], b[band]);
  }

  /** Of two lists of `a` and `b`, those that are alike, and one for one where as many are left. */
  private each<T>(as: readonly T[], bs: readonly T[], describe: (x: T, side: "was" | "file") => Alignable, then: (a: T, b: T) => void): void {
    const pairs = align(as.map((x) => describe(x, "was")), bs.map((x) => describe(x, "file")));
    for (const { a, b } of gaps(pairs, as.length, bs.length)) if (a[1] - a[0] === b[1] - b[0]) for (let k = 0; k < a[1] - a[0]; k++) then(as[a[0] + k]!, bs[b[0] + k]!);
    for (const [i, j] of pairs) then(as[i]!, bs[j]!);
  }

  private rows(as: readonly TableRow[], bs: readonly TableRow[]): void {
    // Also where a column came or went, and rows have more or fewer cells than before.
    this.each(as, bs, (r, side) => ({ ...describeRow(r, (i) => i.mediaId ?? i.src, this.textOf(side)), sort: "" }), (a, b) => {
      if (a.cells.length === b.cells.length) a.cells.forEach((c, i) => this.cell(c, b.cells[i]!));
      else this.each(a.cells, b.cells, (c, side) => this.said(textOfBlocks(c.blocks, this.textOf(side))), (c, d) => this.cell(c, d));
    });
  }
  private cell(a: TableCell, b: TableCell): void {
    this.pair("blocks", b.id, a.id);
    this.list(a.blocks, b.blocks);
  }
  private said(text: string): Alignable {
    return { key: text.trim(), sort: "", ...bagOf(text) };
  }

  private notes(all: "footnotes" | "endnotes", ref: "footnoteRef" | "endnoteRef"): void {
    const used = (doc: Document): string[] => [...new Set([...allBlocks(doc.blocks)].flatMap((b) => (b.kind === "paragraph" ? b.runs.flatMap((r) => r.style[ref] ?? []) : [])))];
    this.each(used(this.was), used(this.file), (id, side) => this.said(textOfBlocks(this[side][all]?.[id] ?? [], this.textOf(side))), (a, b) => {
      this.pair(all, b, a);
      this.list(this.was[all]?.[a], this.file[all]?.[b]);
    });
  }

  /** What went in one place and came in another, if there is only one like it. */
  private moved(): void {
    const [mine, theirs] = (["a", "b"] as const).map((side) => {
      const found = new Map<string, Paragraph | null>();
      for (const p of this.unpaired[side]) {
        const { key, size } = this.describe(p, side === "a" ? "was" : "file");
        if (size >= MOVED_WORDS) found.set(key, found.has(key) ? null : p);
      }
      return found;
    });
    for (const [key, b] of theirs!) {
      const a = mine!.get(key);
      if (a && b) this.block(a, b);
    }
  }

  /** Fields and content controls in the order they come in, each with the next of its kind. */
  private inOrder(space: "fields" | "sdts", as: readonly string[], bs: readonly string[], kindsOf: (id: string, doc: Document) => string[]): void {
    if (as.length === 0 || bs.length === 0) return;
    const kinds = (ids: readonly string[], doc: Document) => ids.map((id) => ({ id, kinds: kindsOf(id, doc) }));
    const [mine, theirs] = [kinds(as, this.was), kinds(bs, this.file)];
    for (const k of [0, 1]) {
      const free = new Map<string, string[]>();
      for (const a of mine) {
        if (this.taken[space].has(a.id)) continue;
        const all = free.get(a.kinds[k]!);
        if (all) all.push(a.id);
        else free.set(a.kinds[k]!, [a.id]);
      }
      for (const all of free.values()) all.reverse(); // the first one is taken from the end
      for (const b of theirs) if (!this.ids[space].has(b.id)) this.pair(space, b.id, free.get(b.kinds[k]!)?.pop());
    }
  }
  private fields(as: readonly string[], bs: readonly string[]): void {
    const code = (def: FieldDef | undefined): string[] => [`${def?.name} ${def?.instruction.trim().replace(/\s+/g, " ")}`, `${def?.name}`];
    this.inOrder("fields", as, bs, (id, doc) => code(doc.fields?.[id]));
  }
  private controls(as: readonly string[], bs: readonly string[]): void {
    this.inOrder("sdts", as, bs, (id, doc) => {
      const c = doc.sdts?.[id];
      return [JSON.stringify([c?.type, c?.tag ?? "", c?.alias ?? ""]), `${c?.type}`];
    });
  }

  private sameList(mine: string | undefined, theirs: string | undefined): void {
    if (mine === undefined || theirs === undefined) return;
    const key = JSON.stringify([mine, theirs]);
    const votes = this.lists.get(key);
    if (votes) votes.count++;
    else this.lists.set(key, { theirs, mine, count: 1 });
  }
  private shareLists(): void {
    const styles = new Map(this.was.stylesheet?.styles.map((s) => [s.id, s.para.list?.listId]));
    for (const s of this.file.stylesheet?.styles ?? []) this.sameList(styles.get(s.id), s.para.list?.listId);
    for (const { theirs, mine } of [...this.lists.values()].sort((x, y) => y.count - x.count)) this.pair("lists", theirs, mine);
    // Those that nothing uses.
    const text = ({ id: _, ...def }: { id: string }): string => JSON.stringify(def);
    const left = new Map(Object.entries(this.was.lists ?? {}).filter(([id]) => !this.taken.lists.has(id)).map(([id, def]) => [text(def), id]));
    for (const [id, def] of Object.entries(this.file.lists ?? {})) this.pair("lists", id, left.get(text(def)));
  }
}

/** Where ids are, by the name of what holds them. */
const HOLDS: Record<string, Space> = {
  blockId: "blocks", newBlockId: "blocks", firstBlockId: "blocks", tableId: "blocks", targetId: "blocks", tailAfter: "blocks", tocAnchorBlockId: "blocks",
  // of a suggestion about a paragraph or a row that went, and of a change of a table
  ends: "blocks", above: "blocks", below: "blocks", blocks: "blocks",
  sdtPath: "sdts", newSdtPath: "sdts", objectRef: "sdts", fieldId: "fields", footnoteRef: "footnotes", endnoteRef: "endnotes", listId: "lists", tocId: "tocs",
};
/** What is kept as it is, whatever it holds. */
const OPAQUE = new Set(["carried", "data", "root"]);

/** From a file's ids to a document's. */
export type Pairs = Pairing["ids"];
export const pairsOf = (was: Document, file: Document): Pairs => new Pairing(was, file).ids;

/** Gives the parts of a file the ids of a document's, or new ones. */
export class Renaming {
  private readonly ids: Pairs;

  /** `pairs`: with the document, or with several forms of it that have the same ids. The first counts most. */
  constructor(pairs: readonly Pairs[], private readonly file: Document, private readonly freshId: () => string) {
    const [first, ...others] = pairs;
    this.ids = first!;
    for (const more of others) {
      for (const space of SPACES) {
        const taken = new Set(this.ids[space].values());
        for (const [theirs, mine] of more[space]) if (!this.ids[space].has(theirs) && !taken.has(mine)) this.ids[space].set(theirs, mine);
      }
    }
  }

  private id(space: Space, id: string): string {
    if (id === "") return id;
    let to = this.ids[space].get(id);
    if (to === undefined) {
      const note = (space === "footnotes" || space === "endnotes") && /^(?:fn|en)\d+/.exec(id)?.[0]; // it says that it is from a file (noteFromFile)
      this.ids[space].set(id, (to = note ? `${note}__${this.freshId()}` : this.freshId()));
    }
    return to;
  }

  /** Any part of the file, a suggestion or an operation too. */
  of<T>(value: T): T {
    return this.walk(value, "") as T;
  }

  private walk(v: unknown, key: string): unknown {
    if (typeof v === "string") return Object.hasOwn(HOLDS, key) ? this.id(HOLDS[key]!, v) : v;
    if (Array.isArray(v)) return v.map((x) => this.walk(x, key));
    if (typeof v !== "object" || v === null) return v;
    const it = v as Record<string, unknown>;
    // Blocks and cells. Suggestions, styles and people have ids of other kinds.
    const own = Array.isArray(it.blocks) || (typeof it.revision === "number" && typeof it.kind === "string");
    const inserts = it.type === "insertBlock";
    return Object.fromEntries(Object.entries(it).map(([k, x]) => {
      if (k === "id" && own && typeof x === "string") return [k, this.id("blocks", x)];
      if (inserts && (k === "after" || k === "before") && typeof x === "string") return [k, this.id("blocks", x)];
      if ((k === "into" || k === "cells") && x && typeof x === "object" && !Array.isArray(x)) { // of a TableChange
        return [k, Object.fromEntries(Object.entries(x).map(([c, to]) => [this.id("blocks", c), typeof to === "string" ? this.id("blocks", to) : to]))];
      }
      if (k === "carried" && x && typeof x === "object" && READ_UNLISTED in x) {
        return [k, { ...x, [READ_UNLISTED]: String((x as Record<string, unknown>)[READ_UNLISTED]).split(" ").map((id) => this.id("blocks", id)).join(" ") }];
      }
      return [k, OPAQUE.has(k) ? x : this.walk(x, k)];
    }));
  }

  document(): Document {
    const { blocks, section, lists, sdts, fields, footnotes, endnotes, tocs, bookmarks, stylesheet, tocAnchorBlockId, ...rest } = this.file;
    const keyed = <T>(space: Space, all: Record<string, T> | undefined, each: (def: T, id: string, old: string) => T): Record<string, T> | undefined =>
      all && Object.fromEntries(Object.entries(all).map(([old, def]) => {
        const id = this.id(space, old);
        return [id, each(def, id, old)];
      }));
    const doc = {
      ...rest,
      blocks: this.of(blocks),
      section: this.of(section),
      stylesheet: this.of(stylesheet),
      tocAnchorBlockId: tocAnchorBlockId && this.id("blocks", tocAnchorBlockId),
      footnotes: keyed("footnotes", footnotes, (paras, id) => this.note(this.of(paras), id)),
      endnotes: keyed("endnotes", endnotes, (paras, id) => this.note(this.of(paras), id)),
      fields: keyed("fields", fields, (def, id) => ({ ...this.of(def), id })),
      lists: keyed("lists", lists, (def, id) => ({ ...def, id })),
      sdts: keyed("sdts", sdts, (def) => def),
      tocs: keyed("tocs", tocs, (def) => def),
      bookmarks: this.of(bookmarks),
    };
    return Object.fromEntries(Object.entries(doc).filter(([, v]) => v !== undefined)) as unknown as Document;
  }

  /** The space behind the number is in the text of a note only if that came from a file. */
  private note(paras: Paragraph[], id: string): Paragraph[] {
    const [first, ...rest] = paras;
    const run = first?.runs[0];
    if (noteFromFile(id) || !first || !run?.text.startsWith(" ")) return paras;
    const runs = [{ ...run, text: run.text.slice(1) }, ...first.runs.slice(1)];
    return [{ ...first, runs: runs[0]!.text === "" && runs.length > 1 ? runs.slice(1) : runs }, ...rest];
  }
}
