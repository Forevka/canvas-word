// What somebody wrote meanwhile in a paragraph that the file doesn't have any more. Whoever deleted
// it in Word never saw that, so the paragraph stays.

import { definitionsFor } from "../definitions";
import { BAND_CONTAINERS, type Block, type Document, type Paragraph } from "../model/document";
import { insertedBy, type Op } from "../model/ops";
import { allBlocks, blocksIn } from "./pair";

/** `items` with what is lost: at the index that each had in `before`. It goes behind the nearest one before
 *  it that is still there, or before the nearest one after it if that is closer. If there is none, to the end. */
export function withLost<T>(items: readonly T[], before: readonly unknown[], lost: ReadonlyMap<number, readonly T[]>, keyOf: (x: unknown) => string | undefined): T[] {
  if (lost.size === 0) return [...items];
  const at = new Map(items.map((x, i) => [keyOf(x), i]));
  const nearest = (step: 1 | -1): number[] => {
    const found: number[] = [];
    let last = step * Infinity * -1;
    for (let i = step > 0 ? 0 : before.length - 1; i in before; i += step) {
      if (!lost.has(i) && at.has(keyOf(before[i]))) last = i;
      found[i] = last;
    }
    return found;
  };
  const [above, below] = [nearest(1), nearest(-1)];
  /** What goes before the item at this index. */
  const put = new Map<number, T[]>();
  const all = [...lost.keys()].sort((a, b) => a - b);
  for (let from = 0, to = 0; from < all.length; from = to) {
    while (to < all.length && all[to] === all[from]! + to - from) to++; // those side by side stay so
    const [first, last] = [all[from]!, all[to - 1]!];
    const [a, b] = [above[first]!, below[last]!];
    const place = first - a <= b - last ? (at.get(keyOf(before[a])) ?? items.length) + 1 : at.get(keyOf(before[b]))!;
    const there = put.get(Math.min(place, items.length)) ?? [];
    for (const i of all.slice(from, to)) there.push(...lost.get(i)!);
    put.set(Math.min(place, items.length), there);
  }
  return [...items.flatMap((x, i) => [...(put.get(i) ?? []), x]), ...(put.get(items.length) ?? [])];
}

/** Blocks one after the other: in the body, a header, a cell, a text box or a note. */
interface List {
  key: string;
  blocks: readonly Block[];
  /** The block that all of it is in, or for a note the paragraph that points to it. */
  owner?: Block;
}
const isNote = (key: string): boolean => /^(foot|end)notes /.test(key);
const cellKey = (id: string): string => `cell ${id}`;
const bandKey = (band: string, of?: Paragraph): string => `${of ? `${of.id} ` : ""}${band}`;

function* listsIn(doc: Document): Generator<List> {
  function* within(blocks: readonly Block[], outer?: Block): Generator<List> {
    for (const b of blocks) {
      const owner = outer ?? b;
      if (b.kind === "table") {
        for (const r of b.rows) for (const c of r.cells) {
          yield { key: cellKey(c.id), blocks: c.blocks, owner };
          yield* within(c.blocks);
        }
      } else if (b.kind === "shape") {
        if (b.text) yield { key: `shape ${b.id}`, blocks: b.text.blocks, owner };
        yield* within(b.group?.children.map((c) => c.shape) ?? [], owner);
      } else if (b.kind === "paragraph" && b.style.sectionBreak) {
        for (const band of BAND_CONTAINERS) {
          const inBand = b.style.sectionBreak.props[band];
          if (!inBand) continue;
          yield { key: bandKey(band, b), blocks: inBand, owner };
          yield* within(inBand);
        }
      }
    }
  }
  yield { key: "body", blocks: doc.blocks };
  yield* within(doc.blocks);
  for (const band of BAND_CONTAINERS) {
    yield { key: bandKey(band), blocks: doc.section[band] ?? [] };
    yield* within(doc.section[band] ?? []);
  }
  const notes = new Map<string, Block>();
  // Not those in notes: a note can point to itself.
  for (const b of blocksIn({ ...doc, footnotes: {}, endnotes: {} })) {
    if (b.kind === "paragraph") for (const { style: s } of b.runs) for (const id of [s.footnoteRef && `footnotes ${s.footnoteRef}`, s.endnoteRef && `endnotes ${s.endnoteRef}`]) if (id) notes.set(id, b);
  }
  for (const kind of ["footnotes", "endnotes"] as const) {
    for (const [id, blocks] of Object.entries(doc[kind] ?? {})) {
      const owner = notes.get(`${kind} ${id}`);
      yield { key: `${kind} ${id}`, blocks, ...(owner ? { owner } : {}) };
      yield* within(blocks);
    }
  }
}

const homesIn = (lists: Iterable<List>): Map<string, { list: List; index: number }> => new Map([...lists].flatMap((list) => list.blocks.map((b, index) => [b.id, { list, index }] as const)));

/** A line of a note as text: what points to a note in it would bring that back too, maybe the one it is from. */
function outOfNote(b: Block): Block {
  if (b.kind !== "paragraph") return b;
  return { ...b, runs: b.runs.map((r) => {
    const { footnoteRef: _foot, endnoteRef: _end, ...style } = r.style;
    return { ...r, style };
  }) };
}

/** The document with other blocks in the lists of `put`, and those of `behind` after the block with that id. */
function rebuilt(doc: Document, put: ReadonlyMap<string, readonly Block[]>, behind: ReadonlyMap<string, readonly Block[]>): Document {
  const list = <B extends Block>(key: string, blocks: readonly B[]): B[] => (put.get(key) ?? blocks).flatMap((b) => [inside(b), ...(behind.get(b.id) ?? [])]) as B[];
  const inside = (b: Block): Block => {
    if (b.kind === "table") return { ...b, rows: b.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: list(cellKey(c.id), c.blocks) })) })) };
    if (b.kind === "shape") {
      return {
        ...b, ...(b.text ? { text: { ...b.text, blocks: list(`shape ${b.id}`, b.text.blocks) } } : {}),
        ...(b.group ? { group: { ...b.group, children: b.group.children.map((c) => ({ ...c, shape: inside(c.shape) as typeof c.shape })) } } : {}),
      };
    }
    const section = b.kind === "paragraph" ? b.style.sectionBreak : undefined;
    return section ? { ...b, style: { ...(b as Paragraph).style, sectionBreak: { ...section, props: { ...section.props, ...bands(section.props, b as Paragraph) } } } } as Paragraph : b;
  };
  const bands = (of: Partial<Record<(typeof BAND_CONTAINERS)[number], Block[]>>, breaks?: Paragraph) =>
    Object.fromEntries(BAND_CONTAINERS.flatMap((band) => (of[band] || put.has(bandKey(band, breaks)) ? [[band, list(bandKey(band, breaks), of[band] ?? [])]] : [])));
  const notes = (kind: "footnotes" | "endnotes") => (doc[kind] ? { [kind]: Object.fromEntries(Object.entries(doc[kind]).map(([id, blocks]) => [id, list(`${kind} ${id}`, blocks)])) } : {});
  return { ...doc, blocks: list("body", doc.blocks), section: { ...doc.section, ...bands(doc.section) }, ...notes("footnotes"), ...notes("endnotes") };
}

/** `doc`, made from `was`, with the paragraphs it doesn't have but which `edits` put text into or divided, as
 *  they were before that. If all that one was in is gone, that comes back with it. `kept`: the ids of what came back. */
export function withTyped(was: Document, doc: Document, edits: readonly Op[]): { doc: Document; kept: ReadonlySet<string> } {
  const there = new Set([...blocksIn(doc)].map((b) => b.id));
  const typed = new Set(edits.flatMap((op) => (op.type === "splitParagraph" ? op.at : insertedBy(op)?.at)?.blockId ?? []).filter((id) => !there.has(id)));
  const kept = new Set<string>();
  if (typed.size === 0) return { doc, kept };
  const homes = homesIn(listsIn(was));
  const now = new Map([...listsIn(doc)].map((l) => [l.key, l]));
  const homesNow = homesIn(now.values());
  /** Edits don't get to what is in a table or box that is in another one (text.ts). */
  const reached = ({ key, owner }: List): boolean =>
    !owner || isNote(key) || ((key.startsWith("cell ") || key === `shape ${owner.id}`) && !homesNow.get(owner.id)?.list.owner);
  /** What comes back, by the list and the index it had there. */
  const lost = new Map<List, Map<number, Set<Block>>>();
  /** What goes behind the block with this id, in the order of `was`. */
  const beside = new Map<string, Set<Block>>();
  for (const id of typed) {
    let home = homes.get(id);
    let block = home?.list.blocks[home.index];
    while (home && block) {
      const { list, index } = home;
      if (now.has(list.key)) {
        const places = lost.get(list) ?? new Map<number, Set<Block>>();
        places.set(index, (places.get(index) ?? new Set()).add(block));
        lost.set(list, places);
      } else if (!list.owner) break;
      else if (there.has(list.owner.id)) {
        // Its row or column was deleted, the number of its note, or the text of its box.
        let by = list.owner.id;
        for (let at = homesNow.get(by); typed.has(block.id) && at && !reached(at.list); at = homesNow.get(by)) by = at.list.owner!.id;
        beside.set(by, (beside.get(by) ?? new Set()).add(block));
      } else {
        // Unless the file has some of it somewhere else.
        if (![...allBlocks([list.owner])].some((b) => there.has(b.id))) block = list.owner;
        home = homes.get(list.owner.id);
        continue;
      }
      for (const b of allBlocks([block])) kept.add(b.id);
      break;
    }
  }
  const order = new Map([...blocksIn(was)].map((b, i) => [b.id, i]));
  const behind = new Map([...beside].map(([id, all]) => [id, [...all].sort((a, b) => order.get(a.id)! - order.get(b.id)!).map((b) => (isNote(homes.get(b.id)!.list.key) ? outOfNote(b) : b))]));
  const put = new Map([...lost].map(([{ key, blocks }, places]) => [key, withLost(now.get(key)!.blocks, blocks, new Map([...places].map(([i, all]) => [i, [...all]])), (b) => (b as Block | undefined)?.id)] as const));
  const back = [...[...lost.values()].flatMap((places) => [...places.values()].flatMap((all) => [...all])), ...[...behind.values()].flat()];
  const out = rebuilt(doc, put, behind);
  for (const [kind, all] of Object.entries(definitionsFor(was, back)) as ["fields", Document["fields"]][]) out[kind] = { ...all, ...out[kind] };
  const bookmarks = Object.entries(was.bookmarks ?? {}).filter(([, r]) => kept.has(r.start.blockId) && kept.has(r.end.blockId));
  if (bookmarks.length > 0) out.bookmarks = { ...Object.fromEntries(bookmarks), ...out.bookmarks };
  return { doc: out, kept };
}
