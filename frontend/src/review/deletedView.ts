// What suggestions have deleted, where it was: paragraphs, tables and pictures, and paragraphs
// divided that were joined. It is laid out with the rest and then kept apart (`Page.struck`), so
// that it is painted and nothing else: whatever reads the document or its pages doesn't find it.

import { collectBlockIds, colorForId, deletedBlocks, revisionWith, sliceRuns, textOfRuns, toShownOffset, withDeleted, type Block, type CharStyle, type Document, type Paragraph, type ParaStyle, type ReviewLayer, type Run, type Suggestion } from "@cw/shared";
import type { Arrange } from "../layout/engine";
import type { InlineFragment, LayoutTree, LineBox, PlacedBlock, Struck } from "../layout/layoutTree";

/** Something to show after a block: one that is deleted, or the second of two joined paragraphs. */
type Item = { s: Suggestion; block: Block } | { s: Suggestion; style: ParaStyle };

interface Plan {
  /** By the block that it comes after, or "" for the start of the document. */
  after: Map<string, Item[]>;
  /** The tables with such paragraphs. */
  tables: Set<string>;
}

/** Like it was, but without what has a meaning elsewhere: a note would be on the page, and a
 *  section would begin. */
function onlyToSee(block: Block, prefix: string): Block {
  const id = prefix + block.id;
  if (block.kind === "paragraph") {
    const { sectionBreak: _s, tocEntry: _t, ...style } = block.style;
    const runs = block.runs.map((r): Run => {
      const { fieldId: _f, footnoteRef: _n, endnoteRef: _e, sdtPath: _p, ...look } = r.style;
      return { ...r, style: look as CharStyle };
    });
    return { ...block, id, style: { ...style, suppressLineNumbers: true }, runs };
  }
  if (block.kind === "table") return { ...block, id, rows: block.rows.map((row) => ({ ...row, cells: row.cells.map((c) => ({ ...c, blocks: c.blocks.map((b) => onlyToSee(b, prefix)) })) })) };
  if (block.kind === "shape" && block.text) return { ...block, id, text: { ...block.text, blocks: block.text.blocks.map((b) => onlyToSee(b, prefix) as Paragraph) } };
  return { ...block, id };
}

/** What to show after the blocks of a stretch of the document. */
type Shown = { at: string; item: Item; table?: string }[];

function shownIn(before: readonly Block[], from: ReadonlyMap<string, Suggestion>): Shown {
  const shown: Shown = [];
  const visit = (blocks: readonly Block[], table?: string): void => {
    let at = "";
    /** The paragraphs that are in the last one of the document. */
    let live = new Set<string>();
    for (const b of blocks) {
      const s = from.get(b.id);
      if (!s) {
        at = b.id;
        live = new Set([at]);
        if (b.kind === "table") for (const row of b.rows) for (const c of row.cells) visit(c.blocks, b.id);
        continue;
      }
      const { op } = s.structural!;
      const joined = op.type === "mergeParagraphs" && b.kind === "paragraph" && live.has(op.firstBlockId);
      if (joined) live.add(b.id);
      shown.push({ at, item: joined ? { s, style: b.style } : { s, block: onlyToSee(b, `~${s.id}~`) }, ...(table !== undefined ? { table } : {}) });
    }
  };
  visit(before);
  return shown;
}

/** The deletions that depend on one another, each group with the part of the document around it:
 *  what is at another place has nothing to do with them. */
function groupsOf(doc: Document, from: ReadonlyMap<string, Suggestion>): { which: Suggestion[]; blocks: Block[] }[] {
  const which = [...new Set(from.values())];
  // Written by an older editor: its place is a number.
  if (which.some(({ structural: x }) => x!.op.type === "removeBlock" && !x!.was)) return [{ which, blocks: doc.blocks }];
  const indexOf = new Map<string, number>();
  doc.blocks.forEach((b, i) => {
    indexOf.set(b.id, i);
    if (b.kind === "table") for (const row of b.rows) for (const c of row.cells) for (const x of c.blocks) indexOf.set(x.id, i);
  });
  const parent = which.map((_, i) => i);
  const root = (i: number): number => (parent[i] === i ? i : (parent[i] = root(parent[i]!)));
  const first = new Map<string, number>();
  const near = which.map((s, i): number[] => {
    const { op, inverse, was, ends = [] } = s.structural!;
    const { blockId, offset } = s.anchor.start;
    const ids = new Set([blockId, ...ends]);
    if (op.type === "mergeParagraphs") ids.add(op.firstBlockId);
    if (inverse.type === "splitParagraph") ids.add(inverse.newBlockId).add(inverse.at.blockId);
    if (inverse.type === "insertBlock") collectBlockIds([inverse.block], ids);
    const names = [...ids];
    const places = names.flatMap((id) => indexOf.get(id) ?? []);
    const at = indexOf.get(blockId);
    // Two at the same gap between blocks, from both sides.
    if (at !== undefined) names.push(`gap ${at + (op.type === "removeBlock" && was !== "after" && offset === 0 ? 0 : 1)}`);
    for (const name of names) {
      const other = first.get(name);
      if (other === undefined) first.set(name, i);
      else parent[root(i)] = root(other);
    }
    return places;
  });
  const groups = new Map<number, { which: Suggestion[]; at: Set<number> }>();
  which.forEach((s, i) => {
    const g = groups.get(root(i)) ?? { which: [], at: new Set<number>() };
    groups.set(root(i), g);
    g.which.push(s);
    for (const n of near[i]!) for (const x of [n - 1, n, n + 1]) if (doc.blocks[x]) g.at.add(x);
  });
  return [...groups.values()].map((g) => ({ which: g.which, blocks: [...g.at].sort((a, b) => a - b).map((i) => doc.blocks[i]!) }));
}

/** The rest of a paragraph after a place where it was joined, from an offset in its text as shown. */
interface Part {
  id: string;
  from: number;
  s: Struck;
}

const withRuns = (p: Paragraph, runs: Run[]): Run[] => (runs.length > 0 ? runs : [{ text: "", style: p.runs[0]!.style }]);

export interface DeletedView {
  /** For the layout, or undefined if nothing is deleted. */
  of(doc: Document, review: ReviewLayer): Arrange | undefined;
  /** Whether that isn't what was last laid out. */
  changed(doc: Document, review: ReviewLayer): boolean;
}

export function createDeletedView(): DeletedView {
  let last: Plan | undefined;
  let made: { ids: string[]; key: unknown[]; plan: Plan; groups: Map<string, { key: unknown[]; shown: Shown }> } | undefined;

  const same = (a: readonly unknown[], b: readonly unknown[]): boolean => a.length === b.length && a.every((x, i) => x === b[i]);
  const keyOf = (suggestions: readonly Suggestion[]): unknown[] => suggestions.flatMap((s): unknown[] => {
    const { op, inverse } = s.structural ?? {};
    return op?.type === "removeBlock" || op?.type === "mergeParagraphs" ? [s.id, op, inverse, s.anchor.start.blockId] : [];
  });

  /** Typing doesn't change what is shown where, so it is worked out only when blocks or
   *  suggestions come or go, and then only for what is near them. */
  const planOf = (doc: Document, review: ReviewLayer): Plan | undefined => {
    const key = keyOf(review.suggestions);
    if (key.length === 0) return (made = undefined);
    if (!made || made.ids.length !== doc.blocks.length || !same(key, made.key) || doc.blocks.some((b, i) => b.id !== made!.ids[i])) {
      const from = deletedBlocks(doc, review);
      const plan: Plan = { after: new Map(), tables: new Set() };
      const groups = new Map<string, { key: unknown[]; shown: Shown }>();
      for (const { which, blocks } of from.size > 0 ? groupsOf(doc, from) : []) {
        const own = [...keyOf(which), ...blocks.map((b) => b.id)];
        const name = which[0]!.id;
        const kept = made?.groups.get(name);
        const group = kept && same(kept.key, own) ? kept : { key: own, shown: shownIn(withDeleted({ ...doc, blocks }, review, which).blocks, from) };
        groups.set(name, group);
        for (const { at, item, table } of group.shown) {
          const items = plan.after.get(at);
          if (items) items.push(item);
          else plan.after.set(at, [item]);
          if (table !== undefined) plan.tables.add(table);
        }
      }
      made = { ids: doc.blocks.map((b) => b.id), key, plan, groups };
    }
    return made.plan.after.size > 0 ? made.plan : undefined;
  };

  return {
    changed: (doc, review) => planOf(doc, review) !== last,
    of(model, review) {
      const plan = (last = planOf(model, review));
      if (!plan) return undefined;
      const offsets = new Map(review.suggestions.map((s) => [s.id, s.anchor.start.offset]));
      const deleted = new Map<string, Struck>();
      const struckBy = (s: Suggestion): Struck => ({ id: s.id, color: colorForId(s.author.id) });
      const parts = new Map<string, Part>();

      return ({ doc, ranges, entries }) => {
        /** A paragraph as the ones that it was joined of, with what was deleted between them. */
        const divided = (p: Paragraph, items: readonly Item[]): Block[] => {
          const length = textOfRuns(p.runs).length;
          const seams: number[] = [];
          for (const x of items) if ("style" in x) seams.push(Math.min(length, Math.max(seams.at(-1) ?? 0, toShownOffset(ranges.get(p.id), offsets.get(x.s.id) ?? length))));
          if (seams.length === 0) return [p];
          const { sectionBreak, ...style } = p.style;
          const part = (i: number, own: ParaStyle): Paragraph => {
            const [from, to] = [seams[i - 1] ?? 0, seams[i] ?? length];
            const { sectionBreak: _, ...look } = own;
            return { ...p, runs: withRuns(p, sliceRuns(p.runs, from, to)), revision: revisionWith(p.revision, `${from}-${to}`), style: i === seams.length && sectionBreak ? { ...look, sectionBreak } : look };
          };
          let i = 0;
          return [part(0, style), ...items.flatMap((x): Block[] => {
            if (!("style" in x)) return [];
            i++;
            const id = `~${p.id}~${i}`;
            parts.set(id, { id: p.id, from: seams[i - 1]!, s: struckBy(x.s) });
            return [{ ...part(i, x.style), id }];
          })];
        };
        const arranged = (blocks: readonly Block[]): Block[] => {
          const out: Block[] = [];
          const add = (items: readonly Item[], own: Block[]): void => {
            out.push(...own.splice(0, 1));
            for (const x of items) {
              if ("style" in x) out.push(...own.splice(0, 1));
              else {
                deleted.set(x.block.id, struckBy(x.s));
                out.push(x.block);
              }
            }
          };
          add(blocks === doc.blocks ? (plan.after.get("") ?? []) : [], []);
          blocks.forEach((b, i) => {
            const id = entries.get(b.id) ?? b.id;
            const next = blocks[i + 1];
            const items = next && (entries.get(next.id) ?? next.id) === id ? undefined : plan.after.get(id);
            if (b.kind === "table" && plan.tables.has(b.id)) {
              const rows = b.rows.map((row) => ({ ...row, cells: row.cells.map((c) => ({ ...c, blocks: arranged(c.blocks) })) }));
              const more = rows.flatMap((r) => r.cells.flatMap((c) => c.blocks.filter((x) => x.id.startsWith("~")).map((x) => `${x.id}@${parts.get(x.id)?.from ?? ""}`)));
              b = { ...b, rows, revision: revisionWith(b.revision, more.join()) };
            }
            if (items) add(items, b.kind === "paragraph" ? divided(b, items) : [b]);
            else out.push(b);
          });
          return out;
        };
        return { doc: { ...doc, blocks: arranged(doc.blocks) }, uncounted: (id) => id.startsWith("~"), place: (tree) => place(tree, deleted, parts) };
      };
    },
  };
}

/** Kept with those that the engine keeps: where the letters are is known by the fragment. */
const later = new WeakMap<InlineFragment[], { from: number; fragments: InlineFragment[] }>();

/** A line of a part of a paragraph as one of the whole. */
function lineFrom(l: LineBox, from: number): LineBox {
  let kept = later.get(l.fragments);
  if (kept?.from !== from) {
    kept = { from, fragments: l.fragments.map((f) => ({ ...f, startOffset: f.startOffset + from, endOffset: f.endOffset + from })) };
    later.set(l.fragments, kept);
  }
  return { ...l, fragments: kept.fragments, ...(l.emptyOffset !== undefined ? { emptyOffset: l.emptyOffset + from } : {}) };
}

/** Takes what is deleted out of the pages, and gives the parts of a paragraph its name and places. */
function place(tree: LayoutTree, deleted: ReadonlyMap<string, Struck>, parts: ReadonlyMap<string, Part>): void {
  const divided = new Set([...parts.values()].map((x) => x.id));
  const last = new Map<string, { chunk: PlacedBlock; lines: number; part: string }>();
  const visit = (blocks: PlacedBlock[]): PlacedBlock[] => blocks.filter((b) => {
    if (deleted.has(b.blockId)) return false;
    const part = parts.get(b.blockId);
    if (part || divided.has(b.blockId)) {
      const name = b.blockId;
      const id = part?.id ?? name;
      const before = last.get(id);
      if (part) {
        const isNext = before?.part !== name;
        if (isNext && before) before.chunk.joined = part.s;
        b.blockId = id;
        b.lines = b.lines.map((l) => lineFrom(l, part.from));
        b.firstLineIndex = before?.lines ?? b.firstLineIndex;
      }
      last.set(id, { chunk: b, lines: b.firstLineIndex + b.lines.length, part: name });
    }
    if (b.table) for (const row of b.table.rows) for (const c of row.cells) c.blocks = visit(c.blocks);
    return true;
  });
  for (const page of tree.pages) {
    const struck = page.blocks.flatMap((b) => (deleted.has(b.blockId) ? [{ ...b, struck: deleted.get(b.blockId)! }] : []));
    page.blocks = visit(page.blocks);
    if (struck.length > 0) page.struck = struck;
  }
}
