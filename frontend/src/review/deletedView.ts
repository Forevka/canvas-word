// What suggestions have deleted, where it was: paragraphs, tables, pictures and rows, and
// paragraphs divided that were joined. It is laid out with the rest and then kept apart (`Page.struck`), so
// that it is painted and nothing else: whatever reads the document or its pages doesn't find it.

import { collectBlockIds, colorForId, deletedBlocks, rangesOf, revisionWith, rowTakenFrom, sliceRuns, textOfRuns, toShownOffset, withDeleted, type Block, type CharStyle, type Document, type Paragraph, type ParaStyle, type ReviewLayer, type Run, type Suggestion, type TableBlock, type TableCell, type TableRow } from "@cw/shared";
import type { Arrange } from "../layout/engine";
import { rowPutBy } from "./decorate";
import type { InlineFragment, LayoutTree, LineBox, PlacedBlock, PlacedTableCell, PlacedTableRow, Struck } from "../layout/layoutTree";

/** Something to show after a block: one that is deleted, or the second of two joined paragraphs. */
type Item = { s: Suggestion; block: Block } | Joined;

interface Joined {
  s: Suggestion;
  style: ParaStyle;
  /** Where it begins, if that isn't where the suggestion is. */
  from?: number;
}

interface Plan {
  /** By the block that it comes after, or "" for the start of the document. */
  after: Map<string, Item[]>;
  /** The tables with such paragraphs. */
  tables: Set<string>;
  /** Tables with the rows that are deleted. */
  rows: Map<string, ShownRow[]>;
}

/** A row that is deleted, or one of the table, whose cells can start higher up among the deleted. */
interface ShownRow {
  s?: Suggestion;
  row: TableRow;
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

/** Text of the document in the copy that `withDeleted` makes, by the paragraph that it is in. */
const LIVE = "~live";
const liveIn = ({ runs }: Paragraph): string | undefined => (runs[0]?.style as { [LIVE]?: string } | undefined)?.[LIVE];
const marked = (b: Block): Block => {
  if (b.kind === "paragraph") return { ...b, runs: b.runs.map((r) => ({ ...r, style: { ...r.style, [LIVE]: b.id } as CharStyle })) };
  return b.kind === "table" ? { ...b, rows: b.rows.map((row) => ({ ...row, cells: row.cells.map((c) => ({ ...c, blocks: c.blocks.map(marked) })) })) } : b;
};

/** What to show in a stretch of the document. */
interface Shown {
  after: { at: string; item: Item; table?: string }[];
  rows: [string, ShownRow[]][];
  /** Typing can change it. */
  isLoose?: boolean;
}

interface Group {
  key: unknown[];
  text: unknown[];
  shown: Shown;
}

const cellsOf = (rows: readonly TableRow[]): TableCell[] => rows.flatMap((r) => r.cells);

/** The cells of the row that a suggestion has taken out, as they were. */
function takenBy({ structural }: Suggestion): readonly TableCell[] {
  const { op, inverse } = structural!;
  if (inverse.type === "insertTableRow") return inverse.row.cells;
  return (op.type === "setTableStructure" && inverse.type === "setTableStructure" && op.change?.row && inverse.rows[op.change.row.index]?.cells) || [];
}

/** The rows of a table with those that are deleted, or none if one can't tell them apart. */
function rowsWith(before: TableBlock, now: TableBlock, which: readonly Suggestion[]): ShownRow[] {
  const here = new Set(cellsOf(now.rows).map((c) => c.id));
  const were = new Set(cellsOf(before.rows).map((c) => c.id));
  if (here.has(undefined as never) || here.size !== cellsOf(now.rows).length || [...here].some((id) => !were.has(id))) return [];
  const took = which.map((s) => ({ s, ids: new Set(takenBy(s).map((c) => c.id)) }));
  // A cell over several rows can go later than the row that it begins in.
  const by = (gone: readonly string[]): Suggestion => {
    const count = (ids: ReadonlySet<string>): number => gone.filter((id) => ids.has(id)).length;
    return took.reduce((a, b) => (count(b.ids) > count(a.ids) ? b : a)).s;
  };
  const rows = before.rows.map((row): ShownRow => {
    const gone = row.cells.map((c) => c.id).filter((id) => !here.has(id));
    if (gone.length === 0) return { row };
    const s = by(gone);
    const cells = row.cells.map((c) => (here.has(c.id) ? c : { ...c, blocks: c.blocks.map((b) => onlyToSee(b, `~${s.id}~`)) }));
    return { s, row: { ...row, cells } };
  });
  return rows.filter((r) => !r.s).length === now.rows.length ? rows : [];
}

function shownIn(before: readonly Block[], from: ReadonlyMap<string, Suggestion>, now: readonly Block[], which: readonly Suggestion[]): Shown {
  const shown: Shown = { after: [], rows: [] };
  /** How much of each paragraph of the document there was. */
  const passed = new Map<string, number>();
  const visit = (blocks: readonly Block[], table?: string): void => {
    let at = "";
    for (const b of blocks) {
      const s = from.get(b.id);
      const live = b.kind === "paragraph" ? liveIn(b) : undefined;
      const start = passed.get(live ?? "") ?? 0;
      if (b.kind === "paragraph" && live !== undefined) passed.set(live, start + textOfRuns(b.runs).length);
      if (!s) {
        at = b.id;
        if (b.kind !== "table") continue;
        for (const c of cellsOf(b.rows)) visit(c.blocks, b.id);
        const taken = which.filter((x) => rowTakenFrom(x) === b.id);
        const own = taken.length > 0 && now.find((x) => x.id === b.id);
        const rows = own && own.kind === "table" ? rowsWith(b, own, taken) : [];
        if (rows.some((r) => r.s)) shown.rows.push([b.id, rows]);
        continue;
      }
      const inTable = table !== undefined ? { table } : {};
      if (b.kind !== "paragraph" || live === undefined) {
        shown.after.push({ at, item: { s, block: onlyToSee(b, `~${s.id}~`) }, ...inTable });
        continue;
      }
      // Its text is still in the document, joined with other text: that is only divided.
      const { blockId, offset } = s.anchor.start;
      const isThere = blockId === live && offset === start;
      if (!isThere) shown.isLoose = true;
      shown.after.push({ at: live, item: { s, style: b.style, ...(isThere ? {} : { from: start }) }, ...inTable });
    }
  };
  visit(before);
  return shown;
}

/** The deletions that depend on one another, each group with the part of the document around it:
 *  what is at another place has nothing to do with them. */
function groupsOf(doc: Document, all: readonly Suggestion[]): { which: Suggestion[]; blocks: Block[] }[] {
  const which = [...new Set(all)];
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
    const { op, inverse, was, ends = [], blockId: beside } = s.structural!;
    const { blockId, offset } = s.anchor.start;
    const ids = new Set([blockId, beside, ...ends]);
    if (op.type === "mergeParagraphs") ids.add(op.firstBlockId);
    if (inverse.type === "splitParagraph") ids.add(inverse.newBlockId).add(inverse.at.blockId);
    if (inverse.type === "insertBlock") collectBlockIds([inverse.block], ids);
    const table = rowTakenFrom(s);
    if (table !== undefined) {
      ids.add(table);
      const cells = inverse.type === "insertTableRow" ? inverse.row.cells : inverse.type === "setTableStructure" ? cellsOf(inverse.rows) : [];
      for (const c of cells) collectBlockIds(c.blocks, ids);
    }
    const names = [...ids];
    const places = names.flatMap((id) => indexOf.get(id) ?? []);
    const by = [beside, ...ends].flatMap((id) => indexOf.get(id) ?? []);
    const at = op.type === "removeBlock" && by.length > 0 ? Math.max(...by) : indexOf.get(blockId);
    // Two at the same gap between blocks, from both sides.
    if (at !== undefined && table === undefined) names.push(`gap ${at + (op.type === "removeBlock" && was !== "after" && offset === 0 ? 0 : 1)}`);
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

interface Range {
  from: number;
  to: number;
}

/** What suggestions have written or deleted in each paragraph, from left to right. */
function rangesBy(kind: "insert" | "delete", suggestions: readonly Suggestion[]): Map<string, Range[]> {
  const out = new Map<string, Range[]>();
  for (const s of suggestions) if (s.kind === kind) for (const { start, end } of rangesOf(s)) {
    const own = out.get(start.blockId) ?? [];
    own.push({ from: start.offset, to: end.offset });
    out.set(start.blockId, own);
  }
  for (const own of out.values()) own.sort((a, b) => a.from - b.from);
  return out;
}

const covers = (ranges: readonly Range[] | undefined, from: number, to: number): boolean =>
  (ranges ?? []).reduce((at, r) => (r.from <= at ? Math.max(at, r.to) : at), from) >= to;

function eachParagraph(blocks: readonly Block[], fn: (p: Paragraph) => void): void {
  for (const b of blocks) {
    if (b.kind === "paragraph") fn(b);
    else if (b.kind === "table") for (const c of cellsOf(b.rows)) eachParagraph(c.blocks, fn);
  }
}

/** The paragraphs that suggestions have put into the text, and those in their tables and rows. */
function newBlocks(doc: Document, { suggestions }: ReviewLayer): Set<string> {
  const ids = new Set<string>();
  const splits = new Map<string, string[]>();
  for (const { structural } of suggestions) {
    const op = structural?.op;
    if (op?.type === "splitParagraph") {
      ids.add(op.newBlockId);
      splits.set(op.at.blockId, [...(splits.get(op.at.blockId) ?? []), op.newBlockId]);
    } else if (op?.type === "insertBlock") collectBlockIds([op.block], ids);
    else for (const c of (op && rowPutBy(op))?.cells ?? []) collectBlockIds(c.blocks, ids);
  }
  if (splits.size === 0) return ids;
  // Of the two parts of a paragraph, the first is the new one if all of its text is new.
  const written = rangesBy("insert", suggestions);
  eachParagraph(doc.blocks, (p) => {
    const next = splits.get(p.id);
    if (!next || !covers(written.get(p.id), 0, textOfRuns(p.runs).length)) return;
    ids.add(p.id);
    ids.delete(next.at(-1)!);
  });
  return ids;
}

/** Of list items that are joined, the first with text that stays has the number. By the paragraph
 *  they are now: which of its parts that is, if it isn't the first. */
function numberedParts(doc: Document, { suggestions }: ReviewLayer, { after }: Plan): Map<string, number> {
  const out = new Map<string, number>();
  const offsets = new Map(suggestions.flatMap((s) => (s.structural?.op.type === "mergeParagraphs" ? [[s.id, s.anchor.start.offset]] : [])));
  if (offsets.size === 0) return out;
  const gone = rangesBy("delete", suggestions);
  eachParagraph(doc.blocks, (p) => {
    const own = p.style.list;
    const parts = own ? (after.get(p.id) ?? []).filter((x): x is Joined => "style" in x) : [];
    if (!own || parts.length === 0) return;
    const seams = [0, ...parts.map((x) => x.from ?? offsets.get(x.s.id) ?? 0), textOfRuns(p.runs).length];
    const i = seams.findIndex((from, k) => k <= parts.length && !covers(gone.get(p.id), from, seams[k + 1]!));
    const list = i > 0 && parts[i - 1]!.style.list;
    if (list && list.listId === own.listId && list.level === own.level) out.set(p.id, i);
  });
  return out;
}

/** The rest of a paragraph after a place where it was joined, from an offset in its text as shown. */
interface Part {
  id: string;
  from: number;
  s: Struck;
}

const withRuns = (p: Paragraph, runs: Run[]): Run[] => (runs.length > 0 ? runs : [{ text: "", style: p.runs[0]!.style }]);

const shapeOf = (rows: readonly TableRow[]): string => rows.map((r) => r.cells.map((c) => `${c.id}:${c.colSpan ?? 1}:${c.rowSpan ?? 1}`).join()).join("/");

/** The table as it is now, with its deleted rows. */
function withRows(table: TableBlock, shown: readonly ShownRow[]): TableBlock {
  const now = new Map(cellsOf(table.rows).map((c) => [c.id, c]));
  let at = 0;
  const rows = shown.map(({ s, row }): TableRow => {
    const cells = row.cells.map((c): TableCell => {
      const own = now.get(c.id);
      if (!own) return c;
      const { rowSpan: _, ...rest } = own;
      return { ...rest, ...(c.rowSpan !== undefined ? { rowSpan: c.rowSpan } : {}) };
    });
    return s ? { ...row, cells } : { ...table.rows[at++]!, cells };
  });
  return { ...table, rows, revision: revisionWith(table.revision, shapeOf(rows) + shown.map((r) => r.s?.id ?? "").join()) };
}

export interface DeletedView {
  /** For the layout, or undefined if nothing is deleted. */
  of(doc: Document, review: ReviewLayer): Arrange | undefined;
  /** Whether that isn't what was last laid out. */
  changed(doc: Document, review: ReviewLayer): boolean;
}

export function createDeletedView(): DeletedView {
  let last: Plan | undefined;
  let made: { ids: string[]; key: unknown[]; plan: Plan; groups: Map<string, Group>; loose: { at: number[]; ids: Set<string>; key: unknown[] } } | undefined;

  const same = (a: readonly unknown[], b: readonly unknown[]): boolean => a.length === b.length && a.every((x, i) => x === b[i]);
  const keyOf = (suggestions: readonly Suggestion[], blocks: readonly Block[]): unknown[] => {
    const tables = new Set<string>();
    const key = suggestions.flatMap((s): unknown[] => {
      const { op, inverse } = s.structural ?? {};
      const table = rowTakenFrom(s);
      if (table !== undefined) tables.add(table);
      return table !== undefined || op?.type === "removeBlock" || op?.type === "mergeParagraphs" ? [s.id, op, inverse, s.anchor.start.blockId, s.anchor.start.offset === 0, s.structural!.blockId, s.structural!.ends?.join()] : [];
    });
    if (tables.size > 0) for (const b of blocks) if (b.kind === "table" && tables.has(b.id)) key.push(shapeOf(b.rows));
    return key;
  };

  /** For a group that typing can change: the text near it, and where its suggestions are in that. */
  const textKeyOf = (blocks: readonly unknown[], which: readonly Suggestion[]): unknown[] => [...blocks, ...which.map((s) => s.anchor.start.offset)];
  const isLooseSame = (doc: Document, { suggestions }: ReviewLayer, { at, ids, key }: NonNullable<typeof made>["loose"]): boolean =>
    at.length === 0 || same(textKeyOf(at.map((i) => doc.blocks[i]), suggestions.filter((s) => ids.has(s.id))), key);

  /** Typing elsewhere doesn't change what is shown where, so it is worked out only when blocks or
   *  suggestions come or go, and then only for what is near them. */
  const planOf = (doc: Document, review: ReviewLayer): Plan | undefined => {
    const key = keyOf(review.suggestions, doc.blocks);
    if (key.length === 0) return (made = undefined);
    if (!made || made.ids.length !== doc.blocks.length || !same(key, made.key) || doc.blocks.some((b, i) => b.id !== made!.ids[i]) || !isLooseSame(doc, review, made.loose)) {
      const from = deletedBlocks(doc, review);
      const all = [...from.values(), ...review.suggestions.filter((s) => rowTakenFrom(s) !== undefined)];
      const plan: Plan = { after: new Map(), tables: new Set(), rows: new Map() };
      const groups = new Map<string, Group>();
      const [looseBlocks, ids] = [new Set<Block>(), new Set<string>()];
      for (const { which, blocks } of all.length > 0 ? groupsOf(doc, all) : []) {
        const own = [...keyOf(which, blocks), ...blocks.map((b) => b.id)];
        const name = which[0]!.id;
        const kept = made?.groups.get(name);
        const text = textKeyOf(blocks, which);
        const group = kept && same(kept.key, own) && (!kept.shown.isLoose || same(kept.text, text)) ? kept : { key: own, text, shown: shownIn(withDeleted({ ...doc, blocks: blocks.map(marked) }, review, which).blocks, from, blocks, which) };
        groups.set(name, group);
        if (group.shown.isLoose) {
          for (const b of blocks) looseBlocks.add(b);
          for (const s of which) ids.add(s.id);
        }
        for (const { at, item, table } of group.shown.after) {
          const items = plan.after.get(at);
          if (items) items.push(item);
          else plan.after.set(at, [item]);
          if (table !== undefined) plan.tables.add(table);
        }
        for (const [id, rows] of group.shown.rows) plan.rows.set(id, rows);
      }
      const at = looseBlocks.size > 0 ? doc.blocks.flatMap((b, i) => (looseBlocks.has(b) ? [i] : [])) : [];
      made = { ids: doc.blocks.map((b) => b.id), key, plan, groups, loose: { at, ids, key: textKeyOf(at.map((i) => doc.blocks[i]), review.suggestions.filter((s) => ids.has(s.id))) } };
    }
    return made.plan.after.size + made.plan.rows.size > 0 ? made.plan : undefined;
  };

  let numbered = "";
  const nameOf = (parts: ReadonlyMap<string, number>): string => [...parts].join(" ");

  return {
    changed: (doc, review) => {
      const plan = planOf(doc, review);
      return plan !== last || (plan !== undefined && nameOf(numberedParts(doc, review, plan)) !== numbered);
    },
    of(model, review) {
      const plan = (last = planOf(model, review));
      if (!plan) return undefined;
      const offsets = new Map(review.suggestions.map((s) => [s.id, s.anchor.start.offset]));
      const deleted = new Map<string, Struck>();
      const struckBy = (s: Suggestion): Struck => ({ id: s.id, color: colorForId(s.author.id) });
      const parts = new Map<string, Part>();
      const added = newBlocks(model, review);
      const numberAt = numberedParts(model, review, plan);
      numbered = nameOf(numberAt);
      /** The parts whose number goes, and those that have it. */
      const lost = new Map<string, Struck>();
      const kept = new Set<string>();

      return ({ doc, ranges, entries }) => {
        /** A paragraph as the ones that it was joined of, with what was deleted between them. */
        const divided = (p: Paragraph, items: readonly Item[]): Block[] => {
          const length = textOfRuns(p.runs).length;
          const seams: number[] = [];
          for (const x of items) if ("style" in x) seams.push(Math.min(length, Math.max(seams.at(-1) ?? 0, toShownOffset(ranges.get(p.id), x.from ?? offsets.get(x.s.id) ?? length))));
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
            const at = numberAt.get(p.id) ?? 0;
            if (at > 0 && i === 1) lost.set(p.id, struckBy(x.s));
            if (at === i) kept.add(id);
            else lost.set(id, struckBy(x.s));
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
            const more = b.kind === "table" && plan.rows.get(b.id);
            if (more && b.kind === "table") b = withRows(b, more);
            if (b.kind === "table" && plan.tables.has(b.id)) {
              const rows = b.rows.map((row) => ({ ...row, cells: row.cells.map((c) => ({ ...c, blocks: arranged(c.blocks) })) }));
              const cut = rows.flatMap((r) => r.cells.flatMap((c) => c.blocks.filter((x) => parts.has(x.id)).map((x) => `${x.id}@${parts.get(x.id)!.from}`)));
              b = { ...b, rows, revision: revisionWith(b.revision, cut.join()) };
            }
            if (items) add(items, b.kind === "paragraph" ? divided(b, items) : [b]);
            else out.push(b);
          });
          return out;
        };
        return { doc: { ...doc, blocks: arranged(doc.blocks) }, isGone: (id) => lost.has(id) || (id.startsWith("~") && !kept.has(id)), isNew: (id) => added.has(id), place: (tree) => place(tree, deleted, parts, lost, new Map([...plan.rows].map(([id, rows]) => [id, rows.map((r) => r.s && struckBy(r.s))]))) };
      };
    },
  };
}

/** Kept with those that the engine keeps: where the letters are is known by the fragment. */
const later = new WeakMap<InlineFragment[], { id: string; from: number; fragments: InlineFragment[] }>();

/** A line of a part of a paragraph as one of the whole. */
function lineFrom(l: LineBox, { id, from }: Part): LineBox {
  let kept = later.get(l.fragments);
  if (kept?.from !== from || kept.id !== id) {
    kept = { id, from, fragments: l.fragments.map((f) => ({ ...f, blockId: id, startOffset: f.startOffset + from, endOffset: f.endOffset + from })) };
    later.set(l.fragments, kept);
  }
  return { ...l, fragments: kept.fragments, ...(l.emptyOffset !== undefined ? { emptyOffset: l.emptyOffset + from } : {}) };
}

/** Takes the deleted rows out of a table on a page, each to be painted on its own. The others get
 *  the numbers back that they have in the document. `by` says of each row who deleted it. */
function rowsApart(b: PlacedBlock, by: readonly (Struck | undefined)[], parts: ReadonlyMap<string, Part>): PlacedBlock[] {
  const table = b.table!;
  const number = (row: number): number => by.slice(0, row).filter((s) => !s).length;
  const [struck, stay]: [PlacedBlock[], PlacedTableRow[]] = [[], []];
  let above: PlacedTableCell[] = [];
  for (const row of table.rows) {
    // A cell that goes on below the deleted row is still there.
    const isGone = (c: PlacedTableCell): boolean => by[c.originRow] !== undefined && (c.blocks.length === 0 || (c.blocks[0]!.blockId.startsWith("~") && !parts.has(c.blocks[0]!.blockId)));
    const gone = row.cells.filter(isGone);
    const own = row.cells.filter((c) => !isGone(c)).map((c) => ({ ...c, originRow: number(c.originRow) }));
    if (gone.length === 0) {
      stay.push({ ...row, cells: [...above, ...own].sort((x, y) => x.originCol - y.originCol) });
      above = [];
      continue;
    }
    above.push(...own);
    struck.push({ ...b, blockId: gone[0]!.blocks[0]?.blockId ?? "~", table: { ...table, y: row.y, height: row.height, rows: [{ ...row, cells: gone }] }, y: row.y, struck: by[gone[0]!.originRow]! });
  }
  const last = stay.at(-1);
  if (above.length > 0 && last) stay[stay.length - 1] = { ...last, cells: [...last.cells, ...above] };
  else if (above.length > 0) stay.push({ y: table.y, height: table.height, cells: above });
  b.firstLineIndex = number(b.firstLineIndex);
  b.table = { ...table, rows: stay };
  return struck;
}

/** Takes what is deleted out of the pages, and gives the parts of a paragraph its name and places. */
function place(tree: LayoutTree, deleted: ReadonlyMap<string, Struck>, parts: ReadonlyMap<string, Part>, lost: ReadonlyMap<string, Struck>, rows: ReadonlyMap<string, readonly (Struck | undefined)[]>): void {
  const divided = new Set([...parts.values()].map((x) => x.id));
  const last = new Map<string, { chunk: PlacedBlock; lines: number; part: string }>();
  const visit = (blocks: PlacedBlock[]): PlacedBlock[] => blocks.filter((b) => {
    if (deleted.has(b.blockId) || b.table?.rows.length === 0) return false;
    const part = parts.get(b.blockId);
    if (part || divided.has(b.blockId)) {
      const name = b.blockId;
      const id = part?.id ?? name;
      const before = last.get(id);
      const struck = lost.get(name)?.color;
      if (b.marker && struck) b.marker = { ...b.marker, struck };
      if (part) {
        const isNext = before?.part !== name;
        if (isNext && before) before.chunk.joined = part.s;
        b.blockId = id;
        b.lines = b.lines.map((l) => lineFrom(l, part));
        b.firstLineIndex = before?.lines ?? b.firstLineIndex;
      }
      last.set(id, { chunk: b, lines: b.firstLineIndex + b.lines.length, part: name });
    }
    if (b.table) for (const row of b.table.rows) for (const c of row.cells) c.blocks = visit(c.blocks);
    return true;
  });
  for (const page of tree.pages) {
    const struck = page.blocks.flatMap((b) => (deleted.has(b.blockId) ? [{ ...b, struck: deleted.get(b.blockId)! }] : rows.has(b.blockId) ? rowsApart(b, rows.get(b.blockId)!, parts) : []));
    page.blocks = visit(page.blocks);
    if (struck.length > 0) page.struck = struck;
  }
}
