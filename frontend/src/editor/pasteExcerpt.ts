// Puts a part of a document (excerpt.ts), copied in this editor or another one, into the
// document as one step: with its notes, fields, sources, bookmarks, comments and suggestions.

import {
  actsOnOpening, BAND_CONTAINERS, bakeSuggestions, blockById, buildInstruction, buildTocInstruction, CARRIED_OBJECT, type CarriedObject, containerBlocks, DEFAULT_CHAR_STYLE, containerOf, defaultStylesheet, freshId, isAddinField, isBibliography, isCollapsedAnchor, isParagraphLook, itemsOf, listsAll,
  locateParagraph, mathToPlainText, movesAlong, paragraphsOf, parseFieldInstruction, parseFieldSpec, parseTocInstruction, rangesOf, reachesOut, rebaseReview, reconcileSource, relocated, applyOp, sourcesOf, textOfRuns, userDisplayName, withoutActingFields, withoutFields, withRanges,
  type Block, type BookmarkRange, type CommentThread, type Container, type DocPosition, type Document, type Excerpt, type FieldDef, type Op, type ParaStyle, type Paragraph, type TableBlock,
  type ReviewAnchor, type ReviewLayer, type ReviewOp, type Run, type Suggestion, type UserInfo,
} from "@cw/shared";
import { addSourceOps } from "./citations";
import { withSelectionDeleted } from "./commands";
import { canGo, secondHalf, splitBreakOps } from "./sectionOps";
import type { Command } from "./state";

export interface ExcerptOptions {
  /** The comments of the document that it is put into. */
  review: ReviewLayer;
  /** It comes from this document. */
  same?: boolean;
  /** Who pastes, if a server sees to it that nobody writes under another name. */
  author?: UserInfo | undefined;
  /** False: citations become mere text. */
  citations?: boolean;
  /** False: nothing is pasted that has a list of figures in it. */
  captionLists?: boolean;
}

/** Null if it can't stand there, as a table in a cell. */
export function insertExcerpt(source: Excerpt, options: ExcerptOptions): Command {
  return (state) => {
    // What is pasted while suggesting is one suggestion, not some within others.
    const taken = embeddedHere(state.review ? { ...source, ...bakeSuggestions(source.doc, source.review, "accept") } : source, state.doc);
    const base = withSelectionDeleted(state);
    const { review } = taken;
    if (!base || taken.doc.blocks.length === 0) return null;
    const { ops, at } = base;
    let doc = ops.reduce((d, op) => applyOp(d, op).doc, state.doc);
    const before = doc;
    const add = (op: Op): void => {
      ops.push(op);
      doc = applyOp(doc, op).doc;
    };
    const here = blockById(doc, at.blockId);
    const loc = locateParagraph(doc, at.blockId);
    if (!here || !loc) return null;
    const top: Container | null = loc.kind === "top" ? "body" : loc.kind === "band" ? loc.band : null;
    if (options.captionLists === false && taken.doc.tocs) return null;
    const objects = taken.doc.blocks.every(isObject);
    if (!top && !(objects && loc.kind === "cell") && taken.doc.blocks.some((b) => b.kind !== "paragraph")) return null;
    if ((taken.doc.footnotes || taken.doc.endnotes) && loc.kind !== "top" && !(loc.kind === "cell" && loc.where === "body")) return null;

    // Text that is only suggested to go is still there, with its bookmarks.
    const now = state.review ? state.doc : before;
    const free = Object.entries(before.bookmarks ?? {}).filter(([name]) => !taken.doc.bookmarks?.[name] || isThere(now, now.bookmarks?.[name]));
    const dest: Document = { ...before, bookmarks: Object.fromEntries(free), stylesheet: before.stylesheet ?? defaultStylesheet() };
    const { part, sources } = withKnown(taken.doc, dest, options, state.shared);
    const r = reconcileSource(dest, part, { renameBookmarksOnCollision: false, freshIds: true });

    const news = <T>(all: Record<string, T>, had: Record<string, T> | undefined): [string, T][] => Object.entries(all).filter(([id]) => !had || !Object.hasOwn(had, id));
    if (r.stylesheet && r.stylesheet.styles.length > dest.stylesheet!.styles.length) add({ type: "setStylesheet", stylesheet: r.stylesheet });
    if (news(r.tableStyles, dest.tableStyles).length > 0) add({ type: "setTableStyleSheet", tableStyles: r.tableStyles });
    for (const [listId, def] of news(r.lists, dest.lists)) add({ type: "setListDefinition", listId, def });
    for (const [id, props] of news(r.sdts, dest.sdts)) add({ type: "setSdtProps", id, props });
    sources.forEach(add);
    if (!dest.citationSettings && r.citationSettings) add({ type: "setCitationSettings", settings: r.citationSettings });
    for (const [tocId, { instruction }] of news(r.tocs, dest.tocs)) add({ type: "setTocList", tocId, instruction });
    for (const [id, def] of news(r.fields, dest.fields)) add({ type: "setField", id, def });
    for (const [noteId, paras] of news(r.footnotes, dest.footnotes)) add({ type: "setFootnote", noteId, paras });
    for (const [noteId, paras] of news(r.endnotes, dest.endnotes)) add({ type: "setEndnote", noteId, paras });

    // The first paragraph joins what stands before it, and the last what stands behind.
    const from = part.blocks;
    const blocks = objects ? r.sourceBlocks.map((b) => besideOthers(b, before)) : r.sourceBlocks;
    const last = blocks.length - 1;
    const single = last === 0 && blocks[0]!.kind === "paragraph";
    const [emptyHead, emptyTail] = [at.offset === 0, at.offset === textOfRuns(here.runs).length];
    // A comment that lost a part of its text has that again.
    const back = options.same && taken.cut ? { back: true as const } : {};
    const joined = new Map<string, { id: string; offset: number }>();
    /** Those that look as they did. */
    const kept = new Set<string>();
    const join = (i: number, id: string, offset: number, looks: boolean): void => {
      const b = blocks[i] as Paragraph;
      joined.set(from[i]!.id, { id, offset });
      if (textOfRuns(b.runs)) add({ type: "insertRuns", at: { blockId: id, offset }, runs: b.runs, ...back });
      if (!looks) return;
      kept.add(from[i]!.id);
      const { sectionBreak, ...style } = b.style;
      const was = blockById(doc, id)!.style;
      const patch: ParaStyle = sectionBreak && top === "body" && i < last ? b.style : style;
      const unset = (Object.keys(was) as (keyof ParaStyle)[]).filter((k) => !(k in patch) && k !== "sectionBreak");
      add({ type: "setParaStyle", blockId: id, patch, ...(unset.length > 0 ? { unset } : {}) });
    };
    const tail = single ? null : freshId();
    let end = at;
    if (loc.kind === "cell" && objects) {
      const table = containerBlocks(doc, loc.where)[loc.bi] as TableBlock;
      const row = table.rows[loc.ri]!;
      const cells = row.cells.map((c, ci) => (ci === loc.ci ? { ...c, blocks: [...c.blocks.slice(0, loc.pi + 1), ...blocks, ...c.blocks.slice(loc.pi + 1)] } : c));
      add({ type: "setTableRow", tableId: table.id, rowIndex: loc.ri, row: { ...row, cells } });
    } else if (!tail) {
      join(0, at.blockId, at.offset, emptyHead && emptyTail && taken.whole === true);
      end = { ...at, offset: at.offset + textOfRuns((blocks[0] as Paragraph).runs).length };
    } else {
      add({ type: "splitParagraph", at, newBlockId: tail, ...secondHalf(here), ...(here.sdtPath?.length ? { newSdtPath: here.sdtPath } : {}) });
      splitBreakOps(here).forEach(add);
      let index = top ? containerBlocks(doc, top).findIndex((x) => x.id === tail) : -1;
      blocks.forEach((b, i) => {
        if (b.kind === "paragraph" && (i === 0 || i === last)) {
          const [id, offset] = i === 0 ? [at.blockId, at.offset] : [tail, 0];
          join(i, id, offset, i === 0 ? emptyHead : emptyTail);
          end = { blockId: id, offset: offset + textOfRuns(b.runs).length };
        } else if (top) {
          const sdtPath = [...(here.sdtPath ?? []), ...(b.sdtPath ?? [])];
          const block: Block = { ...b, ...(sdtPath.length > 0 ? { sdtPath } : {}) };
          if (block.kind === "paragraph" && top !== "body") block.style = withoutBreak(block.style);
          add({ type: "insertBlock", index: index++, block, where: top });
          end = b.kind === "paragraph" ? { blockId: b.id, offset: textOfRuns(b.runs).length } : { blockId: tail, offset: 0 };
        } else if (b.kind === "paragraph") {
          const above = { blockId: end.blockId, offset: textOfRuns(blockById(doc, end.blockId)!.runs).length };
          add({ type: "splitParagraph", at: above, newBlockId: b.id, newStyle: withoutBreak(b.style) });
          if (textOfRuns(b.runs)) add({ type: "insertRuns", at: { blockId: b.id, offset: 0 }, runs: b.runs, ...back });
          end = { blockId: b.id, offset: textOfRuns(b.runs).length };
        }
      });
      // The empty line that a table or picture was pasted into.
      if (top && emptyHead && blocks[0]!.kind !== "paragraph" && canGo(here, containerBlocks(doc, top)[0], blocks[0]!.kind)) add({ type: "removeBlock", blockId: at.blockId });
    }

    const place = ({ blockId, offset }: DocPosition): DocPosition => {
      const j = joined.get(blockId);
      return j ? { blockId: j.id, offset: j.offset + offset } : { blockId: r.idMap.blocks[blockId] ?? blockId, offset };
    };
    const range = (a: ReviewAnchor): ReviewAnchor => ({ start: place(a.start), end: place(a.end) });
    for (const [name, b] of Object.entries(part.bookmarks ?? {})) {
      const name2 = r.idMap.bookmarks[name];
      if (name2 === undefined) continue; // it stays with the original
      const { whole, ...at } = { ...b, ...range(b) };
      const all = whole && textOfRuns(blockById(doc, at.start.blockId)?.runs ?? []).length === textOfRuns(paragraphIn(part, b.start.blockId)?.runs ?? []).length;
      add({ type: "setBookmark", name: name2, range: { ...at, ...(all ? { whole } : {}) } });
    }

    const reviewOps: ReviewOp[] = [
      ...suggestionsHere(review.suggestions, part, r.sourceBlocks, r.idMap, place, joined, kept, before, taken, options).map((s): ReviewOp => ({ type: "addSuggestion", s })),
      ...review.threads.map((t): ReviewOp => ({ type: "addThread", t: threadHere(t, range(t.anchor), before, options) })),
    ];
    return { ops, selectionAfter: { anchor: end, focus: end }, origin: "paste", ...(reviewOps.length > 0 ? { reviewOps } : {}) };
  };
}

/** What is selected with a frame around it, but for a list of sources. */
export const isObject = (b: Block): boolean => b.kind !== "paragraph" && b.kind !== "table" && !isBibliography(b);

/** A copy of what stands free on the page is a bit lower and to the right, or nobody would see that there are two. */
function besideOthers(b: Block, doc: Document): Block {
  if ((b.kind !== "image" && b.kind !== "shape") || !b.anchor) return b;
  const { anchor } = b;
  const all = (["body", ...BAND_CONTAINERS] as const).flatMap((where) => containerBlocks(doc, where)).flatMap((x) => ((x.kind === "image" || x.kind === "shape") && x.anchor) || []);
  let by = 0;
  while (all.some((a) => a.offsetXPx === anchor.offsetXPx + by && a.offsetYPx === anchor.offsetYPx + by)) by += 12;
  return by ? { ...b, anchor: { ...anchor, offsetXPx: anchor.offsetXPx + by, offsetYPx: anchor.offsetYPx + by } } : b;
}

const withoutBreak = ({ sectionBreak: _, ...style }: ParaStyle): ParaStyle => style;
const paragraphIn = (doc: Document, id: string): Paragraph | undefined => blockById(doc, id) ?? undefined;

/** Whether a bookmark still has text, or was cut with it. */
function isThere(doc: Document, b: BookmarkRange | undefined): boolean {
  const p = b && blockById(doc, b.start.blockId);
  return !!p && (b.whole ? textOfRuns(p.runs) !== "" : !isCollapsedAnchor(b));
}

/** Without what the document has already: its own lists go on, and its sources are cited. */
function withKnown(from: Document, to: Document, options: ExcerptOptions, shared?: boolean): { part: Document; sources: Op[] } {
  const part: Document = { ...from };
  if (part.lists && options.same) part.lists = Object.fromEntries(Object.entries(part.lists).filter(([id, def]) => JSON.stringify(to.lists?.[id]) !== JSON.stringify(def)));
  const cites = options.citations !== false;
  if (!cites) part.blocks = part.blocks.filter((b) => !isBibliography(b));
  part.blocks = part.blocks.map(objectHere);
  const { ops: sources, tags } = addSourceOps(to, cites ? [...sourcesOf(part).values()] : [], shared, !part.blocks.some((b) => isBibliography(b) && listsAll(b)));
  delete part.sources;
  const lost = new Set<string>();
  const fields: Record<string, FieldDef> = {};
  for (const [id, pasted] of Object.entries(part.fields ?? {})) {
    const def = fieldHere(pasted, to);
    const spec = def?.spec;
    if (!def) lost.add(id);
    else if (spec?.type === "CITATION") {
      const cited = { ...spec, items: itemsOf(spec).map((it) => ({ ...it, tag: tags.get(it.tag) ?? it.tag })) };
      if (cites) fields[id] = { ...def, spec: cited, instruction: buildInstruction(cited) };
      else lost.add(id);
      // What it refers to stayed in the other document.
    } else if (spec && "bookmark" in spec && !part.bookmarks?.[spec.bookmark] && !to.bookmarks?.[spec.bookmark]) lost.add(id);
    else fields[id] = def;
  }
  if (part.fields) part.fields = fields;
  if (part.tocs) part.tocs = Object.fromEntries(Object.entries(part.tocs).map(([id, { instruction: says }]) => [id, { instruction: parseFieldInstruction(says).name === "TOC" ? says : buildTocInstruction(parseTocInstruction(says)) }]));
  if (lost.size > 0) {
    const plain = (notes: Record<string, Paragraph[]>): Record<string, Paragraph[]> => Object.fromEntries(Object.entries(notes).map(([id, paras]) => [id, withoutFields(paras, lost) as Paragraph[]]));
    part.blocks = withoutFields(part.blocks, lost);
    if (part.footnotes) part.footnotes = plain(part.footnotes);
    if (part.endnotes) part.endnotes = plain(part.endnotes);
  }
  return { part, sources };
}

/** An object of another program, such as a formula of MathType, comes back in the document that has
 *  it. Anywhere else only its name is left: any page could have written what is in it. */
function embeddedHere(from: Excerpt, to: Document): Excerpt {
  const { sdts = {} } = from.doc;
  const isHere = (id: string): boolean => !!to.sdts?.[id]?.object && JSON.stringify(to.sdts[id].object) === JSON.stringify(sdts[id]?.object);
  const named = (run: Run): Run => {
    const { equation, ...style } = run.style;
    const field = style.fieldId !== undefined ? from.doc.fields?.[style.fieldId] : undefined;
    // The hidden blank in the place of a field that shows nothing goes with the field.
    if (field && run.text === " " && style.hidden && !style.sdtPath?.length && !fieldHere(field, to)) return { text: "", style };
    return !equation?.object || isHere(equation.object.objectRef) ? run : { text: mathToPlainText(equation.root), style };
  };
  let { doc, review } = from;
  for (const p of paragraphsOf(doc)) {
    let end = textOfRuns(p.runs).length;
    for (const run of p.runs.slice().reverse()) {
      const start = end - run.text.length;
      const now = named(run);
      if (now !== run) {
        const done = applyOp(doc, { type: "setRuns", blockId: p.id, runs: now.text ? [now] : [], range: { start, end } });
        [doc, review] = [done.doc, rebaseReview(review, done.mapPosition)];
      }
      end = start;
    }
  }
  // And in what isn't text of the document: headers of a section, fields, suggestions.
  const walk = <T>(v: T): T => {
    if (Array.isArray(v)) return v.map(walk) as T;
    if (typeof v !== "object" || v === null) return v;
    if ("omml" in v || "mathml" in v) return { type: "unknown" } as T; // a part of a formula, with XML that would be saved as it is
    const it = "text" in v && "style" in v ? named(v as unknown as Run) : v;
    return Object.fromEntries(Object.entries(it).map(([k, x]) => [k, walk(x)])) as T;
  };
  const controls = Object.entries(sdts).filter(([, { object }]) => !object);
  return { ...from, doc: { ...walk(doc), sdts: Object.fromEntries(controls) }, review: walk(review) };
}

/** A chart or the like, whose text can have fields too. */
function objectHere(b: Block): Block {
  if (b.kind === "table") return { ...b, rows: b.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: c.blocks.map(objectHere) })) })) };
  if (b.kind !== "custom" || b.customType !== CARRIED_OBJECT) return b;
  const data = b.data as CarriedObject;
  return { ...b, data: { ...data, xml: withoutActingFields(data.xml, true) } };
}

/** A field as it may come from a clipboard, which any page can write: one of those that the
 *  editor makes itself, one of an add-in, an entry for an index or a list, or one that the document has. Null for any other,
 *  which becomes mere text: Word carries out what it says. */
function fieldHere(def: FieldDef, to: Document): FieldDef | null {
  const { instruction, spec } = def;
  const known = to.fields?.[def.id];
  if (known?.instruction === instruction && known.kind === def.kind && !spec && !actsOnOpening(instruction)) return def;
  if (reachesOut(instruction)) return null;
  if (spec) return { ...def, kind: "builtin", instruction: parseFieldSpec(parseFieldInstruction(instruction), DEFAULT_CHAR_STYLE)?.type === spec.type ? instruction : buildInstruction(spec) };
  return isAddinField(def) || /^\s*(?:XE|TC|TA)\s[^{}]*$/i.test(instruction) ? def : null;
}


/** A comment whose text was cut moves with it. Otherwise it's a copy, as in Word. */
function threadHere(t: CommentThread, anchor: ReviewAnchor, doc: Document, options: ExcerptOptions): CommentThread {
  const now = options.same ? options.review.threads.find((x) => x.id === t.id) : undefined;
  if (now && (!locateParagraph(doc, now.anchor.start.blockId) || (now.lost && isCollapsedAnchor(now.anchor)))) {
    const { lost: _, ...rest } = now;
    return { ...rest, anchor };
  }
  const comments = t.comments.map(({ mentions, ...c }) => {
    const me = !options.same && options.author?.id !== c.author.id ? options.author : undefined;
    const style = c.body[0]?.style;
    return {
      ...c, id: freshId(), ...(options.same ? { copyOf: c.id, ...(mentions ? { mentions } : {}) } : {}),
      ...(me && style ? { author: me, body: [{ text: `${userDisplayName(c.author)}: `, style }, ...c.body] } : me ? { author: me } : {}),
    };
  });
  return { ...t, id: freshId(), anchor, comments };
}

/** Whether what a record is about was cut, and it moves with that. */
function wasCut(s: Suggestion, doc: Document, { cut, doc: part }: Excerpt, review: ReviewLayer): boolean {
  const now = review.suggestions.find((x) => x.id === s.id);
  if (!s.structural) return cut === true && (!now || rangesOf(now).every((r) => isCollapsedAnchor(r) || !locateParagraph(doc, r.start.blockId)));
  if (!now?.structural) return false;
  if (!movesAlong(now, (id) => !!containerOf(doc, id) || !!locateParagraph(doc, id))) return true;
  const beside = (d: Document, { blockId, offset }: DocPosition): string => textOfRuns(blockById(d, blockId)?.runs ?? []).slice(Math.max(0, offset - 1), offset + 1);
  return cut === true && beside(doc, now.anchor.start) !== beside(part, s.anchor.start);
}

function suggestionsHere(
  suggestions: readonly Suggestion[], part: Document, blocks: readonly Block[], ids: ReturnType<typeof reconcileSource>["idMap"], place: (at: DocPosition) => DocPosition,
  joined: ReadonlyMap<string, { id: string }>, kept: ReadonlySet<string>, doc: Document, taken: Excerpt, options: ExcerptOptions,
): Suggestion[] {
  const named = new Map<string, string>(); // cells, and what only the records have
  const pair = (a: readonly Block[], b: readonly Block[]): void => a.forEach((x, i) => {
    const y = b[i];
    if (x.kind !== "table" || y?.kind !== "table") return;
    x.rows.forEach((row, ri) => row.cells.forEach((c, ci) => {
      const d = y.rows[ri]?.cells[ci];
      if (!d) return;
      named.set(c.id, d.id);
      pair(c.blocks, d.blocks);
    }));
  });
  pair(part.blocks, blocks);
  const fresh = (id: string): string => {
    if (!named.has(id)) named.set(id, freshId());
    return named.get(id)!;
  };
  const block = (id: string): string => joined.get(id)?.id ?? ids.blocks[id] ?? fresh(id);
  const groups = new Map<string, string>();
  return suggestions.flatMap((s): Suggestion[] => {
    if (s.structural) {
      const own = s.structural.op.type === "insertBlock" || isParagraphLook(s);
      // The paragraph it is about has become part of another one.
      if (!movesAlong(s, (id) => id in ids.blocks) || (own && joined.has(s.structural.blockId) && !(isParagraphLook(s) && kept.has(s.structural.blockId)))) return [];
    }
    if (s.groupId !== undefined && !groups.has(s.groupId)) groups.set(s.groupId, freshId());
    const moves = options.same && wasCut(s, doc, taken, options.review);
    // A copy is a suggestion of whoever pastes it, if it matters under whose name.
    const me = !moves && options.author?.id !== s.author.id ? options.author : undefined;
    const rest = withRanges(s, rangesOf(s).map((r) => ({ start: place(r.start), end: place(r.end) })));
    return [{
      ...rest, ...(moves ? {} : { id: freshId() }), ...(me ? { author: me, createdAt: Date.now() } : {}),
      ...(s.groupId !== undefined ? { groupId: groups.get(s.groupId)! } : {}),
      ...(s.structural ? { structural: relocated(s.structural, place, block, (kind, id) => ids[kind][id] ?? id) } : {}),
    }];
  });
}
