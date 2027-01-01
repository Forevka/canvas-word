// Citing sources: what stands at the caret, and the commands that change citations, the list
// of sources and the sources themselves. A command never rewrites what other citations say,
// since that is worked out from the document (shared/citations/derive.ts).

import {
  applyOp,
  bibliographyHeading,
  blockById,
  buildInstruction,
  citationItems,
  citingFields,
  defaultStylesheet,
  DEFAULT_CHAR_STYLE,
  DEFAULT_PARA_STYLE,
  deriveCitations,
  documentLanguage,
  freshId,
  isBibliography,
  itemsOf,
  knownStyle,
  makeTag,
  newBibliography,
  paragraphsOf,
  plainText,
  resolveStyle,
  sharedTag,
  sourcesOf,
  styleAtRuns,
  typingStyleAt,
  textOfRuns,
  Works,
  type Block,
  type CitationItem,
  type CitationOrder,
  type CitationSettings,
  type CitationStyleId,
  type CustomBlock,
  type DocPosition,
  type DocSelection,
  type Document,
  type FieldDef,
  type Op,
  type Paragraph,
  type Run,
  type Source,
  tokensIn,
  type BibliographyData,
} from "@cw/shared";
import { splitBreakOps } from "./sectionOps";
import { caret, findFieldRanges, orderedRange, tr } from "./commands";
import type { Command, EditorState } from "./state";

export interface CitationAt {
  fieldId: string;
  items: readonly CitationItem[];
  blockId: string;
  start: number;
  end: number;
}

export function citationsIn(doc: Document, p: { id: string; runs: Run[] }): CitationAt[] {
  const out: CitationAt[] = [];
  let at = 0;
  for (const r of p.runs) {
    const end = at + r.text.length;
    const items = r.text ? citationItems(doc, r.style.fieldId) : undefined;
    const last = out[out.length - 1];
    if (items && last?.end === at && last.fieldId === r.style.fieldId) last.end = end;
    else if (items) out.push({ fieldId: r.style.fieldId!, items, blockId: p.id, start: at, end });
    at = end;
  }
  return out;
}

const around = (doc: Document, pos: DocPosition): CitationAt[] => {
  const p = doc.fields ? blockById(doc, pos.blockId) : undefined;
  return p ? citationsIn(doc, p) : [];
};

/** The citation that the caret is at. */
export function citationAtPosition(doc: Document, pos: DocPosition): CitationAt | null {
  const near = around(doc, pos).filter((c) => pos.offset >= c.start && pos.offset <= c.end);
  return near.find((c) => pos.offset < c.end) ?? near[0] ?? null;
}

/** A citation or a page number is one thing: the caret stands before it or after it, and a selection
 *  has all of it or none. `from` is where the caret was, so that the arrow keys step over it. */
export function outsideCitations(doc: Document, sel: DocSelection, from: DocPosition | null): DocSelection {
  const inside = (p: DocPosition): { start: number; end: number } | undefined => {
    const block = blockById(doc, p.blockId);
    return [...around(doc, p), ...(block ? tokensIn(doc, block) : [])].find((c) => p.offset > c.start && p.offset < c.end);
  };
  const edge = (p: DocPosition): DocPosition => {
    const c = inside(p);
    if (!c) return p;
    const was = from?.blockId === p.blockId ? from.offset : undefined;
    const toEnd = was === c.start ? true : was === c.end ? false : p.offset - c.start > c.end - p.offset;
    return { blockId: p.blockId, offset: toEnd ? c.end : c.start };
  };
  const sameBlock = sel.anchor.blockId === sel.focus.blockId;
  const collapsed = sameBlock && sel.anchor.offset === sel.focus.offset;
  const piece = sameBlock && !collapsed ? inside(sel.focus) : undefined;
  if (piece && sel.anchor.offset > piece.start && sel.anchor.offset < piece.end) {
    // A double-click on it.
    const [start, end] = [piece.start, piece.end].map((offset) => ({ blockId: sel.focus.blockId, offset })) as [DocPosition, DocPosition];
    return { ...sel, anchor: start, focus: end };
  }
  const focus = edge(sel.focus);
  const anchor = collapsed ? focus : edge(sel.anchor);
  return focus === sel.focus && anchor === sel.anchor ? sel : { ...sel, anchor, focus };
}

// ---------------------------------------------------------------------------
// Sources

/** Ops that put sources into the document, each under a tag of its own, and what their tags
 *  became. One that is there already is not added again. In a document that is `shared`,
 *  "Smith2020" can be the tag of another one that somebody adds at this moment, or that the
 *  server keeps back since no text cites it (withoutLeftovers). `withCitation`: they come with
 *  one, not for themselves. */
export function addSourceOps(doc: Document, sources: readonly Source[], shared = false, withCitation = false): { ops: Op[]; tags: Map<string, string>; added: number } {
  const ops: Op[] = [];
  const tags = new Map<string, string>();
  const known = new Map(sourcesOf(doc));
  const works = new Works<Source>();
  for (const s of known.values()) works.add(s, s);
  let added = 0;
  for (const s of sources) {
    const same = works.take(s);
    const tag = same?.tag ?? makeTag(s, known, shared ? sharedTag(s) : s.tag);
    tags.set(s.tag, tag);
    if (same) {
      const { withCitation: only, ...source } = known.get(tag)!;
      if (only && !withCitation) {
        known.set(tag, source);
        ops.push({ type: "setSource", tag, source });
      }
      continue;
    }
    const source = { ...s, tag, ...(withCitation ? { withCitation } : {}) };
    known.set(tag, source);
    works.add(source, source);
    ops.push({ type: "setSource", tag, source });
    added++;
  }
  return { ops, tags, added };
}

export function addSourcesCmd(sources: readonly Source[]): Command {
  return (state) => {
    const { ops } = addSourceOps(state.doc, sources, state.shared);
    return ops.length ? tr(ops, state.selection, "command") : null;
  };
}

/** Ops that point citations at other sources. */
function retagOps(doc: Document, tags: ReadonlyMap<string, string>): Op[] {
  return Object.values(doc.fields ?? {}).flatMap((def): Op[] => {
    if (def.spec?.type !== "CITATION" || !itemsOf(def.spec).some((it) => tags.has(it.tag))) return [];
    const items = new Map<string, CitationItem>();
    for (const it of itemsOf(def.spec)) {
      const tag = tags.get(it.tag) ?? it.tag;
      const key = JSON.stringify([tag, it.locator]);
      // Two sources of one citation can turn out to be one.
      if (!items.has(key)) items.set(key, { ...it, tag });
    }
    return [{ type: "setField", id: def.id, def: citationDef(def.id, [...items.values()], def.spec.lcid, def.locked) }];
  });
}

/** Changes a source: what differs in `edited` from `opened`, since somebody else can have
 *  corrected the rest meanwhile. Its tag can change too, and its citations follow. */
export function editSourceCmd(tag: string, edited: Source, opened?: Source): Command {
  return (state) => {
    const others = new Map(sourcesOf(state.doc));
    const now = opened && others.get(tag);
    const source = now ? { ...now } : edited;
    if (now) {
      for (const k of new Set([...Object.keys(opened), ...Object.keys(edited)]) as Set<keyof Source>) {
        if (JSON.stringify(opened[k]) === JSON.stringify(edited[k])) continue;
        if (edited[k] === undefined) delete source[k];
        else Object.assign(source, { [k]: edited[k] });
      }
    }
    others.delete(tag);
    const next = { ...source, tag: source.tag === tag ? tag : makeTag(source, others, source.tag) };
    if (next.tag !== tag) next.formerTags = [...(source.formerTags ?? []), tag];
    const ops: Op[] = next.tag === tag ? [] : [{ type: "setSource", tag, source: null }];
    ops.push({ type: "setSource", tag: next.tag, source: next });
    if (next.tag !== tag) ops.push(...retagOps(state.doc, new Map([[tag, next.tag]])));
    return tr(ops, state.selection, "command");
  };
}

/** Citations of a source that is gone keep saying what they said. */
export function removeSourcesCmd(tags: readonly string[]): Command {
  return (state) => {
    const gone = tags.filter((t) => sourcesOf(state.doc).has(t));
    if (gone.length === 0) return null;
    return tr([...freezeOps(state.doc, gone), ...gone.map((tag): Op => ({ type: "setSource", tag, source: null }))], state.selection, "command");
  };
}

/** Writes into the text what citations say now, where that is all that will be left of them. */
function freezeOps(doc: Document, gone: readonly string[]): Op[] {
  const derived = deriveCitations(doc);
  const changes = Object.values(doc.fields ?? {}).flatMap((def) => {
    if (def.spec?.type !== "CITATION" || itemsOf(def.spec).some((it) => sourcesOf(doc).has(it.tag) && !gone.includes(it.tag))) return [];
    const says = derived.citation(def.id);
    if (!says) return [];
    return findFieldRanges(doc, def.id).flatMap((r) => {
      const block = blockById(doc, r.blockId)!;
      const style = styleAtRuns(block.runs, r.start + 1)!;
      if (textOfRuns(block.runs).slice(r.start, r.end) === plainText(says)) return [];
      return [{ ...r, runs: [{ text: plainText(says), style }] }];
    });
  });
  // From the last to the first, or one would move those after it.
  return changes.sort((a, b) => b.start - a.start).flatMap(({ blockId, start, end, runs }): Op[] => [
    { type: "deleteRange", blockId, start, end },
    { type: "insertRuns", at: { blockId, offset: start }, runs },
  ]);
}

/** Makes one source of several; every citation of the others follows. */
export function mergeSourcesCmd(groups: readonly (readonly string[])[], merged: readonly Source[]): Command {
  return (state) => {
    const tags = new Map<string, string>();
    const ops: Op[] = [];
    groups.forEach((group, i) => {
      const keep = group[0]!;
      const were = [...new Set(group.flatMap((t) => [t, ...(sourcesOf(state.doc).get(t)?.formerTags ?? [])]))].filter((t) => t !== keep);
      ops.push({ type: "setSource", tag: keep, source: { ...merged[i]!, tag: keep, formerTags: were } });
      for (const tag of group.slice(1)) {
        tags.set(tag, keep);
        ops.push({ type: "setSource", tag, source: null });
      }
    });
    if (ops.length === 0) return null;
    return tr([...ops, ...retagOps(state.doc, tags)], state.selection, "command");
  };
}

/** Ops that undo a change of a source, or do it again, for only the properties that it changed:
 *  somebody else can have corrected the others since, or these. `opposite` are the ops they reverse. */
export function onlyOwnEdits(doc: Document, ops: Op[], opposite: readonly Op[]): Op[] {
  const same = (a: unknown, b: unknown): boolean => JSON.stringify(a) === JSON.stringify(b);
  const goes = (tag: string): boolean => ops.some((op) => op.type === "setSource" && !op.source && op.tag === tag);
  // The host's style and the user's choice are two ops of one step: what counts is what they made together.
  const settings = (list: readonly Op[]): Extract<Op, { type: "setCitationSettings" }> | undefined => list.filter((op) => op.type === "setCitationSettings").at(-1);
  const [last, were] = [settings(ops), settings(opposite)];
  return ops.filter((op) => op.type !== "setCitationSettings" || op === last).map((op) => {
    if (op.type === "setCitationSettings") return were ? { ...op, settings: ownSettings(doc.citationSettings, were.settings, op.settings) } : op;
    if (op.type !== "setSource" || !op.source) return op;
    const to = op.source;
    // With another tag it is one source all the same.
    const from = opposite.flatMap((o) => (o.type === "setSource" && o.source ? [o.source] : []))
      .find((s) => s.tag === op.tag || (goes(s.tag) && (s.formerTags?.includes(op.tag) || to.formerTags?.includes(s.tag))));
    const now = from && sourcesOf(doc).get(from.tag);
    if (!now) return op;
    const source: Source = { ...now, tag: op.tag };
    for (const k of new Set([...Object.keys(from), ...Object.keys(to)]) as Set<keyof Source>) {
      if (k === "tag" || same(from[k], to[k]) || !same(now[k], from[k])) continue;
      if (to[k] === undefined) delete source[k];
      else Object.assign(source, { [k]: to[k] });
    }
    return { ...op, source };
  });
}

/** The settings there are `now`, with the style and the order taken back from `from` to `to`, each where
 *  nobody has chosen another since. */
function ownSettings(now: CitationSettings | undefined, from: CitationSettings | null, to: CitationSettings | null): CitationSettings | null {
  const styleOf = (s: CitationSettings | null | undefined): string => JSON.stringify([s?.style, s?.word]);
  const style = styleOf(now) === styleOf(from) ? to : now;
  const order = now?.order === from?.order ? to?.order : now?.order;
  if (!style && !order) return null;
  const { order: _, ...rest } = style ?? { style: knownStyle(undefined) };
  return { ...rest, ...(order ? { order } : {}) };
}

/** Which citation cites which source. */
export const citingNow = (fields: Document["fields"]): string[] =>
  Object.entries(fields ?? {}).flatMap(([id, def]) => (def?.spec?.type === "CITATION" ? itemsOf(def.spec).map((it) => `${id} ${it.tag}`) : []));

/** Ops that undo something, or do it again, without taking away a source that somebody cites by
 *  now. Those in `before` cited it when it was deleted. */
export function keepingCited(doc: Document, ops: Op[], before: readonly string[] = []): Op[] {
  if (!ops.some((op) => op.type === "setSource" && !op.source)) return ops;
  const fields = { ...doc.fields };
  for (const op of ops) if (op.type === "setField") Object.assign(fields, { [op.id]: op.def });
  const cited = new Set(citingNow(fields).filter((c) => !before.includes(c)).map((c) => c.slice(c.indexOf(" ") + 1)));
  return ops.filter((op) => op.type !== "setSource" || op.source || !cited.has(op.tag));
}

/** How often each source is cited. */
export function citationCounts(doc: Document): Map<string, number> {
  const counts = new Map<string, number>();
  for (const id of citingFields(doc)) {
    for (const tag of new Set(citationItems(doc, id)!.map((it) => it.tag))) counts.set(tag, (counts.get(tag) ?? 0) + 1);
  }
  return counts;
}

/** Tags that are cited and that no source has: it was deleted, or the file came without it.
 *  With how often each is cited, and the source it was merged into, if it was. */
export function missingSources(doc: Document): { tag: string; count: number; became?: Source }[] {
  const now = new Map([...sourcesOf(doc).values()].flatMap((s) => (s.formerTags ?? []).map((t) => [t, s])));
  return [...citationCounts(doc)].filter(([tag]) => !sourcesOf(doc).has(tag)).map(([tag, count]) => {
    const became = now.get(tag);
    return { tag, count, ...(became ? { became } : {}) };
  });
}

/** Where such citations are in the text. */
export function citationsWithoutSource(doc: Document): CitationAt[] {
  const isLost = (items: readonly CitationItem[]): boolean => items.some((it) => !sourcesOf(doc).has(it.tag));
  if (!Object.values(doc.fields ?? {}).some((def) => def.spec?.type === "CITATION" && isLost(itemsOf(def.spec)))) return [];
  return paragraphsOf(doc).flatMap((p) => citationsIn(doc, p).filter((c) => isLost(c.items)));
}

/** Citations of `tag` cite another source from now on. */
export const citeInsteadCmd = (tag: string, other: string): Command => (state) => {
  const ops = retagOps(state.doc, new Map([[tag, other]]));
  return ops.length ? tr(ops, state.selection, "command") : null;
};

// ---------------------------------------------------------------------------
// Citations

export const citationDef = (id: string, items: CitationItem[], lcid?: string, locked?: boolean): FieldDef => {
  const spec = { type: "CITATION" as const, items, ...(lcid ? { lcid } : {}) };
  return { id, instruction: buildInstruction(spec), name: "CITATION", kind: "builtin", spec, ...(locked ? { locked } : {}) };
};

/** What a new citation says where it stands, for the text that is kept with it. */
function saysAfter(doc: Document, ops: readonly Op[], fieldId: string): string {
  let after = doc;
  for (const op of ops) after = applyOp(after, op).doc;
  return plainText(deriveCitations(after).citation(fieldId) ?? []) || "(citation)";
}

/** Cites sources at the caret, or after what is selected; those not in the document yet come
 *  along in `sources`. */
export function insertCitationCmd(items: readonly CitationItem[], sources: readonly Source[] = []): Command {
  return (state) => {
    if (!state.selection || items.length === 0) return null;
    const at = orderedRange(state, state.selection)[1];
    const block = blockById(state.doc, at.blockId);
    if (!block) return null;
    const add = addSourceOps(state.doc, sources, state.shared, true);
    const cited = items.map((it) => ({ ...it, tag: add.tags.get(it.tag) ?? it.tag }));
    const { fieldId: _, link: __, ...style } = typingStyleAt(block.runs, at.offset) ?? bodyStyle(state.doc);
    const id = freshId();
    const lcid = /^uk\b/i.test(documentLanguage(state.doc) ?? "") ? "1058" : undefined;
    const ops: Op[] = [...add.ops, { type: "setField", id, def: citationDef(id, cited, lcid) }];
    const runs = (text: string): Op => ({ type: "insertRuns", at, runs: [{ text, style: { ...style, fieldId: id } }] });
    const text = saysAfter(state.doc, [...ops, runs("?")], id);
    ops.push(runs(text));
    return tr(ops, caret(at.blockId, at.offset + text.length), "command");
  };
}

const bodyStyle = (doc: Document): Run["style"] => ({ ...DEFAULT_CHAR_STYLE, ...(doc.stylesheet ? resolveStyle(doc.stylesheet, doc.stylesheet.defaultStyleId).char : {}) });

export function editCitationCmd(fieldId: string, items: readonly CitationItem[], sources: readonly Source[] = []): Command {
  return (state) => {
    const def = state.doc.fields?.[fieldId];
    if (def?.spec?.type !== "CITATION") return null;
    if (items.length === 0) return removeCitationCmd(fieldId)(state);
    const add = addSourceOps(state.doc, sources, state.shared, true);
    const cited = items.map((it) => ({ ...it, tag: add.tags.get(it.tag) ?? it.tag }));
    return tr([...add.ops, { type: "setField", id: fieldId, def: citationDef(fieldId, cited, def.spec.lcid, def.locked) }], state.selection, "command");
  };
}


/** The same where changes are only suggested: the old one goes and a new one comes, which can
 *  be accepted or rejected. */
export function suggestCitationCmd(fieldId: string, items: readonly CitationItem[], sources: readonly Source[] = []): Command {
  return (state) => {
    const [range, more] = findFieldRanges(state.doc, fieldId);
    if (!range || more) return null;
    const change = insertCitationCmd(items, sources)({ ...state, selection: caret(range.blockId, range.end) });
    return change && { ...change, ops: [...change.ops, { type: "deleteRange", blockId: range.blockId, start: range.start, end: range.end }], selectionAfter: state.selection };
  };
}

/** What the citation would say, or null if there is no place for it. */
export function previewCitation(state: EditorState, fieldId: string | undefined, items: readonly CitationItem[], sources: readonly Source[]): string | null {
  const change = (fieldId ? editCitationCmd(fieldId, items, sources) : insertCitationCmd(items, sources))(state);
  const id = fieldId ?? change?.ops.find((op) => op.type === "setField")?.id;
  return change && id ? saysAfter(state.doc, change.ops, id) : null;
}

export function removeCitationCmd(fieldId: string): Command {
  return (state) => {
    const ranges = findFieldRanges(state.doc, fieldId);
    const first = ranges[0];
    if (!first) return null;
    const ops = [...ranges].reverse().map((r): Op => ({ type: "deleteRange", blockId: r.blockId, start: r.start, end: r.end }));
    return tr(ops, caret(first.blockId, first.start), "command");
  };
}

// ---------------------------------------------------------------------------
// The style, and the list of sources

const bibliographiesIn = (blocks: readonly Block[]): CustomBlock[] => blocks.filter(isBibliography);
export const bibliographyOf = (doc: Document): CustomBlock | undefined => bibliographiesIn(doc.blocks)[0];

/** Another style: citations and the list follow by themselves, a heading over the list that
 *  is still the one it came with is renamed. */
export function setCitationStyleCmd(style: CitationStyleId): Command {
  return (state) => {
    const { doc } = state;
    const was = deriveCitations(doc);
    if (doc.citationSettings && was.style === style) return null;
    const order = doc.citationSettings?.order;
    const ops: Op[] = [{ type: "setCitationSettings", settings: { style, ...(order ? { order } : {}) } }];
    const heading = bibliographyHeading(style, was.language);
    for (const list of bibliographiesIn(doc.blocks)) {
      const above = doc.blocks[doc.blocks.indexOf(list) - 1];
      if (above?.kind !== "paragraph" || heading === was.heading || textOfRuns(above.runs) !== was.heading) continue;
      ops.push(
        { type: "insertText", at: { blockId: above.id, offset: 0 }, text: heading },
        { type: "deleteRange", blockId: above.id, start: heading.length, end: heading.length + was.heading.length },
      );
    }
    return tr(ops, state.selection, "command");
  };
}

/** Numbers by the alphabet, or as the sources are cited: citations and the list follow. */
export const setCitationOrderCmd = (order: CitationOrder): Command => (state) => {
  const was = deriveCitations(state.doc);
  if (was.order === order) return null;
  const { order: _, ...settings } = state.doc.citationSettings ?? { style: was.style };
  return tr([{ type: "setCitationSettings", settings: order === "cited" ? settings : { ...settings, order } }], state.selection, "command");
};

/** A command, and the style that the host wants in a document that has none yet. */
export const withStyle = (cmd: Command, style: CitationStyleId | undefined): Command => (state) => {
  if (!style) return cmd(state);
  const change = cmd({ ...state, doc: { ...state.doc, citationSettings: { style } } });
  return change && { ...change, ops: [{ type: "setCitationSettings", settings: { style } }, ...change.ops] };
};

/** The heading and the list: where the caret is if that is an empty paragraph, else after the
 *  paragraph it is in. In a table or a note it goes to the end of the document. */
export function insertBibliographyCmd(all = false): Command {
  return (state) => {
    const { doc } = state;
    const { stylesheet, heading, list } = newBibliography(doc, all, freshId);
    const ops: Op[] = stylesheet ? [{ type: "setStylesheet", stylesheet }] : [];
    const bi = state.selection ? doc.blocks.findIndex((b) => b.id === state.selection!.focus.blockId) : -1;
    const here = doc.blocks[bi];
    const empty = here?.kind === "paragraph" && textOfRuns(here.runs) === "" && !here.style.list;
    const index = here ? (empty ? bi : bi + 1) : doc.blocks.length;
    ops.push({ type: "insertBlock", index, block: heading }, { type: "insertBlock", index: index + 1, block: list });
    // The caret needs somewhere to go on writing. What follows the end of a section is in the next one.
    const ends = !empty && here?.kind === "paragraph" ? here.style.sectionBreak : undefined;
    const after = ends ? undefined : doc.blocks[index];
    if (after?.kind === "paragraph") return tr(ops, caret(after.id, 0), "command");
    const sheet = stylesheet ?? doc.stylesheet ?? defaultStylesheet();
    const plain = resolveStyle(sheet, sheet.defaultStyleId);
    const next: Paragraph = {
      kind: "paragraph", id: freshId(), revision: 0, runs: [{ text: "", style: { ...DEFAULT_CHAR_STYLE, ...plain.char } }],
      style: { ...DEFAULT_PARA_STYLE, ...plain.para, namedStyle: sheet.defaultStyleId, ...(ends ? { sectionBreak: ends } : {}) },
    };
    ops.push({ type: "insertBlock", index: index + 2, block: next }, ...splitBreakOps(here));
    return tr(ops, caret(next.id, 0), "command");
  };
}

export function setBibliographyCmd(blockId: string, all: boolean): Command {
  return (state) => {
    const list = bibliographiesIn(state.doc.blocks).find((b) => b.id === blockId);
    return list ? tr([{ type: "setCustomBlockData", blockId, data: { ...(all ? { all } : {}), ...((list.data as BibliographyData | undefined)?.locked ? { locked: true } : {}) } }], state.selection, "command") : null;
  };
}
