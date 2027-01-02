// Writes suggestions and comments the way Word does. The mirror of importReview.ts: the
// writer knows nothing of either, so
//
//  1. take what was removed from the structure back into the document, since in a Word file
//     it is still there, and put a bookmark around everything there is something to say about;
//  2. let the writer write that. It puts bookmarks at exact positions;
//  3. turn the bookmarks into w:ins, w:del, w:rPrChange and comments.
import { strFromU8, strToU8, unzipSync, zipSync, type Zippable } from "fflate";
import {
  applyEdit, applyOp, applyStylePatchToRuns, BAND_CONTAINERS, blockById, byParagraph, containerBlocks, containerOf, insertRunsInRuns, isFormField, isPageLayout, isParagraphLook, locateParagraph, newestFirst, paragraphAt, rangesOf, rebaseReview, replaceParagraphAt, resolveReferences, sliceRuns, soundDocument, soundReview, statesBefore, structuralRejectOps, textOfRuns, userDisplayName, struckText,
  type Block, type BookmarkRange, type CharStyle, type CommentThread, type DocPosition, type Document, type Op, type Paragraph, type ParaStyle, type ReviewLayer, type Suggestion, type TableRow, type UserInfo, type StruckText,
} from "@cw/shared";
import { CONTROL_OPENED, instructionOf, textControlAt } from "../../export/docx/documentXml";
import { leaveOutStyled } from "../../export/docx/writeDocx";
import { runExport as exportPlain, type CjkExportConfig } from "../../export/pipeline";
import type { ExportFormat, ExportResult, ExportWarning, ImageBytes } from "../../export/types";
import type { CustomFontPayload } from "../../fonts/customRegistry";
import { firstParagraph, inRow, prepareCompared, stand, type Compared } from "./compared";
// For headless use, next to the export: what can take long on a large document.
export { bakeSuggestions, documentText, generateTocIntoDoc } from "@cw/shared";
export { exportPage } from "../../export/pipeline";
import { lists, listsIn, withStories } from "./stories";
import { attrOf, child, elsOf, find, freePrefix, has, isEl, make, markName, parsePart, without, writePart, type XmlChild, type XmlEl } from "./xml";

/** Like the exporter's, and with `review` a .docx has it as tracked changes and comments. So
 *  it has what a comparison found, with `compared`. */
export async function runExport(
  model: Document, format: ExportFormat, images: ImageBytes = {}, fonts?: CustomFontPayload, cjk?: CjkExportConfig, layer?: ReviewLayer, compared?: Compared,
): Promise<ExportResult> {
  const [doc, review] = [soundDocument(model), layer && soundReview(layer)];
  if (format !== "docx" || (!compared && (!review || (review.suggestions.length === 0 && review.threads.length === 0)))) return exportPlain(doc, format, images, fonts, cjk);
  const warnings = new Map<string, ExportWarning>();
  const warn = (code: string, detail: string): void => void warnings.set(code, { code, detail, count: (warnings.get(code)?.count ?? 0) + 1 });
  const plan = compared ? prepareCompared(doc, compared, warn) : prepare(doc, review!, warn);
  const now = await exportPlain(plan.doc, format, images, fonts, cjk, plan.struck, true);
  // What formatting was before, as the writer would put it.
  const before = plan.before && (await exportPlain(plan.before, format, images, fonts, cjk, plan.struck, true)).bytes;
  return { bytes: rewrite(now.bytes, before, plan.marks, plan.prefix, warn), warnings: [...now.warnings, ...warnings.values()] };
}

/** "next…": about the paragraph after the one it is in, which is only there to hold it. */
type Kind = "ins" | "del" | "format" | "paraFormat" | "comment" | "joinIns" | "joinDel" | "rowIns" | "rowDel" | "tableIns" | "tableDel" | "nextIns" | "nextDel" | "columnIns" | "columnDel";
export interface Mark {
  kind: Kind;
  author: UserInfo;
  at: number;
  thread?: CommentThread;
  /** It went to, or came from, where the other mark with this name is. */
  move?: string;
}
export type Warn = (code: string, detail: string) => void;
export interface Plan {
  doc: Document;
  /** What formatting was, if any of it changed. */
  before: Document | undefined;
  marks: Mark[];
  prefix: string;
  struck?: StruckText | undefined;
}

// ---- 1. the document as Word would have it --------------------------------------------------

/** Pictures, text boxes and equations are a paragraph of their own in Word, which can come and go.
 *  Others can be anything, and so can what is around one in a content control or a field. */
const isOwnParagraph = (b: Block): boolean => (b.kind === "image" || b.kind === "shape" || b.kind === "equation") && !b.sdtPath?.length && !b.fieldId;
const inFrontOf = (blocks: Block[], id: string, extra: Block): Block[] =>
  blocks.flatMap((b): Block[] => {
    if (b.id === id) return [extra, b];
    if (b.kind !== "table") return [b];
    return [{ ...b, rows: b.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: inFrontOf(c.blocks, id, extra) })) })) }];
  });

/** Does it only say whether a paragraph begins a page or a column? */
const isStart = (op: Op): op is Extract<Op, { type: "setParaStyle" }> => {
  const names = op.type === "setParaStyle" ? [...Object.keys(op.patch), ...(op.unset ?? [])] : [];
  return names.length > 0 && names.every((k) => k === "pageBreakBefore" || k === "columnBreakBefore");
};
const withStyles = (doc: Document, styles: ReadonlyMap<string, ParaStyle>): Document =>
  [...styles].reduce((d, [id, style]) => {
    const at = locateParagraph(d, id);
    return at ? replaceParagraphAt(d, at, { ...paragraphAt(d, at), style }) : d;
  }, doc);
/** With another one in place of a paragraph, also of those in tables within tables, which edits don't reach. */
const withParagraphs = (doc: Document, others: ReadonlyMap<string, Paragraph>): Document => {
  const to = (blocks: Block[]): Block[] => blocks.map((b) => (b.kind === "table" ? { ...b, rows: b.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: to(c.blocks) })) })) } : others.get(b.id) ?? b));
  return withStories(doc, to);
};

/** What undoes a change of formatting. */
const formatBefore = (s: Suggestion): Partial<CharStyle> => ({ ...s.inverse, ...Object.fromEntries((s.inverseUnset ?? []).map((k) => [k, undefined])) });
const changesLink = (s: Suggestion): boolean => "link" in { ...s.patch, ...formatBefore(s) };
/** What is left of a stretch without others. */
const apart = (from: number, to: number, others: (readonly [number, number])[]): [number, number][] =>
  others.reduce<[number, number][]>((left, [a, b]) => left.flatMap(([x, y]): [number, number][] => (b <= x || a >= y ? [[x, y]] : ([[x, a], [b, y]] as [number, number][]).filter(([p, q]) => q > p))), to > from ? [[from, to]] : []);

/** Fields of whose text only a part changed. Where they say without the deleted text what they say
 *  now, as after an update in Word, they are written with both, as fields that nothing works out.
 *  Otherwise what they say now is written, and a change of a part can't be: those places are `unwritten`. */
function partlyChanged(doc: Document, review: ReviewLayer, paragraphs: readonly Paragraph[]): { fields: Document["fields"]; unwritten: Map<string, [number, number][]> } {
  const unwritten = new Map<string, [number, number][]>();
  const changes = changesByParagraph(review);
  let { fields } = doc;
  for (const p of paragraphs) {
    const here = changes.get(p.id);
    if (!here) continue;
    const places = new Map<string, [number, number]>();
    let at = 0;
    for (const { text, style: { fieldId: id } } of p.runs) {
      if (id !== undefined && doc.fields?.[id]?.spec) places.set(id, [places.get(id)?.[0] ?? at, at + text.length]);
      at += text.length;
    }
    for (const [id, [from, to]] of places) {
      if (!here.some((c) => c.from < to && c.to > from && (c.from > from || c.to < to))) continue;
      const def = doc.fields![id]!;
      const all = textOfRuns(p.runs);
      const left = apart(from, to, here.filter((c) => c.gone).map((c) => [c.from, c.to] as const)).map(([a, b]) => all.slice(a, b)).join("");
      // What page something is on isn't known yet, and a token stands for a number.
      const later = def.spec!.type === "PAGEREF" || def.spec!.type === "CITATION" || all.slice(from, to).includes("{");
      if (later || left !== (resolveReferences(doc, struckText(review)).shown.get(id) ?? left)) {
        unwritten.set(p.id, [...(unwritten.get(p.id) ?? []), [from, to]]);
        continue;
      }
      const { spec: _, ...kept } = def;
      fields = { ...fields, [id]: { ...kept, instruction: instructionOf(def) } };
    }
  }
  return { fields, unwritten };
}
function changesByParagraph(review: ReviewLayer): Map<string, { from: number; to: number; gone: boolean }[]> {
  const out = new Map<string, { from: number; to: number; gone: boolean }[]>();
  for (const s of review.suggestions) {
    if (s.kind !== "structural") for (const { start, end } of rangesOf(s)) out.set(start.blockId, [...(out.get(start.blockId) ?? []), { from: start.offset, to: end.blockId === start.blockId ? end.offset : Infinity, gone: s.kind === "delete" }]);
  }
  return out;
}

interface Place { mark: Mark; blockId: string; from: number; to: number }
/** Changes as they can be written, with `unwritten` fields: one comes or goes only as a whole. It does
 *  so with a change that is about all of it. Where several together are, as when somebody deletes a
 *  sentence of which a part was deleted before, it goes with the last of them, and comes with the first. */
function aboutWholeFields(places: Place[], unwritten: ReadonlyMap<string, [number, number][]>, lost: () => void): Place[] {
  let out = places;
  for (const [blockId, fields] of unwritten) {
    for (const [a, b] of fields) {
      const partly = out.filter((x) => x.blockId === blockId && x.from < b && x.to > a && (x.from > a || x.to < b));
      if (partly.length === 0) continue;
      lost();
      const all = new Set<Place>();
      for (const kind of ["ins", "del"] as const) {
        const about = out.filter((x) => x.blockId === blockId && x.mark.kind === kind && x.from < b && x.to > a);
        if (about.some((x) => !partly.includes(x)) || apart(a, b, about.map((x) => [x.from, x.to] as const)).length > 0) continue;
        const inTime = about.sort((x, y) => x.mark.at - y.mark.at);
        all.add(inTime.at(kind === "ins" ? 0 : -1)!);
      }
      out = out.flatMap((x) =>
        all.has(x) ? [{ ...x, from: Math.min(x.from, a), to: Math.max(x.to, b) }] : partly.includes(x) ? apart(x.from, x.to, [[a, b]]).map(([from, to]) => ({ ...x, from, to })) : [x]);
    }
  }
  return out;
}

type Notes = Pick<Document, "footnotes" | "endnotes">;
/** A paragraph that looks like another. What it ends and how it begins isn't in its w:pPr alone. */
function lookingLike(own: ParaStyle, other: ParaStyle): ParaStyle {
  const { sectionBreak: _end, columnBreakBefore: _start, ...look } = other;
  return { ...look, ...(own.sectionBreak ? { sectionBreak: own.sectionBreak } : {}), ...(own.columnBreakBefore ? { columnBreakBefore: true } : {}) };
}
const sameLook = (a: ParaStyle, b: ParaStyle): boolean =>
  [...new Set([...Object.keys(a), ...Object.keys(b)])].every((k) => JSON.stringify(a[k as keyof ParaStyle]) === JSON.stringify(b[k as keyof ParaStyle]));

/** A block with other ids, what each of its own became, and its notes: Word can't open a file
 *  in which two places have the same note. */
function withOtherIds(b: Block, doc: Document, other: () => string): { block: Block; ids: Map<string, string>; notes: Notes } {
  const ids = new Map<string, string>();
  const notes: Notes = { ...(doc.footnotes ? { footnotes: { ...doc.footnotes } } : {}), ...(doc.endnotes ? { endnotes: { ...doc.endnotes } } : {}) };
  const note = (kind: "footnotes" | "endnotes", id: string | undefined): string | undefined => {
    const content = id === undefined ? undefined : notes[kind]?.[id];
    if (!content) return id;
    const to = other();
    notes[kind]![to] = content.map((p) => copy(p) as Paragraph);
    return to;
  };
  const copy = (x: Block): Block => {
    const id = other();
    ids.set(x.id, id);
    if (x.kind === "paragraph" && x.runs.some((r) => r.style.footnoteRef ?? r.style.endnoteRef)) {
      const runs = x.runs.map((r) => {
        const [footnoteRef, endnoteRef] = [note("footnotes", r.style.footnoteRef), note("endnotes", r.style.endnoteRef)];
        return { ...r, style: { ...r.style, ...(footnoteRef ? { footnoteRef } : {}), ...(endnoteRef ? { endnoteRef } : {}) } };
      });
      return { ...x, id, runs };
    }
    if (x.kind === "table") return { ...x, id, rows: x.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: c.blocks.map(copy) })) })) };
    if (x.kind === "shape" && x.text) return { ...x, id, text: { ...x.text, blocks: x.text.blocks.map((p) => copy(p) as Paragraph) } };
    return { ...x, id };
  };
  return { block: copy(b), ids, notes };
}

/** A suggestion or thread with its places moved by `to`. */
function placed<T extends { anchor: BookmarkRange; parts?: BookmarkRange[] }>(x: T, to: (r: BookmarkRange) => BookmarkRange): T {
  return { ...x, anchor: to(x.anchor), ...(x.parts ? { parts: x.parts.map(to) } : {}) };
}
const paragraphIdsIn = (b: Block): string[] => (b.kind === "paragraph" ? [b.id] : b.kind === "table" ? b.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks.flatMap(paragraphIdsIn))) : []);

function prepare(shown: Document, given: ReviewLayer, warn: Warn): Plan {
  let doc = shown;
  let review = byParagraph(shown, given);
  /** How it was before each change: there others don't stand in between, as they do here. */
  const states = statesBefore(shown, review);
  const names = Object.keys(doc.bookmarks ?? {});
  const prefix = freePrefix((p) => names.some((n) => n.startsWith(p)));
  const marks: Mark[] = [];
  const spots: { mark: Mark; blockId: string; whole?: boolean; textOnly?: boolean }[] = [];
  /** What was divided since from which paragraph. */
  const halves = new Map<string, string[]>();
  const halvesOf = (id: string): string[] => (halves.get(id) ?? []).flatMap((half) => [half, ...halvesOf(half)]);
  /** The mark of a paragraph is at its end: divide it, and the second half has the mark. What was
   *  divided from it stood behind that end, and is the second half's too. */
  const follow = (before: Document, mapPosition: (p: DocPosition) => DocPosition): void => {
    const endNow = (blockId: string): string => {
      const block = blockById(before, blockId);
      return block ? mapPosition({ blockId, offset: textOfRuns(block.runs).length }).blockId : blockId;
    };
    for (const [id, those] of [...halves]) if (endNow(id) !== id) (halves.delete(id), halves.set(endNow(id), those));
    for (const s of [...spots]) {
      const blockId = s.mark.kind.startsWith("join") ? endNow(s.blockId) : s.blockId;
      if (blockId === s.blockId) continue;
      if (s.textOnly) spots.push({ ...s, blockId });
      else {
        if (s.whole) spots.push({ ...s, textOnly: true });
        s.blockId = blockId;
      }
    }
  };
  /** A block that was moved is in the document at both places. The one at the new place gets
   *  other ids, with all that is said about it, since what is older is about the old place. */
  let copies = 0;
  const rename = (id: string): string | undefined => {
    const found = containerOf(doc, id);
    if (!found) return undefined;
    const { block, ids, notes } = withOtherIds(containerBlocks(doc, found.where)[found.index]!, doc, () => `${prefix}copy${copies++}`);
    const there = (p: DocPosition): DocPosition => (ids.has(p.blockId) ? { ...p, blockId: ids.get(p.blockId)! } : p);
    const range = <T extends { start: DocPosition; end: DocPosition }>(r: T): T => ({ ...r, start: there(r.start), end: there(r.end) });
    doc = {
      ...withStories(doc, (blocks) => blocks.map((b) => (b.id === id ? block : b))),
      ...notes,
      ...(doc.bookmarks ? { bookmarks: Object.fromEntries(Object.entries(doc.bookmarks).map(([name, r]) => [name, range(r)])) } : {}),
    };
    // What was done to the structure before is about the old place, see putBack().
    review = { ...review, suggestions: review.suggestions.map((s) => (s.kind === "structural" ? s : placed(s, range))), threads: review.threads.map((t) => placed(t, range)) };
    for (const s of spots) s.blockId = ids.get(s.blockId) ?? s.blockId;
    for (const [from, to] of ids) if (looked.has(from)) (looked.set(to, looked.get(from)!), looked.delete(from));
    if (passed.delete(id)) passed.add(ids.get(id)!);
    return ids.get(id);
  };
  let older = 0;
  /** Put a removed block back where it was, as it was then. False if nobody knows where. */
  const putBack = (s: Suggestion, id: string): boolean => {
    let then = states.get(s.id);
    const found = then && containerOf(then.doc, id);
    if (!then || !found) return false;
    const [{ where, index }, there] = [found, containerBlocks(then.doc, found.where)];
    const now = rename(id);
    const came = spots.find((x) => x.blockId === now && x.whole && x.mark.kind === "joinIns");
    if (came) moves.set(id, came);
    const own = new Set(paragraphIdsIn(there[index]!));
    const here = (r: BookmarkRange): boolean => own.has(r.start.blockId);
    // What was written in it since is only at the new place.
    const since = (o: Suggestion): boolean => now !== undefined && o.createdAt > s.createdAt;
    for (const { id: later } of then.review.suggestions.filter((o) => o.kind === "insert" && since(o) && rangesOf(o).some(here))) {
      for (const { start, end } of [...rangesOf(then.review.suggestions.find((o) => o.id === later)!)].filter(here).reverse()) {
        const next = applyOp(then.doc, { type: "deleteRange", blockId: start.blockId, start: start.offset, end: end.offset });
        then = { doc: next.doc, review: rebaseReview(then.review, next.mapPosition) };
      }
    }
    const [was, blocks] = [containerBlocks(then.doc, where), containerBlocks(doc, where)];
    const next = was.slice(index + 1).map((b) => blocks.findIndex((x) => x.id === b.id)).find((i) => i >= 0);
    doc = applyOp(doc, { type: "insertBlock", index: next ?? blocks.length, block: was[index]!, where }).doc;
    const places = new Map(then.review.suggestions.filter((o) => o.kind === "structural" && here(o.anchor)).map((o) => [o.id, o.anchor]));
    // The rest is at both places, as the text is.
    const again = now === undefined ? [] : then.review.suggestions.flatMap((o): Suggestion[] => {
      const [first, ...others] = o.kind === "structural" || (o.kind === "delete" && since(o)) ? [] : rangesOf(o).filter(here);
      if (!first) return [];
      const { parts: _parts, ...rest } = o;
      return [{ ...rest, id: `${prefix}older${older++}`, anchor: { start: first.start, end: (others.at(-1) ?? first).end }, ...(others.length > 0 ? { parts: [first, ...others] } : {}) }];
    });
    review = { ...review, suggestions: [...review.suggestions.map((o) => (places.has(o.id) ? { ...o, anchor: places.get(o.id)! } : o)), ...again] };
    return true;
  };
  /** How paragraphs looked before, where that was another way. */
  const looked = new Map<string, ParaStyle>();
  /** How the paragraph looks that comes of joining this one with the next: once its end has gone,
   *  or if its end never came. Otherwise it looks like the first. */
  const joinedLook: Record<"Ins" | "Del", Map<string, ParaStyle>> = { Ins: new Map(), Del: new Map() };
  const noteJoinedLook = (s: Suggestion): void => {
    const { op, blockId } = s.structural!;
    const block = op.type === "setParaStyle" && s.groupId ? blockById(doc, blockId) : undefined;
    if (!block) return;
    for (const { structural: o } of review.suggestions.filter((x) => x.groupId === s.groupId)) {
      if (o?.op.type === "mergeParagraphs" && o.op.firstBlockId === blockId) joinedLook.Del.set(blockId, block.style);
      if (o?.op.type === "splitParagraph" && o.op.at.blockId === blockId) joinedLook.Ins.set(blockId, blockById(structuralRejectOps(doc, s).reduce((d, back) => applyOp(d, back).doc, doc), blockId)!.style);
    }
  };
  const noteLook = (blockId: string, { author, at }: Pick<Mark, "author" | "at">): void => {
    if (!spots.some((x) => x.blockId === blockId && x.mark.kind === "paraFormat")) spots.push({ mark: { kind: "paraFormat", author, at }, blockId });
  };
  /** How a paragraph looks, and in Word whether it begins a page is part of that. */
  const lookOf = (s: Suggestion): boolean => {
    const { op, blockId } = s.structural!;
    // With a paragraph that was divided or joined, its look is undone with that.
    const alone = !s.groupId || !(undoneWith.has(s.groupId) || divides.has(s.groupId));
    const block = isStart(op) || (isParagraphLook(s) && alone) ? blockById(doc, blockId) : undefined;
    if (!block) return false;
    const was: Document = { ...doc, blocks: [{ ...block, style: looked.get(block.id) ?? block.style }] };
    const back = structuralRejectOps(was, s).reduce((d, o) => applyOp(d, o).doc, was);
    const old = blockById(back, block.id)!.style;
    const by = { author: s.author, at: s.createdAt };
    // To begin a column is a character in Word.
    const [had, has] = [old.columnBreakBefore === true, (looked.get(block.id) ?? block.style).columnBreakBefore === true];
    if (had !== has) {
      spots.push({ mark: { kind: has ? "columnIns" : "columnDel", ...by }, blockId: block.id });
      if (had) doc = withStyles(doc, new Map([[block.id, { ...block.style, columnBreakBefore: true }]]));
    }
    looked.set(block.id, lookingLike({ ...old, columnBreakBefore: had || has }, old));
    if (!sameLook(lookingLike(block.style, old), block.style)) noteLook(block.id, by);
    return true;
  };
  /** What says that a paragraph came, for those that were moved, by what they are called. */
  const moves = new Map<string, (typeof spots)[number]>();
  /** Added and taken out again by the same person: that never was in the document for others. */
  const passing = new Set<string>();
  /** It is put back all the same until the end, since others count their places with it. */
  const passed = new Set<string>();
  const cameWhole = (b: Block): boolean => {
    const id = b.kind === "table" ? firstParagraph(b)?.id : b.id;
    return spots.some((s) => s.blockId === id && (s.mark.kind === "tableIns" || s.mark.kind === "nextIns" || (s.mark.kind === "joinIns" && !!s.whole)));
  };
  const unsupported = (): void => warn("review-structure", "Some tracked changes of the structure can't be shown in Word, and were left as accepted.");

  // Newest first, as when rejecting them.
  const structural = newestFirst(review.suggestions);
  const removes = (s: Suggestion): boolean => ["mergeParagraphs", "removeBlock", "removeTableRow"].includes(s.structural!.op.type) || (s.structural!.op.type === "setTableStructure" && s.structural!.op.change?.row?.back === false);
  /** Groups that remove something, and what in them is about paragraphs that were divided after that. */
  const undoneWith = new Set(structural.filter(removes).flatMap((s) => (s.groupId ? [s.groupId] : [])));
  const afterDivision = new Set(structural.filter((s, i) => {
    const before = structural.slice(i + 1).find((o) => o.groupId === s.groupId && (removes(o) || o.structural!.op.type === "splitParagraph"));
    return s.groupId !== undefined && before?.structural!.op.type === "splitParagraph";
  }).map((s) => s.id));
  const undone = (s: Suggestion): boolean => !!s.groupId && undoneWith.has(s.groupId) && !afterDivision.has(s.id);
  const divides = new Set(structural.flatMap((s) => (s.structural!.op.type === "splitParagraph" && s.groupId ? [s.groupId] : [])));
  for (const { id } of structural) {
    let s = review.suggestions.find((x) => x.id === id);
    if (!s) continue;
    // What was divided stays so here, so the place of a join is where it is in the text now.
    if (s.structural!.seam && s.structural!.inverse.type === "splitParagraph") s = { ...s, structural: { ...s.structural!, inverse: { ...s.structural!.inverse, at: s.anchor.start } } };
    const { op, inverse } = s.structural!;
    const spot = (kind: Kind, blockId: string | undefined, whole = false): void => {
      if (blockId === undefined) return unsupported();
      spots.push({ mark: { kind, author: s.author, at: s.createdAt }, blockId, ...(whole ? { whole } : {}) });
    };
    if (passing.has(s.id) || lookOf(s)) continue;
    noteJoinedLook(s);
    if (op.type === "removeBlock") {
      const before = structural.slice(structural.findIndex((o) => o.id === id) + 1);
      const added = before.find((o) => o.structural!.op.type === "insertBlock" && o.structural!.op.block.id === op.blockId);
      if (added?.author.id === s.author.id) {
        passing.add(added.id);
        if (!putBack(s, op.blockId)) { unsupported(); continue; }
        passed.add(op.blockId); // by this name others find their places
        spot("joinDel", op.blockId, true); // what was joined with it there went with it
        continue;
      }
    }
    // How a paragraph and its section looked before it was joined with the next is undone with that.
    if (removes(s) || ((op.type === "setParaStyle" || op.type === "setSectionProps") && undone(s))) {
      const gone = op.type === "removeBlock" && inverse.type === "insertBlock" ? inverse.block : undefined;
      // Back in the document without a mark, it would be there for good.
      if (gone && !firstParagraph(gone) && !isOwnParagraph(gone)) { unsupported(); continue; }
      try {
        for (const back of op.type === "removeBlock" && putBack(s, op.blockId) ? [] : structuralRejectOps(doc, s)) {
          const next = applyEdit(doc, back); // the document's bookmarks go along
          follow(doc, next.mapPosition);
          doc = next.doc;
          review = rebaseReview(review, next.mapPosition);
        }
      } catch {
        unsupported();
        continue;
      }
    }
    if (op.type === "mergeParagraphs" && inverse.type === "splitParagraph") spot("joinDel", inverse.at.blockId);
    else if (op.type === "splitParagraph") {
      const list = [...lists(doc)].find((l) => l.some((b) => b.id === op.newBlockId));
      // What stands between the halves came later, and brought an end of its own.
      let at = list ? list.findIndex((b) => b.id === op.newBlockId) - 1 : -1;
      while (at >= 0 && (cameWhole(list![at]!) || (passed.has(list![at]!.id) && list![at]!.id !== op.at.blockId))) at--;
      const first = list?.[at];
      const half = first?.kind === "paragraph" ? first.id : undefined;
      if (half !== undefined && passed.has(half)) { spot("joinIns", op.newBlockId, true); continue; }
      spot("joinIns", half);
      if (half !== undefined) halves.set(half, [...(halves.get(half) ?? []), op.newBlockId]);
    } else if ((op.type === "removeBlock" && inverse.type === "insertBlock") || op.type === "insertBlock") {
      const [block, came] = op.type === "insertBlock" ? [op.block, true] : [(inverse as Extract<typeof inverse, { type: "insertBlock" }>).block, false];
      if (block.kind === "paragraph") {
        for (const id of [block.id, ...(came ? halvesOf(block.id) : [])]) spot(came ? "joinIns" : "joinDel", id, true);
        const to = came ? undefined : moves.get(block.id);
        const [here, there] = [block.id, to?.blockId ?? ""].map((id) => blockById(doc, id));

        if (to && here && there) spots.at(-1)!.mark.move = to.mark.move = `${prefix}move${copies}`;
      }
      else if (block.kind === "table") spot(came ? "tableIns" : "tableDel", firstParagraph(block)?.id);
      else if (isOwnParagraph(block)) spot(came ? "nextIns" : "nextDel", block.id);
      else unsupported();
    } else if (op.type === "insertTableRow") spot("rowIns", inRow(op.row)?.id);
    else if (op.type === "removeTableRow" && inverse.type === "insertTableRow") spot("rowDel", inRow(inverse.row)?.id);
    else if (op.type === "setTableStructure" && inverse.type === "setTableStructure" && op.change?.row) {
      const { index, back } = op.change.row;
      spot(back ? "rowIns" : "rowDel", inRow((back ? op : inverse).rows[index])?.id);
    }
    // That the first half no longer ends the section follows from the division.
    else if (op.type !== "setParaStyle" || (isPageLayout(s) && !undone(s) && !(s.groupId && divides.has(s.groupId) && Object.keys(op.patch).length === 0))) unsupported();
  }

  for (const id of passed) doc = applyOp(doc, { type: "removeBlock", blockId: id }).doc;
  review = { ...review, suggestions: review.suggestions.filter((s) => !passed.has(s.anchor.start.blockId)) };
  spots.splice(0, spots.length, ...spots.filter((s) => !passed.has(s.blockId)));

  // For Word a merged cell is a part of the row it begins in, and goes with that.
  const rowGone = (row: TableRow | undefined): boolean => !!row && spots.some((s) => s.mark.kind === "rowDel" && row.cells.some((c) => c.blocks.some((b) => firstParagraph(b)?.id === s.blockId)));
  for (const table of [...lists(doc)].flat()) {
    if (table.kind !== "table") continue;
    const cut = table.rows.some((row, i) => rowGone(row) && row.cells.some((c) => c.blocks.some((b) => b.kind !== "paragraph" || textOfRuns(b.runs) !== "") && table.rows.slice(i + 1, i + (c.rowSpan ?? 1)).some((below) => !rowGone(below))));
    if (cut) warn("review-merged-cells", "Where a deleted table row has the beginning of a cell that is merged over more rows, accepting that in Word deletes the text of the cell, too.");
  }

  type Side = "Ins" | "Del";
  /** What says that a block and its end came or went. */
  const goneIn = (b: Block, side: Side): typeof spots => {
    const [id, kind] = b.kind === "paragraph" ? [b.id, "join"] : b.kind === "table" ? [firstParagraph(b)?.id, "table"] : [b.id, "next"];
    return spots.filter((s) => s.blockId === id && !s.textOnly && s.mark.kind === kind + side);
  };
  // After a table at the end Word needs a paragraph. It comes and goes with the table.
  for (const where of ["body", ...BAND_CONTAINERS] as const) {
    const blocks = containerBlocks(doc, where);
    const end = blocks.at(-1);
    const withEnd = end?.kind === "table" ? (["Ins", "Del"] as const).flatMap((side) => goneIn(end, side).slice(0, 1).map(({ mark }): Mark => ({ kind: `join${side}`, author: mark.author, at: mark.at }))) : [];
    if (withEnd.length === 0) continue;
    const id = `${prefix}end${where === "body" ? "" : where}`;
    doc = applyOp(doc, { type: "insertBlock", index: blocks.length, block: stand(id), where }).doc;
    for (const mark of withEnd) spots.push({ mark, blockId: id, whole: true });
  }
  for (const list of lists(doc)) {
    // Word can't do without the last paragraph. When that came or went, it is the end of what stays before it that did.
    const last = list.at(-1);
    if (!last) continue; // a cell of a deleted table can be malformed
    for (const side of last.kind === "paragraph" ? (["Ins", "Del"] as const) : []) {
      const ends = goneIn(last, side);
      if (ends.length === 0) continue;
      let kept = list.length - 1;
      // Its text can have gone with one change and its end with another.
      const wholly = (b: Block): boolean => goneIn(b, side).some((s) => s.whole || !s.mark.kind.startsWith("join") || spots.some((x) => x.textOnly && x.blockId === b.id && x.mark.kind === s.mark.kind));
      while (kept >= 0 && wholly(list[kept]!)) kept--;
      const keeper = list[kept];
      if (list.slice(kept + 1).some((b) => b.kind === "paragraph" && b.style.sectionBreak)) continue;
      // A section that is still there keeps its last paragraph, and the next one its own. That one
      // stays in Word, empty, and is not to begin a page then.
      if (keeper?.kind !== "paragraph" || (keeper.style.sectionBreak && (side === "Ins" || blockById(shown, keeper.id)?.style.sectionBreak))) {
        const now = (last as Paragraph).style;
        const was = looked.get(last.id) ?? now;
        const { pageBreakBefore, ...empty } = side === "Ins" ? was : now;
        if (!pageBreakBefore) continue;
        if (side === "Del") doc = withStyles(doc, new Map([[last.id, empty]]));
        looked.set(last.id, side === "Ins" ? empty : was);
        noteLook(last.id, ends[0]!.mark);
        continue;
      }
      const joined = goneIn(keeper, side).length > 0; // then it goes on into the last one already
      for (const s of ends) {
        spots.push({ ...s, textOnly: true });
        if (joined) spots.splice(spots.indexOf(s), 1);
        else {
          delete s.whole;
          s.blockId = keeper.id;
        }
      }
    }
    // Of paragraphs that become one, Word keeps how the last looks, and we how the first does.
    for (const side of ["Ins", "Del"] as const) {
      let by: Mark | undefined;
      let look: ParaStyle | undefined;
      for (const b of list) {
        const gone = goneIn(b, side);
        if (gone.length > 0) {
          by ??= gone[0]!.mark;
          if (b.kind === "paragraph" && !gone.some((s) => s.whole)) look ??= joinedLook[side].get(b.id) ?? (side === "Ins" ? (looked.get(b.id) ?? b.style) : b.style);
          continue;
        }
        if (b.kind === "paragraph" && by && look) {
          const now = blockById(doc, b.id) as Paragraph;
          const [is, was] = [now.style, looked.get(b.id) ?? now.style];
          const [next, old] = side === "Ins" ? [is, lookingLike(was, look)] : [lookingLike(is, look), was];
          if (!sameLook(next, is)) doc = withStyles(doc, new Map([[b.id, next]]));
          looked.set(b.id, old);
          if (!sameLook(next, old)) noteLook(b.id, by);
        }
        [by, look] = [undefined, undefined];
      }
    }
  }
  // The break in front of a paragraph that came or went is no part of its text.
  for (const s of spots.filter((x) => x.whole && !x.textOnly)) {
    const kind = s.mark.kind === "joinIns" ? "columnIns" : "columnDel";
    if (blockById(doc, s.blockId)?.style.columnBreakBefore && !spots.some((o) => o.blockId === s.blockId && o.mark.kind === kind)) spots.push({ mark: { kind, author: s.mark.author, at: s.mark.at }, blockId: s.blockId });
  }
  // Refuse a move in Word, and what is at the new place goes back, with all that was done to it there.
  // What was moved on from there by somebody else would stay at the place in between, what was
  // written in it at the old one, and with another style its text would keep the new look.
  const edited = new Set(review.suggestions.filter((s) => s.kind === "insert" || s.kind === "delete" || (s.kind === "format" && changesLink(s))).flatMap((s) => rangesOf(s).map((r) => r.start.blockId)));
  for (const name of new Set(spots.flatMap((s) => s.mark.move ?? []))) {
    const places = spots.filter((s) => s.mark.move === name);
    const [here, there] = places.map((s) => (s.whole && !s.textOnly ? blockById(doc, s.blockId) : undefined));
    const more = [here, there].some((b) => b && (edited.has(b.id) || (b.kind === "paragraph" && looked.has(b.id) && looked.get(b.id)!.namedStyle !== b.style.namedStyle) || (goneIn(b, "Ins").length > 0 && goneIn(b, "Del").length > 0)));
    if (places.length !== 2 || !here || !there || more || textOfRuns(here.runs) !== textOfRuns(there.runs)) for (const s of places) delete s.mark.move;
  }

  // The writer has no bookmarks at a picture, so one stands in front of it.
  for (const [i, s] of spots.entries()) {
    if (!s.mark.kind.startsWith("next")) continue;
    const id = `${prefix}next${i}`;
    doc = withStories(doc, (blocks) => inFrontOf(blocks, s.blockId, stand(id)));
    s.blockId = id;
  }

  // Word can't track what a link leads to, and to track the field around the text would lose the
  // text when that is refused. So the text is there twice: as it was, deleted, and as it is, added.
  const asText = new Set<string>();
  const twice: { mark: Mark; blockId: string; from: number; to: number }[] = [];
  const inControl = (p: Paragraph): boolean => p.runs.some((r) => r.style.sdtPath?.some((id) => !isFormField(doc.sdts?.[id])));
  for (const s of review.suggestions.filter((x) => x.kind === "format" && changesLink(x))) {
    const all = [...lists(doc)].flat().filter((b): b is Paragraph => b.kind === "paragraph");
    const piecesOf = (id: string): { p: Paragraph; from: number; to: number }[] => {
      return rangesOf(review.suggestions.find((x) => x.id === id)!).flatMap(({ start, end }) => all.filter((p) => p.id === start.blockId).map((p) => ({ p, from: start.offset, to: end.offset })));
    };
    const within = (kind: Suggestion["kind"], p: Paragraph): { x: Suggestion; from: number; to: number }[] =>
      review.suggestions.filter((x) => x.kind === kind).flatMap((x) => piecesOf(x.id).filter((q) => q.p === p).map(({ from, to }) => ({ x, from, to })));
    const pieces = piecesOf(s.id);
    if (pieces.length === 0 || pieces.some(({ p }) => inControl(p))) continue; // said below
    asText.add(s.id);
    // Last first, so that places stay. What was added with the text has no older form.
    for (const { p, from, to } of pieces.reverse()) {
      const formats = within("format", p).sort((q, r) => r.x.createdAt - q.x.createdAt);
      for (const [a, b] of apart(from, to, within("insert", p).map((q) => [q.from, q.to] as const)).reverse()) {
        const now = sliceRuns(blockById(doc, p.id)!.runs, a, b);
        if (now.some((r) => r.style.footnoteRef ?? r.style.endnoteRef)) {
          warn("review-links", "Changed links over a footnote can't be shown in Word, and were left as accepted.");
          continue;
        }
        const old = formats.reduce((runs, q) => (q.to > a && q.from < b ? applyStylePatchToRuns(runs, Math.max(q.from, a) - a, Math.min(q.to, b) - a, formatBefore(q.x)) : runs), now);
        const length = b - a;
        const further = (at: DocPosition, stays: boolean): DocPosition => (at.blockId === p.id && (at.offset > a || (at.offset === a && !stays)) ? { ...at, offset: at.offset + length } : at);
        const range = <T extends { start: DocPosition; end: DocPosition }>(r: T, whole: boolean): T => ({ ...r, start: further(r.start, whole), end: further(r.end, whole || r.end.blockId !== r.start.blockId || r.end.offset > r.start.offset) });
        doc = applyOp(doc, { type: "setRuns", blockId: p.id, runs: insertRunsInRuns(blockById(doc, p.id)!.runs, a, old) }).doc;
        if (doc.bookmarks) doc = { ...doc, bookmarks: Object.fromEntries(Object.entries(doc.bookmarks).map(([name, r]) => [name, range(r, true)])) };
        review = { ...review, suggestions: review.suggestions.map((x) => placed(x, (r) => range(r, false))), threads: review.threads.map((t) => placed(t, (r) => range(r, true))) };
        for (const t of twice) if (t.blockId === p.id && t.from >= a) (t.from += length, t.to += length);
        const by = { author: s.author, at: s.createdAt };
        twice.push({ mark: { kind: "del", ...by }, blockId: p.id, from: a, to: b }, { mark: { kind: "ins", ...by }, blockId: p.id, from: b, to: b + length });
      }
    }
  }

  const paragraphsOf = (all: Iterable<Block[]>): Map<string, Paragraph> => new Map([...all].flat().flatMap((b) => (b.kind === "paragraph" ? [[b.id, b] as const] : [])));
  const [paragraphs, inBody] = [paragraphsOf(lists(doc)), paragraphsOf(listsIn(doc.blocks))];
  const lengthOf = (id: string): number => textOfRuns(paragraphs.get(id)!.runs).length;
  const bookmarks: Record<string, BookmarkRange> = { ...doc.bookmarks };
  const put = (mark: Mark, start: DocPosition, end: DocPosition): void => void (bookmarks[markName(prefix, marks.push(mark) - 1, mark.kind)] = { start, end });
  const places: Place[] = [];
  for (const { mark, blockId, whole, textOnly } of spots) {
    if (!paragraphs.has(blockId)) { unsupported(); continue; }
    if (!textOnly) places.push({ mark, blockId, from: 0, to: 0 });
    // Of the text in it that was added or deleted by somebody else or before, that is said below.
    const came = mark.kind === "joinIns";
    const theirs = whole ? review.suggestions.filter((s) => s.kind === (came ? "insert" : "delete") && (s.author.id !== mark.author.id || s.createdAt !== mark.at)).flatMap(rangesOf).filter((r) => r.start.blockId === blockId && r.end.blockId === blockId) : [];
    if (whole) for (const [a, b] of apart(0, lengthOf(blockId), theirs.map((r) => [r.start.offset, r.end.offset] as const))) places.push({ mark: { ...mark, kind: came ? "ins" : "del" }, blockId, from: a, to: b });
  }

  places.push(...twice);

  // A change can be in several paragraphs, once somebody divided the one it was in.
  const inOrder = [...paragraphs.values()];
  const placeOf = new Map(inOrder.map((p, i) => [p.id, i]));
  const stretches = ({ start, end }: { start: DocPosition; end: DocPosition }): { p: Paragraph; from: number; to: number }[] | undefined => {
    const [i, j] = [placeOf.get(start.blockId), placeOf.get(end.blockId)];
    if (i === undefined || j === undefined) return undefined;
    return inOrder.slice(i, j + 1).map((p, k) => ({ p, from: k === 0 ? start.offset : 0, to: i + k === j ? end.offset : lengthOf(p.id) })).filter((x) => x.to > x.from);
  };

  /** What was deleted where that can't be tracked: it is taken out, as the warnings say. */
  const deleted: { blockId: string; from: number; to: number }[] = [];
  const withoutDeleted = (d: Document): { doc: Document; left: ReviewLayer } => {
    let left = review;
    // Somebody may have deleted a word and then the sentence around it: each letter goes once.
    const united: typeof deleted = [];
    for (const x of [...deleted].sort((a, b) => (a.blockId === b.blockId ? a.from - b.from : a.blockId < b.blockId ? -1 : 1))) {
      const last = united.at(-1);
      if (last?.blockId === x.blockId && x.from <= last.to) last.to = Math.max(last.to, x.to);
      else united.push({ ...x });
    }
    // Last first, so that places stay.
    for (const { blockId, from, to } of united.reverse()) {
      if (to <= from) continue;
      const near = locateParagraph(d, blockId) !== null;
      const next = applyEdit(near ? d : { ...d, blocks: [blockById(d, blockId)!] }, { type: "deleteRange", blockId, start: from, end: to });
      d = near ? next.doc : { ...withParagraphs(d, new Map([[blockId, next.doc.blocks[0] as Paragraph]])), bookmarks: next.doc.bookmarks ?? {} };
      left = rebaseReview(left, next.mapPosition);
    }
    return { doc: d, left };
  };
  const { fields, unwritten } = partlyChanged(doc, review, [...paragraphs.values()].filter((p) => !inControl(p)));
  if (fields !== doc.fields) doc = { ...doc, fields: fields! };
  const earlier: [blockId: string, from: number, to: number, look: ReturnType<typeof formatBefore>][] = [];
  for (const s of review.suggestions) {
    if (s.kind === "structural" || asText.has(s.id)) continue;
    for (const { p, from, to } of rangesOf(s).flatMap((r) => stretches(r) ?? [])) { // the text of others is gone
      // The writer can't place a mark inside a content control.
      if (inControl(p)) {
        if (s.kind === "delete") deleted.push({ blockId: p.id, from, to });
        warn("review-in-controls", "Tracked changes in paragraphs with content controls can't be written for Word yet, and were saved as accepted.");
        continue;
      }
      const kind = ({ insert: "ins", delete: "del", format: "format" } as const)[s.kind];
      places.push({ mark: { kind, author: s.author, at: s.createdAt }, blockId: p.id, from, to });
      if (kind !== "format") continue;
      earlier.push([p.id, from, to, formatBefore(s)]);
    }
  }
  const inFields = (): void => warn("review-in-fields", "Tracked changes of a part of what some fields say, such as a new page number, can't be written for Word, and were saved as accepted.");
  for (const { mark, blockId, from, to } of aboutWholeFields(places, unwritten, inFields)) put(mark, { blockId, offset: from }, { blockId, offset: to });
  // The last change is taken back first, as the look before it is what the one before had made.
  let before = looked.size > 0 ? withStyles(doc, looked) : undefined;
  const were = new Map<string, Paragraph>();
  for (const [id, from, to, look] of earlier.reverse()) {
    const p = were.get(id) ?? blockById(before ?? doc, id)!;
    were.set(id, { ...p, runs: applyStylePatchToRuns(p.runs, from, to, look) });
  }
  if (were.size > 0) before = withParagraphs(before ?? doc, were);
  const controls = Object.fromEntries(Object.entries(doc.sdts ?? {}).filter(([, props]) => !isFormField(props)));
  for (const thread of review.threads) {
    if (thread.comments.length === 0) continue;
    const [first, last] = [inBody.get(thread.anchor.start.blockId), inBody.get(thread.anchor.end.blockId)];
    if ((first && textControlAt(first.runs, thread.anchor.start.offset, controls)) || (last && textControlAt(last.runs, thread.anchor.end.offset, controls))) warn("comments-in-controls", "Comments on a part of a content control that holds only text are attached to all of it.");
    if (first && last) put({ kind: "comment", author: thread.comments[0]!.author, at: 0, thread }, thread.anchor.start, thread.anchor.end);
    else warn("comments-outside-body", "Word has no comments in headers, footers and notes, so those were left out.");
  }
  const now = withoutDeleted({ ...doc, bookmarks });
  return { doc: now.doc, before: before && withoutDeleted({ ...before, bookmarks }).doc, marks, prefix, struck: struckText(now.left) };
}

// ---- 3. from bookmarks to Word's markup -----------------------------------------------------

const lengthOfNote = (n: XmlEl): number => (attrOf(n, "w:customMarkFollows") ? 0 : 1); // the mark is text
const RUN_TEXT: Record<string, (n: XmlEl) => number> = { "w:t": (n) => n.children.join("").length, "w:tab": () => 1, "w:br": () => 1, "w:sym": () => 1, "w:footnoteReference": lengthOfNote, "w:endnoteReference": lengthOfNote };
const lengthOfRun = (r: XmlEl): number => elsOf(r).reduce((n, c) => n + (RUN_TEXT[c.tagName]?.(c) ?? 0), 0);

function rewrite(bytes: Uint8Array, before: Uint8Array | undefined, marks: Mark[], prefix: string, warn: Warn): Uint8Array {
  const parts: Record<string, Uint8Array> = unzipSync(bytes);
  const old = before ? unzipSync(before) : {};
  const comments = new Comments();
  const styles = new Styles(parts["word/styles.xml"]);
  const found = new Set<number>();
  let [ids, overlaps, opened, unlike] = [1_000_000, false, false, false]; // far from the ids of bookmarks, with which it shares its numbers
  for (const name of Object.keys(parts).filter((n) => /^word\/(?:document|header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(n))) {
    const text = strFromU8(parts[name]!);
    if (name !== "word/document.xml" && !text.includes(prefix)) continue;
    const root = parsePart(text, name);
    const looks = old[name] ? formattingIn(parsePart(strFromU8(old[name]), name), marks, prefix) : { text: new Map<number, Look[]>(), paragraphs: new Map<number, XmlChild[]>() };
    const top = find(root, "w:body") ?? elsOf(root).find((e) => !e.tagName.startsWith("?"))!;
    for (const story of /notes\.xml$/.test(name) ? elsOf(top) : [top]) {
      const marker = new Marker(story, marks, prefix, looks, comments, styles, ids);
      marker.run();
      ids = marker.nextId;
      overlaps ||= marker.overlaps;
      opened ||= marker.opened;
      unlike ||= marker.unlike;
      for (const n of marker.found) found.add(n);
    }
    const { attributes } = elsOf(root).find((e) => !e.tagName.startsWith("?"))!;
    attributes["xmlns:w16du"] = NS["xmlns:w16du"];
    attributes["mc:Ignorable"] = `${attributes["mc:Ignorable"] ?? ""} w16du`.trim();
    parts[name] = strToU8(writePart(root));
  }
  comments.write(parts);
  const saved: Record<string, string | Uint8Array> = { ...parts };
  leaveOutStyled(saved);
  if (overlaps) warn("review-format-overlap", "Where several formatting changes overlap, Word shows them as one.");
  if (opened) warn(...CONTROL_OPENED);
  if (unlike) warn("review-style-objects", "Where a paragraph got another style, rejecting that in Word may leave its footnote marks and pictures with the new formatting.");
  if (found.size < marks.length) warn("review-generated", "Tracked changes and comments in a table of contents can't be written, because it is generated.");
  const zippable: Zippable = {};
  for (const [name, part] of Object.entries(saved)) {
    const data = typeof part === "string" ? strToU8(part) : part;
    zippable[name] = name.startsWith("word/media/") ? [data, { level: 0 }] : data;
  }
  return zipSync(zippable);
}

const styleOf = (pPr: XmlEl): string | undefined => attrOf(child(pPr, "w:pStyle"), "w:val");
const OFF = ["0", "false", "none"];
const TOGGLES = ["w:b", "w:i", "w:caps", "w:smallCaps", "w:strike", "w:dstrike", "w:vanish", "w:emboss", "w:imprint", "w:outline", "w:shadow"];
/** How text looks by its styles alone. */
class Styles {
  private readonly byId = new Map<string, XmlEl>();
  private normal: string | undefined;
  private defaults: XmlEl[] = [];
  constructor(part: Uint8Array | undefined) {
    const root = part && find(parsePart(strFromU8(part), "word/styles.xml"), "w:styles");
    const defaults = root && find(root, "w:rPrDefault");
    this.defaults = elsOf(child(defaults, "w:rPr") ?? make(""));
    for (const s of root ? elsOf(root).filter((c) => c.tagName === "w:style") : []) {
      const id = attrOf(s, "w:styleId") ?? "";
      this.byId.set(id, s);
      if (attrOf(s, "w:type") === "paragraph" && attrOf(s, "w:default") === "1") this.normal = id;
    }
  }
  private look(id: string | undefined, deep = 0): Map<string, XmlEl> {
    const style = id === undefined ? undefined : this.byId.get(id);
    if (!style || deep > 20) return new Map();
    const own = child(style, "w:rPr");
    return new Map([...this.look(attrOf(child(style, "w:basedOn"), "w:val"), deep + 1), ...(own ? elsOf(own) : []).map((c) => [c.tagName, c] as const)]);
  }
  /** Of a paragraph that got another style, its text says only how it looks beyond that and beyond
   *  the old one, as Word writes it. If it says all, and all of it is as in the style, Word takes
   *  the change of the text for none, and when it is rejected the paragraph has the new look.
   *  Where one of the styles is bold and the other isn't, or so, Word also gets the rest wrong when
   *  it goes back: a bold word is no longer bold, and a red one is. Such text is there as it was,
   *  deleted, and as it is, added. False if there is something that can't be there twice. */
  beyond(p: XmlEl, now: string | undefined, before: string | undefined, nextId: () => string): boolean {
    if (now === before) return true;
    let all = true;
    const [is, was] = [now, before].map((id) => new Map([...this.defaults.map((c) => [c.tagName, c] as const), ...this.look(id ?? this.normal)])) as [Map<string, XmlEl>, Map<string, XmlEl>];
    const plain = (c: XmlEl): string => (OFF.includes(attrOf(c, "w:val") ?? "") ? "" : JSON.stringify(Object.entries(c.attributes).filter(([k, v]) => k !== "w:val" || !["1", "true"].includes(String(v))).sort()));
    const alike = TOGGLES.every((k) => [is, was].every((s) => !s.has(k) || plain(s.get(k)!) === "") || (is.has(k) && was.has(k) && plain(is.get(k)!) === plain(was.get(k)!)));
    const extra = (rPr: XmlEl, style: Map<string, XmlEl>): XmlEl[] => {
      const named = this.look(attrOf(child(rPr, "w:rStyle"), "w:val")); // what that says goes first
      return elsOf(rPr).filter((c) => c.tagName !== "w:rPrChange" && (named.has(c.tagName) || plain(c) !== (style.has(c.tagName) ? plain(style.get(c.tagName)!) : "")));
    };
    const walk = (n: XmlEl, within?: Side): void => {
      n.children = n.children.flatMap((r): XmlChild[] => {
        if (!isEl(r)) return [r];
        if (r.tagName !== "w:r") {
          walk(r, ["w:del", "w:moveFrom"].includes(r.tagName) ? "del" : ["w:ins", "w:moveTo"].includes(r.tagName) ? "ins" : within);
          return [r];
        }
        const rPr = child(r, "w:rPr");
        const change = child(rPr, "w:rPrChange");
        if (!rPr || !change) return [r];
        const before = child(change, "w:rPr") ?? make("w:rPr");
        const [next, old] = [extra(rPr, is), extra(before, was)];
        // Kerning that is as it was needn't be tracked, though only one of the styles has it.
        const [kern, one] = [child(rPr, "w:kern"), [next, old].filter((look) => !look.some((c) => c.tagName === "w:kern"))];
        if (kern && one.length === 1 && plain(kern) === plain(child(before, "w:kern") ?? make(""))) one[0]!.push(kern);
        const like = (look: XmlEl[]): XmlEl => ({ ...r, children: r.children.map((c) => (c === rPr ? make("w:rPr", {}, look) : c)) });
        if (within) return [like(within === "del" ? elsOf(child(change, "w:rPr") ?? make("w:rPr")) : next)];
        if (JSON.stringify(next) === JSON.stringify(old)) return [like(next)];
        const textOnly = elsOf(r).every((c) => c === rPr || ["w:t", "w:tab", "w:br", "w:sym", "w:noBreakHyphen", "w:softHyphen"].includes(c.tagName));
        if (alike || !textOnly) {
          all &&= alike;
          return [like([...next, { ...change, children: [make("w:rPr", {}, old)] }])];
        }
        const gone = like(old);
        gone.children = gone.children.map((c) => (isEl(c) && c.tagName === "w:t" ? { ...c, tagName: "w:delText" } : c));
        return [make("w:del", { ...(change.attributes as Record<string, string>), "w:id": nextId() }, [gone]), make("w:ins", { ...(change.attributes as Record<string, string>), "w:id": nextId() }, [like(next)])];
      });
    };
    walk(p);
    return all;
  }
}

/** Finds our bookmarks, by their start or their end. */
class Bookmarks {
  private readonly byId = new Map<string, number>();
  constructor(root: XmlEl, prefix: string) {
    const walk = (n: XmlEl): void => {
      for (const c of elsOf(n)) {
        const name = c.tagName === "w:bookmarkStart" ? attrOf(c, "w:name") : undefined;
        if (name?.startsWith(prefix)) this.byId.set(attrOf(c, "w:id") ?? "", Number(name.slice(prefix.length)));
        else walk(c);
      }
    };
    walk(root);
  }
  get found(): Set<number> {
    return new Set(this.byId.values());
  }
  number(n: XmlEl): number | undefined {
    return n.tagName === "w:bookmarkStart" || n.tagName === "w:bookmarkEnd" ? this.byId.get(attrOf(n, "w:id") ?? "") : undefined;
  }
}

interface Look { from: number; rPr: XmlEl | undefined }
/** The run properties in each stretch whose formatting changed, by where in it they begin; and
 *  the properties of paragraphs that changed. */
interface Looks { text: Map<number, Look[]>; paragraphs: Map<number, XmlChild[]> }
function formattingIn(root: XmlEl, marks: Mark[], prefix: string): Looks {
  const out = new Map<number, Look[]>();
  const paragraphs = new Map<number, XmlChild[]>();
  const open = new Map<number, number>();
  const ours = new Bookmarks(root, prefix);
  const walk = (n: XmlEl): void => {
    for (const c of elsOf(n)) {
      const k = ours.number(c);
      if (k !== undefined && marks[k]!.kind === "format") {
        if (c.tagName === "w:bookmarkStart") (open.set(k, 0), out.set(k, []));
        else open.delete(k);
      } else if (k !== undefined && marks[k]!.kind === "paraFormat") {
        paragraphs.set(k, (child(n, "w:pPr")?.children ?? []).filter((x) => !isEl(x) || !["w:rPr", "w:sectPr", "w:pPrChange"].includes(x.tagName)));
      } else if (c.tagName === "w:r") {
        for (const [f, from] of open) {
          out.get(f)!.push({ from, rPr: child(c, "w:rPr") });
          open.set(f, from + lengthOfRun(c));
        }
        for (const box of textBoxesIn(c)) {
          const outer = [...open];
          open.clear();
          walk(box);
          open.clear();
          for (const [f, from] of outer) open.set(f, from);
        }
      } else walk(c);
    }
  };
  walk(root);
  return { text: out, paragraphs };
}

/** The text boxes in a run, each a story of its own. */
const textBoxesIn = (n: XmlEl): XmlEl[] => elsOf(n).flatMap((c) => (c.tagName === "w:txbxContent" ? [c] : textBoxesIn(c)));

type Side = "ins" | "del";
type Sides = Record<Side, Mark | undefined>;
const sideOf = (m: Mark): Side => (m.kind.endsWith("Ins") ? "ins" : "del");
/** What one or the other says. */
const either = (a: Sides | undefined, b: Sides | undefined): Sides | undefined => (a && b ? { ins: a.ins ?? b.ins, del: a.del ?? b.del } : (a ?? b));
/** What makes a control one that holds only text. */
const PLAIN_CONTROL = ["w:text", "w:dropDownList", "w:comboBox", "w:date", "w14:checkbox", "w:dataBinding"];

class Marker {
  private readonly ours: Bookmarks;
  private readonly begun = new Set<number>();
  private readonly open = new Set<number>();
  private readonly done = new Map<number, number>();
  /** Whether text has more than one formatting change, of which Word can only show one. */
  overlaps = false;
  /** Whether a content control had to become one for any content. */
  opened = false;
  /** Whether what isn't text looked other than its paragraph, before that got another style. */
  unlike = false;

  constructor(private readonly body: XmlEl, private readonly marks: Mark[], private readonly prefix: string, private readonly looks: Looks, private readonly comments: Comments, private readonly styles: Styles, public nextId: number) {
    this.ours = new Bookmarks(body, prefix);
  }

  get found(): Set<number> {
    return this.ours.found;
  }
  run(): void {
    this.fields();
    this.body.children = this.blocks(this.body.children);
  }

  /** What the beginning and the end of a field are in: only what all that it says came or went
   *  with, or one of them would be gone without the other. */
  private readonly ends = new Map<XmlEl, Sides>();
  private fields(): void {
    interface Para { p: XmlEl; before: Para | undefined; says: Sides[]; joins: Record<Side, XmlEl[]> }
    interface Field { from: Para | undefined; ends: XmlEl[]; says: Sides[]; separated: boolean }
    const active = new Set<number>();
    const open: Field[] = [];
    const several: { from: Para; to: Para; whole: Sides }[] = [];
    const run = (r: XmlEl, row: Sides | undefined, para: Para | undefined): void => {
      const sides = this.sides(row, active);
      const type = attrOf(child(r, "w:fldChar"), "w:fldCharType");
      if (type === "begin") open.push({ from: para, ends: [], says: [], separated: false });
      const field = open.at(-1);
      if (type === undefined && (!field || field.separated)) {
        for (const f of [...open, ...(para ? [para] : [])]) f.says.push(sides);
        return;
      }
      if (!field) return;
      field.ends.push(r);
      if (type === "separate") field.separated = true;
      if (type !== "end") return;
      open.pop();
      const says = field.says.length > 0 ? field.says : [sides];
      const all = (side: Side): boolean => says.every((s) => s[side]);
      const at = (s: Sides): Sides => ({ ins: all("ins") ? s.ins : undefined, del: all("del") ? s.del : undefined });
      for (const x of field.ends) this.ends.set(x, at(x === r ? says.at(-1)! : says[0]!));
      // One in the instruction of another is a part of that.
      const outer = open.at(-1);
      if (outer && !outer.separated) outer.ends.push(...field.ends);
      if (field.from && para && field.from !== para) several.push({ from: field.from, to: para, whole: at(says[0]!) });
    };
    const walk = (nodes: XmlEl[], row: Sides | undefined, para: Para | undefined): void => {
      let before: Para | undefined;
      for (const n of nodes) {
        const k = this.ours.number(n);
        const kind = k === undefined ? undefined : this.marks[k]!.kind;
        if (k !== undefined && (kind === "ins" || kind === "del")) {
          if (n.tagName === "w:bookmarkStart") active.add(k);
          else active.delete(k);
        } else if (para && (kind === "joinIns" || kind === "joinDel")) para.joins[kind === "joinIns" ? "ins" : "del"].push(n);
        else if (n.tagName === "w:r") run(n, row, para);
        else if (n.tagName === "w:p") {
          before = { p: n, before, says: [], joins: { ins: [], del: [] } };
          walk(elsOf(n), row, before);
        } else if (n.tagName === "w:tbl") {
          before = undefined;
          for (const [tr, sides] of this.rows(n)) walk(elsOf(tr), either(row, sides), undefined);
        } else walk(elsOf(n), row, para);
      }
    };
    walk(elsOf(this.body), undefined, undefined);
    // The last paragraph of a field that stays has its end. If that paragraph came or went, it did
    // so with the end of the one before it, or the field would go on into the next.
    for (const { from, to, whole } of several) {
      for (const side of ["ins", "del"] as const) {
        if (whole[side]) continue;
        const gone: Para[] = [];
        let p: Para | undefined = to;
        for (; p && p !== from && p.joins[side].length > 0 && p.says.every((s) => s[side]); p = p.before) gone.unshift(p);
        if (!p || p.joins[side].length > 0) continue;
        for (const q of gone) {
          const join = q.joins[side];
          q.p.children = q.p.children.filter((c) => !isEl(c) || !join.includes(c));
          q.before!.p.children.push(...join);
          [q.joins[side], q.before!.joins[side]] = [[], join];
          // Word moves whole paragraphs only.
          const { move } = this.marks[this.ours.number(join[0]!)!]!;
          if (move !== undefined) for (const m of this.marks) if (m.move === move) delete m.move;
        }
      }
    }
  }

  private by(m: Mark): Record<string, string> {
    return { "w:id": String(this.nextId++), "w:author": userDisplayName(m.author), ...(m.at > 0 ? { "w:date": wordDate(m.at), "w16du:dateUtc": wordDate(m.at) } : {}) };
  }
  /** What text here came and went with. */
  private sides(row: Sides | undefined, open: ReadonlySet<number> = this.open): Sides {
    const active = (kind: Side): Mark | undefined => [...open].map((n) => this.marks[n]!).find((m) => m.kind === kind);
    return { ins: row?.ins ?? active("ins"), del: row?.del ?? active("del") };
  }

  private bookmark(node: XmlEl, n: number, points: Mark[]): XmlChild[] {
    const m = this.marks[n]!;
    const starts = node.tagName === "w:bookmarkStart";
    if (m.kind === "comment") {
      if (!starts) return this.begun.has(n) ? this.comments.end(m.thread!) : [];
      this.begun.add(n);
      return this.comments.start(m.thread!);
    }
    if (m.kind === "ins" || m.kind === "del" || m.kind === "format") {
      if (starts) this.open.add(n);
      else this.open.delete(n);
    } else if (starts) points.push(m);
    return [];
  }

  /** One that stands beside a paragraph. The mark of a comment has to be in it. */
  private beside(node: XmlEl, n: number, nodes: XmlChild[]): XmlChild[] {
    const said = this.bookmark(node, n, []);
    const before = nodes.slice(0, nodes.indexOf(node)).filter(isEl).filter((c) => c.tagName === "w:p").at(-1);
    if (!before) return said;
    const inText = (c: XmlChild): boolean => isEl(c) && c.tagName === "w:r";
    before.children.push(...said.filter(inText));
    return said.filter((c) => !inText(c));
  }

  private blocks(nodes: XmlChild[]): XmlChild[] {
    return nodes.flatMap((node): XmlChild[] => {
      if (!isEl(node)) return [node];
      const n = this.ours.number(node);
      if (n !== undefined) return this.beside(node, n, nodes);
      if (node.tagName === "w:p") {
        const about = this.next;
        this.next = undefined;
        const move = this.paragraph(node, about);
        if (this.next) return (this.next = either(this.next, about)), []; // it was only there to say so
        if (move) this.movedParagraph(node, move);
      } else if (node.tagName === "w:tbl") this.table(node);
      else if (node.tagName === "w:sdt" || node.tagName === "w:sdtContent") {
        node.children = this.blocks(node.children);
        // Nor does Word open one for plain text and the like with a comment in it.
        const pr = child(node, "w:sdtPr");
        if (pr && has(pr, ...PLAIN_CONTROL) && has(node, "w:commentReference")) {
          without(pr, ...PLAIN_CONTROL);
          this.opened = true;
        }
      }
      return [node];
    });
  }
  /** What came or went with the paragraph that comes next. */
  private next: Sides | undefined;

  /** Around what is in the paragraph, and not around the paragraph: when the end stands in front
   *  of a table, Word puts a paragraph that is back there into the first cell. */
  private movedParagraph(p: XmlEl, m: Mark): void {
    const tag = m.kind === "joinIns" ? "w:moveTo" : "w:moveFrom";
    const by = this.by(m);
    p.children.splice(p.children.findIndex((c) => isEl(c) && c.tagName === "w:pPr") + 1, 0, make(`${tag}RangeStart`, { ...by, "w:name": m.move! }));
    p.children.push(make(`${tag}RangeEnd`, { "w:id": by["w:id"]! }));
  }

  /** Returns what says that all of it was moved. */
  private paragraph(p: XmlEl, row?: Sides): Mark | undefined {
    const points: Mark[] = [];
    p.children = this.inlines(p.children, points, row);
    const next = points.find((m) => m.kind === "nextIns" || m.kind === "nextDel");
    this.next = next && { ins: undefined, del: undefined, [sideOf(next)]: next };
    const came = row?.ins ?? points.find((m) => m.kind === "joinIns");
    const went = row?.del ?? points.find((m) => m.kind === "joinDel");
    for (const m of points) if (m.kind === "columnIns" || m.kind === "columnDel") this.columnBreak(p, m);
    const looked = points.find((m) => m.kind === "paraFormat");
    if (!came && !went && !looked) return undefined;
    let pPr = child(p, "w:pPr");
    if (!pPr) p.children.unshift((pPr = make("w:pPr")));
    if (looked) {
      const old = make("w:pPr", {}, this.looks.paragraphs.get(this.marks.indexOf(looked)) ?? []);
      this.unlike ||= !this.styles.beyond(p, styleOf(pPr), styleOf(old), () => String(this.nextId++));
      pPr.children.push(make("w:pPrChange", this.by(looked), [old]));
    }
    if (!came && !went) return undefined;
    let rPr = child(pPr, "w:rPr");
    if (!rPr) {
      rPr = make("w:rPr");
      const after = pPr.children.findIndex((c) => isEl(c) && (c.tagName === "w:sectPr" || c.tagName === "w:pPrChange"));
      pPr.children.splice(after < 0 ? pPr.children.length : after, 0, rPr);
    }
    rPr.children.unshift(...(came ? [make(came.move ? "w:moveTo" : "w:ins", this.by(came))] : []), ...(went ? [make(went.move ? "w:moveFrom" : "w:del", this.by(went))] : []));
    return [came, went].find((m) => m?.move);
  }

  private columnBreak(p: XmlEl, m: Mark): void {
    const isBreak = (c: XmlChild): boolean => isEl(c) && c.tagName === "w:r" && attrOf(child(c, "w:br"), "w:type") === "column";
    const wrap = (n: XmlEl): boolean => {
      const i = n.children.findIndex(isBreak);
      if (i < 0) return elsOf(n).some((c) => (c.tagName === "w:ins" || c.tagName === "w:del") && wrap(c));
      n.children[i] = make(m.kind === "columnIns" ? "w:ins" : "w:del", this.by(m), [n.children[i]!]);
      return true;
    };
    wrap(p);
  }

  private inlines(nodes: XmlChild[], points: Mark[], row: Sides | undefined): XmlChild[] {
    const out: XmlChild[] = [];
    for (const node of nodes) {
      const n = isEl(node) ? this.ours.number(node) : undefined;
      if (n !== undefined) out.push(...this.bookmark(node as XmlEl, n, points));
      else if (isEl(node) && node.tagName === "w:r") this.text(node, out, row);
      else if (isEl(node) && (node.tagName === "m:oMath" || node.tagName === "m:oMathPara")) this.within(node, out, this.sides(row));
      else {
        if (isEl(node) && ["w:hyperlink", "w:fldSimple", "w:smartTag", "w:sdt", "w:sdtContent"].includes(node.tagName)) node.children = this.inlines(node.children, points, row);
        out.push(node);
      }
    }
    return out;
  }

  /** Add a run, in what says that it came or went. */
  private text(r: XmlEl, out: XmlChild[], row: Sides | undefined): void {
    for (const n of this.open) {
      if (this.marks[n]!.kind !== "format") continue;
      const from = this.done.get(n) ?? 0;
      this.done.set(n, from + lengthOfRun(r));
      const look = this.looks.text.get(n)?.filter((l) => l.from <= from).at(-1);
      let rPr = child(r, "w:rPr");
      if (!rPr) r.children.unshift((rPr = make("w:rPr")));
      if (child(rPr, "w:rPrChange")) this.overlaps = true;
      else rPr.children.push(make("w:rPrChange", this.by(this.marks[n]!), [make("w:rPr", {}, look?.rPr ? [...look.rPr.children] : [])]));
    }
    const { ins, del } = this.ends.get(r) ?? this.sides(row);
    if (del && !del.move) for (const c of elsOf(r)) c.tagName = { "w:t": "w:delText", "w:instrText": "w:delInstrText" }[c.tagName] ?? c.tagName;
    for (const box of textBoxesIn(r)) {
      const inner = new Marker(box, this.marks, this.prefix, this.looks, this.comments, this.styles, this.nextId);
      inner.run();
      this.nextId = inner.nextId;
      this.overlaps ||= inner.overlaps;
      this.opened ||= inner.opened;
      this.unlike ||= inner.unlike;
    }
    this.within(r, out, { ins, del });
  }
  private within(node: XmlEl, out: XmlChild[], { ins, del }: Sides): void {
    let into = out;
    for (const [tag, m] of [[ins?.move ? "w:moveTo" : "w:ins", ins], [del?.move ? "w:moveFrom" : "w:del", del]] as const) {
      if (!m) continue;
      const last = into.at(-1);
      let box = last !== undefined && isEl(last) && last.tagName === tag && this.boxes.get(last) === m ? last : undefined;
      if (!box) {
        into.push((box = make(tag, this.by(m))));
        this.boxes.set(box, m);
      }
      into = box.children;
    }
    into.push(node);
  }
  private readonly boxes = new WeakMap<XmlEl, Mark>();

  private table(tbl: XmlEl): void {
    for (const [tr, row] of this.rows(tbl)) {
      for (const tc of elsOf(tr).filter((c) => c.tagName === "w:tc")) {
        if (row) this.everything(tc, row);
        else tc.children = this.blocks(tc.children);
      }
      if (!row) continue;
      let trPr = child(tr, "w:trPr");
      if (!trPr) {
        trPr = make("w:trPr");
        const first = tr.children.findIndex((c) => isEl(c) && c.tagName !== "w:tblPrEx");
        tr.children.splice(first < 0 ? 0 : first, 0, trPr);
      }
      trPr.children.push(...(row.ins ? [make("w:ins", this.by(row.ins))] : []), ...(row.del ? [make("w:del", this.by(row.del))] : []));
    }
  }
  /** The rows of a table, with what says that they, or the table, came or went. It can be both. */
  private rows(tbl: XmlEl): [tr: XmlEl, sides: Sides | undefined][] {
    const trs = elsOf(tbl).filter((c) => c.tagName === "w:tr");
    const own = (tr: XmlEl, of: "table" | "row"): Sides | undefined =>
      this.marksOfRow(tr).filter((m) => m.kind.startsWith(of)).map((m): Sides => ({ ins: undefined, del: undefined, [sideOf(m)]: m })).reduce(either, undefined);
    const whole = trs.map((tr) => own(tr, "table")).find((sides) => sides);
    return trs.map((tr) => [tr, either(whole, own(tr, "row"))]);
  }
  private everything(n: XmlEl, row: Sides): void {
    n.children = n.children.flatMap((c): XmlChild[] => {
      const k = isEl(c) ? this.ours.number(c) : undefined;
      if (k !== undefined) return this.beside(c as XmlEl, k, n.children);
      if (isEl(c) && c.tagName === "w:p") {
        this.paragraph(c, row);
        if (this.next) return (this.next = undefined), []; // the row says it for all that is in it
      } else if (isEl(c)) this.everything(c, row);
      return [c];
    });
  }
  /** What says that the row, or the table that begins with it, came or went. */
  private marksOfRow(tr: XmlEl): Mark[] {
    return elsOf(tr).filter((c) => c.tagName !== "w:tbl").flatMap((c) => { // that has rows of its own
      const name = c.tagName === "w:bookmarkStart" ? attrOf(c, "w:name") : undefined;
      return name?.startsWith(this.prefix) ? [this.marks[Number(name.slice(this.prefix.length))]!] : this.marksOfRow(c);
    }).filter((m) => /^(?:row|table)/.test(m.kind));
  }
}

/** Word takes `w:date` for the time of day where somebody is, whatever its Z says. We only know UTC, which has a
 *  place of its own in newer files. */
const wordDate = (ms: number): string => new Date(ms).toISOString().replace(/\.\d+Z$/, "Z");

// ---- comments -------------------------------------------------------------------------------

const NS = {
  "xmlns:w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
  "xmlns:w14": "http://schemas.microsoft.com/office/word/2010/wordml",
  "xmlns:w15": "http://schemas.microsoft.com/office/word/2012/wordml",
  "xmlns:w16cid": "http://schemas.microsoft.com/office/word/2016/wordml/cid",
  "xmlns:w16cex": "http://schemas.microsoft.com/office/word/2018/wordml/cex",
  "xmlns:w16du": "http://schemas.microsoft.com/office/word/2023/wordml/word16du",
  "xmlns:mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
  "mc:Ignorable": "w14 w15 w16cid w16cex w16du",
};
const REL_BASE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const FILES = [
  { file: "comments.xml", type: `${REL_BASE}/comments`, content: "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml" },
  { file: "commentsExtended.xml", type: "http://schemas.microsoft.com/office/2011/relationships/commentsExtended", content: "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml" },
  { file: "commentsIds.xml", type: "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds", content: "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsIds+xml" },
  { file: "commentsExtensible.xml", type: "http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible", content: "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtensible+xml" },
];

class Comments {
  private readonly threads = new Map<CommentThread, number[]>();
  private readonly items: XmlEl[] = [];
  private readonly extended: XmlEl[] = [];
  private readonly ids: XmlEl[] = [];
  /** When they were made, in UTC. */
  private readonly extensible: XmlEl[] = [];

  start(t: CommentThread): XmlEl[] {
    if (!this.threads.has(t)) this.add(t);
    return this.threads.get(t)!.map((id) => make("w:commentRangeStart", { "w:id": String(id) }));
  }
  end(t: CommentThread): XmlEl[] {
    return (this.threads.get(t) ?? []).flatMap((id) => [make("w:commentRangeEnd", { "w:id": String(id) }), make("w:r", {}, [make("w:commentReference", { "w:id": String(id) })])]);
  }

  private add(t: CommentThread): void {
    let parent: string | undefined;
    this.threads.set(t, t.comments.map((c) => {
      const id = this.items.length;
      // The last paragraph's id stands for the comment. It has to be below 0x80000000.
      const paraId = (0x70000000 + id).toString(16).toUpperCase();
      const lines: XmlEl[][] = [[]];
      for (const run of c.body) {
        for (const [i, text] of run.text.split("\n").entries()) {
          if (i > 0) lines.push([]);
          const look = ([["w:b", run.style.bold], ["w:i", run.style.italic], ["w:strike", run.style.strikethrough]] as const).filter(([, on]) => on).map(([tag]) => make(tag));
          if (run.style.underline) look.push(make("w:u", { "w:val": "single" }));
          if (text) lines.at(-1)!.push(make("w:r", {}, [...(look.length ? [make("w:rPr", {}, look)] : []), make("w:t", { "xml:space": "preserve" }, [text])]));
        }
      }
      const name = userDisplayName(c.author);
      this.items.push(make("w:comment", {
        "w:id": String(id), "w:author": name, ...(c.createdAt > 0 ? { "w:date": wordDate(c.createdAt) } : {}),
        "w:initials": name.split(/\s+/).map((w) => w[0] ?? "").join("").slice(0, 9).toUpperCase(),
      }, lines.map((runs, i) => make("w:p", i === lines.length - 1 ? { "w14:paraId": paraId } : {}, runs))));
      this.extended.push(make("w15:commentEx", { "w15:paraId": paraId, ...(parent ? { "w15:paraIdParent": parent } : {}), "w15:done": t.status === "resolved" ? "1" : "0" }));
      this.ids.push(make("w16cid:commentId", { "w16cid:paraId": paraId, "w16cid:durableId": paraId }));
      this.extensible.push(make("w16cex:commentExtensible", { "w16cex:durableId": paraId, ...(c.createdAt > 0 ? { "w16cex:dateUtc": wordDate(c.createdAt) } : {}) }));
      parent ??= paraId;
      return id;
    }));
  }

  write(parts: Record<string, Uint8Array>): void {
    if (this.items.length === 0) return;
    const part = (tag: string, children: XmlEl[]): Uint8Array =>
      strToU8(writePart(make("", {}, [make("?xml", { version: "1.0", encoding: "UTF-8", standalone: "yes" }), "\n", make(tag, NS, children)])));
    parts["word/comments.xml"] = part("w:comments", this.items);
    parts["word/commentsExtended.xml"] = part("w15:commentsEx", this.extended);
    parts["word/commentsIds.xml"] = part("w16cid:commentsIds", this.ids);
    parts["word/commentsExtensible.xml"] = part("w16cex:commentsExtensible", this.extensible);
    const change = (name: string, tag: string, add: (root: XmlEl) => void): void => {
      const root = parsePart(strFromU8(parts[name]!), name);
      add(child(root, tag)!);
      parts[name] = strToU8(writePart(root));
    };
    change("[Content_Types].xml", "Types", (types) => {
      for (const f of FILES) types.children.push(make("Override", { PartName: `/word/${f.file}`, ContentType: f.content }));
    });
    change("word/_rels/document.xml.rels", "Relationships", (rels) => {
      for (const f of FILES) rels.children.push(make("Relationship", { Id: `rIdReview${FILES.indexOf(f)}`, Type: f.type, Target: f.file }));
    });
  }
}

// The rest of what the package's export entry offers.
export type { CjkExportConfig } from "../../export/pipeline";
export type * from "../../export/types";
