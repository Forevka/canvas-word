// Writes suggestions and comments the way Word does. The mirror of importReview.ts: the
// writer knows nothing of either, so
//
//  1. take what was removed from the structure back into the document, since in a Word file
//     it is still there, and put a bookmark around everything there is something to say about;
//  2. let the writer write that. It puts bookmarks at exact positions;
//  3. turn the bookmarks into w:ins, w:del, w:rPrChange and comments.
import { strFromU8, strToU8, unzipSync, zipSync, type Zippable } from "fflate";
import {
  applyOp, applyStylePatchToRuns, blockById, isPageLayout, isParagraphLook, locateParagraph, newestFirst, paragraphAt, rangesOf, rebaseReview, replaceParagraphAt, soundDocument, soundReview, structuralRejectOps, textOfRuns, userDisplayName,
  type Block, type BookmarkRange, type CommentThread, type DocPosition, type Document, type Paragraph, type ParaStyle, type ReviewLayer, type Suggestion, type UserInfo,
} from "@cw/shared";
import { runExport as exportPlain, type CjkExportConfig } from "../../export/pipeline";
import type { ExportFormat, ExportResult, ExportWarning, ImageBytes } from "../../export/types";
import type { CustomFontPayload } from "../../fonts/customRegistry";
import { prepareCompared, type Compared } from "./compared";
// For headless use, next to the export: what can take long on a large document.
export { bakeSuggestions, documentText, generateTocIntoDoc } from "@cw/shared";
import { soundControls } from "../../export/docx/controls";
import { attrOf, child, elsOf, find, freePrefix, isEl, make, parsePart, writePart, type XmlChild, type XmlEl } from "./xml";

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
  const now = await exportPlain(plan.doc, format, images, fonts, cjk);
  // What formatting was before, as the writer would put it.
  const before = plan.before && (await exportPlain(plan.before, format, images, fonts, cjk)).bytes;
  return { bytes: rewrite(now.bytes, before, plan.marks, plan.prefix, warn), warnings: [...now.warnings, ...warnings.values()] };
}

/** "next…": about the paragraph after the one it is in, which is only there to hold it. */
type Kind = "ins" | "del" | "format" | "paraFormat" | "comment" | "joinIns" | "joinDel" | "rowIns" | "rowDel" | "tableIns" | "tableDel" | "nextIns" | "nextDel";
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
}

// ---- 1. the document as Word would have it --------------------------------------------------

function* lists(blocks: Block[]): Generator<Block[]> {
  yield blocks;
  for (const b of blocks) if (b.kind === "table") for (const r of b.rows) for (const c of r.cells) yield* lists(c.blocks);
}
const firstParagraph = (b: Block): Paragraph | undefined =>
  b.kind === "paragraph" ? b : b.kind === "table" ? b.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks)).map(firstParagraph).find((p) => p) : undefined;

const withStyles = (doc: Document, styles: ReadonlyMap<string, ParaStyle>): Document =>
  [...styles].reduce((d, [id, style]) => {
    const at = locateParagraph(d, id);
    return at ? replaceParagraphAt(d, at, { ...paragraphAt(d, at), style }) : d;
  }, doc);

function prepare(doc: Document, review: ReviewLayer, warn: Warn): Plan {
  const names = Object.keys(doc.bookmarks ?? {});
  const prefix = freePrefix((p) => names.some((n) => n.startsWith(p)));
  const marks: Mark[] = [];
  const spots: { mark: Mark; blockId: string; whole?: boolean; textOnly?: boolean }[] = [];
  /** The mark of a paragraph is at its end: divide it, and the second half has the mark. */
  const follow = (before: Document, mapPosition: (p: DocPosition) => DocPosition): void => {
    for (const s of [...spots]) {
      const block = s.mark.kind.startsWith("join") && !s.textOnly ? blockById(before, s.blockId) : undefined;
      if (!block) continue;
      const { blockId } = mapPosition({ blockId: s.blockId, offset: textOfRuns(block.runs).length });
      if (blockId === s.blockId) continue;
      if (s.whole) spots.push({ ...s, textOnly: true });
      s.blockId = blockId;
    }
  };
  /** How paragraphs looked before, where that was another way. */
  const looked = new Map<string, ParaStyle>();
  const lookOf = (s: Suggestion): boolean => {
    const block = isParagraphLook(s) ? blockById(doc, s.structural!.blockId) : undefined;
    // With a paragraph that was divided or joined, Word goes back to the look of the one that stays.
    if (!block || (s.groupId && (undoneWith.has(s.groupId) || divides.has(s.groupId)))) return false;
    const was: Document = { ...doc, blocks: [{ ...block, style: looked.get(block.id) ?? block.style }] };
    const back = structuralRejectOps(was, s).reduce((d, o) => applyOp(d, o).doc, was);
    looked.set(block.id, blockById(back, block.id)!.style);
    if (!spots.some((x) => x.blockId === block.id && x.mark.kind === "paraFormat")) spots.push({ mark: { kind: "paraFormat", author: s.author, at: s.createdAt }, blockId: block.id });
    return true;
  };
  const unsupported = (): void => warn("review-structure", "Some tracked changes of the structure can't be shown in Word, and were left as accepted.");

  // Newest first, as when rejecting them.
  const structural = newestFirst(review.suggestions);
  const removes = (s: Suggestion): boolean => ["mergeParagraphs", "removeBlock", "removeTableRow"].includes(s.structural!.op.type) || (s.structural!.op.type === "setTableStructure" && s.structural!.op.change?.row?.back === false);
  const undoneWith = new Set(structural.filter(removes).flatMap((s) => (s.groupId ? [s.groupId] : [])));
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
    if (lookOf(s)) continue;
    // How a paragraph and its section looked before it was joined with the next is undone with that.
    if (removes(s) || ((op.type === "setParaStyle" || op.type === "setSectionProps") && s.groupId && undoneWith.has(s.groupId))) {
      try {
        for (const back of structuralRejectOps(doc, s)) {
          const next = applyOp(doc, back);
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
      const list = [...lists(doc.blocks)].find((l) => l.some((b) => b.id === op.newBlockId));
      spot("joinIns", list?.[list.findIndex((b) => b.id === op.newBlockId) - 1]?.id);
    } else if ((op.type === "removeBlock" && inverse.type === "insertBlock") || op.type === "insertBlock") {
      const [block, came] = op.type === "insertBlock" ? [op.block, true] : [(inverse as Extract<typeof inverse, { type: "insertBlock" }>).block, false];
      if (block.kind === "paragraph") spot(came ? "joinIns" : "joinDel", block.id, true);
      else if (block.kind === "table") spot(came ? "tableIns" : "tableDel", firstParagraph(block)?.id);
      else unsupported();
    } else if (op.type === "insertTableRow") spot("rowIns", op.row.cells.flatMap((c) => c.blocks).map(firstParagraph).find((p) => p)?.id);
    else if (op.type === "removeTableRow" && inverse.type === "insertTableRow") spot("rowDel", inverse.row.cells.flatMap((c) => c.blocks).map(firstParagraph).find((p) => p)?.id);
    else if (op.type === "setTableStructure" && inverse.type === "setTableStructure" && op.change?.row) {
      const { index, back } = op.change.row;
      spot(back ? "rowIns" : "rowDel", (back ? op : inverse).rows[index]?.cells.flatMap((c) => c.blocks).map(firstParagraph).find((p) => p)?.id);
    }
    // That the first half no longer ends the section follows from the division.
    else if (op.type !== "setParaStyle" || (isPageLayout(s) && !(s.groupId && (undoneWith.has(s.groupId) || (divides.has(s.groupId) && Object.keys(op.patch).length === 0))))) unsupported();
  }

  const paragraphs = new Map([...lists(doc.blocks)].flat().flatMap((b) => (b.kind === "paragraph" ? [[b.id, b] as const] : [])));
  const lengthOf = (id: string): number => textOfRuns(paragraphs.get(id)!.runs).length;
  const bookmarks: Record<string, BookmarkRange> = { ...doc.bookmarks };
  const put = (mark: Mark, start: DocPosition, end: DocPosition): void => void (bookmarks[prefix + (marks.push(mark) - 1)] = { start, end });
  for (const { mark, blockId, whole, textOnly } of spots) {
    if (!paragraphs.has(blockId)) { unsupported(); continue; }
    const start = { blockId, offset: 0 };
    if (!textOnly) put(mark, start, start);
    if (whole && lengthOf(blockId) > 0) put({ ...mark, kind: mark.kind === "joinIns" ? "ins" : "del" }, start, { blockId, offset: lengthOf(blockId) });
  }

  // A change can be in several paragraphs, once somebody divided the one it was in.
  const inOrder = [...paragraphs.values()];
  const placeOf = new Map(inOrder.map((p, i) => [p.id, i]));
  const stretches = ({ start, end }: { start: DocPosition; end: DocPosition }): { p: Paragraph; from: number; to: number }[] | undefined => {
    const [i, j] = [placeOf.get(start.blockId), placeOf.get(end.blockId)];
    if (i === undefined || j === undefined) return undefined;
    return inOrder.slice(i, j + 1).map((p, k) => ({ p, from: k === 0 ? start.offset : 0, to: i + k === j ? end.offset : lengthOf(p.id) })).filter((x) => x.to > x.from);
  };
  const inControl = (p: Paragraph): boolean => p.runs.some((r) => r.style.sdtPath?.length);

  let before = looked.size > 0 ? withStyles(doc, looked) : undefined;
  for (const s of review.suggestions) {
    if (s.kind === "structural") continue;
    const pieces = rangesOf(s).flatMap((r) => stretches(r) ?? [undefined]);
    if (!pieces.every((x) => x !== undefined)) {
      if (!rangesOf(s).some((r) => locateParagraph(doc, r.start.blockId))) continue; // its text is gone
      warn("review-outside-body", "Tracked changes in headers, footers and notes can't be shown in Word, and were left as they are.");
      continue;
    }
    for (const { p, from, to } of pieces) {
      // The writer can't place a mark inside a content control.
      if (inControl(p)) {
        warn("review-in-controls", "Tracked changes in paragraphs with content controls can't be shown in Word yet, and were left as they are.");
        continue;
      }
      const kind = ({ insert: "ins", delete: "del", format: "format" } as const)[s.kind];
      put({ kind, author: s.author, at: s.createdAt }, { blockId: p.id, offset: from }, { blockId: p.id, offset: to });
      if (kind !== "format") continue;
      before ??= doc;
      const inverse = { ...s.inverse, ...Object.fromEntries((s.inverseUnset ?? []).map((k) => [k, undefined])) };
      before = applyOp(before, { type: "setRuns", blockId: p.id, runs: applyStylePatchToRuns(blockById(before, p.id)!.runs, from, to, inverse) }).doc;
    }
  }
  for (const thread of review.threads) {
    if (thread.comments.length === 0) continue;
    const [first, last] = [paragraphs.get(thread.anchor.start.blockId), paragraphs.get(thread.anchor.end.blockId)];
    if ((first && inControl(first)) || (last && inControl(last))) warn("comments-in-controls", "Comments in paragraphs with content controls are attached to the whole paragraph.");
    if (first && last) put({ kind: "comment", author: thread.comments[0]!.author, at: 0, thread }, thread.anchor.start, thread.anchor.end);
    else warn("comments-outside-body", "Word has no comments in headers, footers and notes, so those were left out.");
  }
  return { doc: { ...doc, bookmarks }, before: before && { ...before, bookmarks }, marks, prefix };
}

// ---- 3. from bookmarks to Word's markup -----------------------------------------------------

const RUN_TEXT: Record<string, (n: XmlEl) => number> = { "w:t": (n) => n.children.join("").length, "w:tab": () => 1, "w:br": () => 1, "w:sym": () => 1, "w:footnoteReference": () => 1, "w:endnoteReference": () => 1 };
const lengthOfRun = (r: XmlEl): number => elsOf(r).reduce((n, c) => n + (RUN_TEXT[c.tagName]?.(c) ?? 0), 0);

function rewrite(bytes: Uint8Array, before: Uint8Array | undefined, marks: Mark[], prefix: string, warn: Warn): Uint8Array {
  const parts = unzipSync(bytes);
  const old = before ? unzipSync(before) : {};
  const comments = new Comments();
  const found = new Set<number>();
  let [ids, overlaps] = [1_000_000, false]; // far from the ids of bookmarks, with which it shares its numbers
  for (const name of Object.keys(parts).filter((n) => /^word\/(?:document|header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(n))) {
    const text = strFromU8(parts[name]!);
    if (name !== "word/document.xml" && !text.includes(prefix)) continue;
    const root = parsePart(text, name);
    const looks = old[name] ? formattingIn(parsePart(strFromU8(old[name]), name), marks, prefix) : { text: new Map<number, Look[]>(), paragraphs: new Map<number, XmlChild[]>() };
    const top = find(root, "w:body") ?? elsOf(root).find((e) => !e.tagName.startsWith("?"))!;
    for (const story of /notes\.xml$/.test(name) ? elsOf(top) : [top]) {
      const marker = new Marker(story, marks, prefix, looks, comments, ids);
      marker.run();
      ids = marker.nextId;
      overlaps ||= marker.overlaps;
      for (const n of marker.found) found.add(n);
    }
    soundControls(root, () => warn("control-kind", "A form field that has a comment became one for any text, or Word wouldn't open the file."));
    parts[name] = strToU8(writePart(root));
  }
  comments.write(parts);
  if (overlaps) warn("review-format-overlap", "Where several formatting changes overlap, Word shows them as one.");
  if (found.size < marks.length) warn("review-generated", "Tracked changes and comments in a table of contents can't be written, because it is generated.");
  const zippable: Zippable = {};
  for (const [name, data] of Object.entries(parts)) zippable[name] = name.startsWith("word/media/") ? [data, { level: 0 }] : data;
  return zipSync(zippable);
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
      } else walk(c);
    }
  };
  walk(root);
  return { text: out, paragraphs };
}

type Side = "ins" | "del";
type Sides = Record<Side, Mark | undefined>;
class Marker {
  private readonly ours: Bookmarks;
  private readonly begun = new Set<number>();
  private readonly open = new Set<number>();
  private readonly done = new Map<number, number>();
  /** Whether text has more than one formatting change, of which Word can only show one. */
  overlaps = false;

  constructor(private readonly body: XmlEl, private readonly marks: Mark[], private readonly prefix: string, private readonly looks: Looks, private readonly comments: Comments, public nextId: number) {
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
    const run = (r: XmlEl, row: Mark | undefined, para: Para | undefined): void => {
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
    const walk = (nodes: XmlEl[], row: Mark | undefined, para: Para | undefined): void => {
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
          let whole: Mark | undefined;
          for (const tr of elsOf(n).filter((c) => c.tagName === "w:tr")) {
            const mark = row ?? whole ?? this.markOfRow(tr);
            if (mark?.kind.startsWith("table")) whole = mark;
            walk(elsOf(tr), mark, undefined);
          }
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
    return { "w:id": String(this.nextId++), "w:author": userDisplayName(m.author), ...(m.at > 0 ? { "w:date": wordDate(m.at) } : {}) };
  }
  /** What text here came and went with. */
  private sides(row: Mark | undefined, open: ReadonlySet<number> = this.open): Sides {
    const active = (kind: Side): Mark | undefined => [...open].map((n) => this.marks[n]!).find((m) => m.kind === kind);
    return { ins: row?.kind.endsWith("Ins") ? row : active("ins"), del: row?.kind.endsWith("Del") ? row : active("del") };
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
        if (this.next) return []; // it was only there to say so
        if (move) return this.movedParagraph(node, move);
      } else if (node.tagName === "w:tbl") this.table(node);
      else if (node.tagName === "w:sdt" || node.tagName === "w:sdtContent") node.children = this.blocks(node.children);
      return [node];
    });
  }
  /** What came or went with the paragraph that comes next. */
  private next: Mark | undefined;

  private movedParagraph(p: XmlEl, m: Mark): XmlEl[] {
    const tag = m.kind === "joinIns" ? "w:moveTo" : "w:moveFrom";
    const by = this.by(m);
    return [make(`${tag}RangeStart`, { ...by, "w:name": m.move! }), p, make(`${tag}RangeEnd`, { "w:id": by["w:id"]! })];
  }

  /** Returns what says that all of it was moved. */
  private paragraph(p: XmlEl, row?: Mark): Mark | undefined {
    const points: Mark[] = [];
    p.children = this.inlines(p.children, points, row);
    this.next = points.find((m) => m.kind === "nextIns" || m.kind === "nextDel");
    const came = row?.kind.endsWith("Ins") ? row : points.find((m) => m.kind === "joinIns");
    const went = row?.kind.endsWith("Del") ? row : points.find((m) => m.kind === "joinDel");
    const looked = points.find((m) => m.kind === "paraFormat");
    if (!came && !went && !looked) return undefined;
    let pPr = child(p, "w:pPr");
    if (!pPr) p.children.unshift((pPr = make("w:pPr")));
    if (looked) pPr.children.push(make("w:pPrChange", this.by(looked), [make("w:pPr", {}, this.looks.paragraphs.get(this.marks.indexOf(looked)) ?? [])]));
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

  private inlines(nodes: XmlChild[], points: Mark[], row: Mark | undefined): XmlChild[] {
    const out: XmlChild[] = [];
    for (const node of nodes) {
      const n = isEl(node) ? this.ours.number(node) : undefined;
      if (n !== undefined) out.push(...this.bookmark(node as XmlEl, n, points));
      else if (isEl(node) && node.tagName === "w:r") this.text(node, out, row);
      else {
        if (isEl(node) && ["w:hyperlink", "w:fldSimple", "w:smartTag", "w:sdt", "w:sdtContent"].includes(node.tagName)) node.children = this.inlines(node.children, points, row);
        out.push(node);
      }
    }
    return out;
  }

  /** Add a run, in what says that it came or went. */
  private text(r: XmlEl, out: XmlChild[], row: Mark | undefined): void {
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
    into.push(r);
  }
  private readonly boxes = new WeakMap<XmlEl, Mark>();

  private table(tbl: XmlEl): void {
    let whole: Mark | undefined;
    for (const tr of elsOf(tbl).filter((c) => c.tagName === "w:tr")) {
      const row = whole ?? this.markOfRow(tr);
      if (row?.kind.startsWith("table")) whole = row;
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
      trPr.children.push(make(row.kind.endsWith("Ins") ? "w:ins" : "w:del", this.by(row)));
    }
  }
  private everything(n: XmlEl, row: Mark): void {
    n.children = n.children.flatMap((c): XmlChild[] => {
      const k = isEl(c) ? this.ours.number(c) : undefined;
      if (k !== undefined) return this.beside(c as XmlEl, k, n.children);
      if (isEl(c) && c.tagName === "w:p") this.paragraph(c, row);
      else if (isEl(c)) this.everything(c, row);
      return [c];
    });
  }
  /** Whether the row, or the table that begins with it, came or went. */
  private markOfRow(tr: XmlEl): Mark | undefined {
    const look = (n: XmlEl): Mark | undefined => {
      for (const c of elsOf(n)) {
        if (c.tagName === "w:tbl") continue; // has rows of its own
        const name = c.tagName === "w:bookmarkStart" ? attrOf(c, "w:name") : undefined;
        const m = name?.startsWith(this.prefix) ? this.marks[Number(name.slice(this.prefix.length))] : look(c);
        if (m && /^(?:row|table)/.test(m.kind)) return m;
      }
      return undefined;
    };
    return look(tr);
  }
}

const wordDate = (ms: number): string => new Date(ms).toISOString().replace(/\.\d+Z$/, "Z");

// ---- comments -------------------------------------------------------------------------------

const NS = {
  "xmlns:w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
  "xmlns:w14": "http://schemas.microsoft.com/office/word/2010/wordml",
  "xmlns:w15": "http://schemas.microsoft.com/office/word/2012/wordml",
  "xmlns:mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
  "mc:Ignorable": "w14 w15",
};
const REL_BASE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const FILES = [
  { file: "comments.xml", type: `${REL_BASE}/comments`, content: "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml" },
  { file: "commentsExtended.xml", type: "http://schemas.microsoft.com/office/2011/relationships/commentsExtended", content: "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml" },
];

class Comments {
  private readonly threads = new Map<CommentThread, number[]>();
  private readonly items: XmlEl[] = [];
  private readonly extended: XmlEl[] = [];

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
