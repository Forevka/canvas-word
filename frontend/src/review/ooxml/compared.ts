// What a comparison found, as the writer of tracked changes wants it: bookmarks around it.
import {
  applyStylePatchToRuns, BAND_CONTAINERS, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE,
  type Block, type BookmarkRange, type CompareChange, type CompareMark, type Document, type Paragraph, type ParaStyle, type SectionPatch, type SectionProps, type TableRow, type UserInfo,
} from "@cw/shared";
import { isGap } from "../../export/docx/documentXml";
import type { Mark, Plan, Warn } from "./exportReview";
import { freePrefix, markName } from "./xml";

export interface Compared {
  changes: CompareChange[];
  marks: CompareMark[];
  /** Who made the changes, for Word: the name of the version they are in. */
  author: UserInfo;
  at: number;
}

/** What stands in front of a picture to say something about it: the writer has no bookmarks
 *  for those. It is taken out again with the bookmark. */
export const stand = (id: string): Paragraph => ({ kind: "paragraph", id, revision: 0, runs: [{ text: "", style: DEFAULT_CHAR_STYLE }], style: DEFAULT_PARA_STYLE });

export function prepareCompared(source: Document, compared: Compared, warn: Warn): Plan {
  const names = Object.keys(source.bookmarks ?? {});
  const prefix = freePrefix((p) => names.some((n) => n.startsWith(p)));
  const { author, at } = compared;
  const marks: Mark[] = [];
  const bookmarks: Record<string, BookmarkRange> = { ...source.bookmarks };
  const put = (mark: Omit<Mark, "author" | "at">, blockId: string, start = 0, end = start): void =>
    void (bookmarks[markName(prefix, marks.push({ ...mark, author, at }) - 1, mark.kind)] = { start: { blockId, offset: start }, end: { blockId, offset: end } });

  const own = new Map<string, CompareMark[]>();
  for (const m of compared.marks) {
    const id = m.type === "row" ? m.tableId : m.blockId;
    const list = own.get(id);
    if (list) list.push(m);
    else own.set(id, [m]);
  }
  if (compared.changes.some((c) => c.kind === "other")) warn("compare-untracked", "Word can't track changes of tables' and pictures' looks, page setup and contents. They are in the file as they are now.");

  /** Which paragraph of a move this is, so that both of its places get the same name. */
  const moves = new Map<string, number>();
  const moveName = (m: CompareMark & { side: string }): string | undefined => {
    if (compared.changes[m.change]!.kind !== "move") return undefined;
    const key = `${m.change} ${m.side}`;
    moves.set(key, (moves.get(key) ?? 0) + 1);
    return `move${m.change + 1}_${moves.get(key)}`;
  };

  /** `was`: the same with the formatting that there was. */
  type Both = { now: Block[]; was: Block[] };
  const list = (blocks: readonly Block[]): Both => {
    const ends = endsOf(blocks, own);
    const out: Both = { now: [], was: [] };
    blocks.forEach((b, i) => {
      const about = own.get(b.id) ?? [];
      if (b.kind !== "paragraph") {
        for (const m of about) {
          if (m.type !== "block") continue;
          const first = firstParagraph(b);
          if (first) put({ kind: m.side === "ins" ? "tableIns" : "tableDel" }, first.id);
          else {
            const id = `${prefix}${marks.length}`;
            put({ kind: m.side === "ins" ? "nextIns" : "nextDel" }, id);
            out.now.push(stand(id));
            out.was.push(stand(id));
          }
        }
        if (b.kind !== "table") return void (out.now.push(b), out.was.push(b));
        for (const m of about) {
          const first = m.type === "row" ? inRow(b.rows[m.row]) : undefined;
          if (first && m.type === "row") put({ kind: m.side === "ins" ? "rowIns" : "rowDel" }, first.id);
        }
        const rows = b.rows.map((r) => ({ r, cells: r.cells.map((c) => ({ c, blocks: list(c.blocks) })) }));
        const side = (which: "now" | "was"): Block => ({ ...b, rows: rows.map(({ r, cells }) => ({ ...r, cells: cells.map(({ c, blocks }) => ({ ...c, blocks: blocks[which] })) })) });
        return void (out.now.push(side("now")), out.was.push(side("was")));
      }
      const end = ends[i]!;
      let runs = b.runs;
      if ((about.length > 0 || end.was) && runs.some((r) => r.style.sdtPath)) {
        warn("compare-controls", "Content controls in changed paragraphs were written as plain text.");
        runs = runs.map((r) => ({ ...r, style: { ...r.style, sdtPath: undefined } }));
      }
      let old = runs;
      const name = about.flatMap((m) => (m.type === "paragraph" ? moveName(m) ?? [] : []))[0];
      for (const m of about) {
        if (m.type === "text") put({ kind: m.side, ...(name ? { move: name } : {}) }, b.id, m.start, m.end);
        else if (m.type === "textFormat") {
          put({ kind: "format" }, b.id, m.start, m.end);
          old = applyStylePatchToRuns(old, m.start, m.end, m.before);
        }
      }
      if (end.side) put({ kind: end.side === "ins" ? "joinIns" : "joinDel", ...(name ? { move: name } : {}) }, b.id);
      if (end.was) put({ kind: "paraFormat" }, b.id);
      const style = end.now.sectionBreak ? { ...end.now, sectionBreak: { ...end.now.sectionBreak, props: bands(end.now.sectionBreak.props) } } : end.now;
      out.now.push({ ...b, runs, style });
      out.was.push({ ...b, runs: old, style: end.was ?? style });
    });
    return out;
  };
  const olds = new Map<object, SectionPatch | SectionProps>();
  const bands = <S extends SectionPatch | SectionProps>(s: S): S => {
    const [now, was]: [S, S] = [{ ...s }, { ...s }];
    for (const k of BAND_CONTAINERS) {
      if (!s[k]) continue;
      const both = list(s[k]);
      now[k] = both.now;
      was[k] = both.was;
    }
    olds.set(now, was);
    return now;
  };
  const notes = (all: Record<string, Paragraph[]> | undefined): { now: Record<string, Paragraph[]>; was: Record<string, Paragraph[]> } => {
    const lists = Object.entries(all ?? {}).map(([id, ps]) => [id, list(ps)] as const);
    return { now: Object.fromEntries(lists.map(([id, l]) => [id, l.now as Paragraph[]])), was: Object.fromEntries(lists.map(([id, l]) => [id, l.was as Paragraph[]])) };
  };
  const body = list(source.blocks);
  const section = bands(source.section);
  const [feet, ends] = [notes(source.footnotes), notes(source.endnotes)];
  const doc: Document = { ...source, blocks: body.now, section, bookmarks, ...(source.footnotes ? { footnotes: feet.now } : {}), ...(source.endnotes ? { endnotes: ends.now } : {}) };
  if (!marks.some((m) => m.kind === "format" || m.kind === "paraFormat")) return { doc, before: undefined, marks, prefix };
  const withOldBands = (b: Block): Block => {
    const old = b.kind === "paragraph" && b.style.sectionBreak ? olds.get(b.style.sectionBreak.props) : undefined;
    return old ? { ...(b as Paragraph), style: { ...(b as Paragraph).style, sectionBreak: { ...(b as Paragraph).style.sectionBreak!, props: old } } } : b;
  };
  const before: Document = { ...doc, blocks: body.was.map(withOldBands), section: olds.get(section) as SectionProps, ...(source.footnotes ? { footnotes: feet.was } : {}), ...(source.endnotes ? { endnotes: ends.was } : {}) };
  return { doc, before, marks, prefix };
}

/** A paragraph that is in this row whatever comes and goes. A cell merged over several rows moves on
 *  to the next when its first is deleted, and one for columns that the row leaves out isn't written. */
export const inRow = (row: TableRow | undefined): Paragraph | undefined =>
  row && [...row.cells].sort((a, b) => Number(isGap(a)) - Number(isGap(b)) || (a.rowSpan ?? 1) - (b.rowSpan ?? 1)).flatMap((c) => c.blocks).find((b): b is Paragraph => b.kind === "paragraph");
export const firstParagraph = (b: Block): Paragraph | undefined => (b.kind === "paragraph" ? b : b.kind === "table" ? b.rows.map(inRow).find((p) => p) : undefined);

interface End { side?: "ins" | "del" | undefined; now: ParaStyle; was?: ParaStyle | undefined }

/** Whether the end of each paragraph came or went, and what the paragraph looks like and
 *  looked like. Word can't do without the last paragraph of a story: when that came or went,
 *  it is the end of the one before that did, and the last end is there in both. */
function endsOf(blocks: readonly Block[], own: ReadonlyMap<string, CompareMark[]>): End[] {
  const ends = blocks.map((b): End => {
    if (b.kind !== "paragraph") return { now: DEFAULT_PARA_STYLE };
    const about = own.get(b.id) ?? [];
    const side = about.find((m) => m.type === "paragraph");
    const format = about.find((m) => m.type === "paragraphFormat");
    return {
      now: b.style,
      ...(side?.type === "paragraph" ? { side: side.side } : {}),
      ...(format?.type === "paragraphFormat" ? { was: { ...b.style, ...format.before } } : {}),
    };
  });
  let first = blocks.length;
  while (first > 0 && ends[first - 1]!.side) first--;
  const kept = first - 1;
  if (first === blocks.length || blocks[kept]?.kind !== "paragraph" || ends.slice(kept).some((e) => e.now.sectionBreak)) return ends;
  const stretch = ends.slice(kept);
  const styles = (gone: "ins" | "del"): ParaStyle[] => stretch.filter((e) => e.side !== gone).map((e) => (gone === "ins" ? (e.was ?? e.now) : e.now));
  const [was, now] = [styles("ins"), styles("del")];
  stretch.forEach((_, k) => {
    const side = stretch[k + 1]?.side;
    const [old, is] = [side === "ins" ? undefined : was.shift(), side === "del" ? undefined : now.shift()];
    const same = !old || !is || JSON.stringify(old) === JSON.stringify(is);
    ends[kept + k] = { side, now: (is ?? old)!, ...(same ? {} : { was: old }) };
  });
  return ends;
}
