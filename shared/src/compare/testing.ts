// Test helper: one of the two versions, out of what a comparison says. What Word does when it
// accepts or rejects everything.
import { BAND_CONTAINERS, type Block, type Document, type Paragraph, type Run, type SectionPatch, type SectionProps } from "../model/document";
import { applyStylePatchToRuns, sliceRuns } from "../model/ops";
import type { Comparison, CompareMark } from "./compareDocuments";

export function versionOf({ doc, marks }: Comparison, which: "before" | "after"): Document {
  const gone = which === "before" ? "ins" : "del";
  const byBlock = new Map<string, CompareMark[]>();
  for (const m of marks) {
    const id = m.type === "row" ? m.tableId : m.blockId;
    byBlock.set(id, [...(byBlock.get(id) ?? []), m]);
  }
  const list = (blocks: Block[]): Block[] => {
    const out: Block[] = [];
    let open: Run[] = [];
    const flush = (like?: Paragraph): void => {
      if (open.some((r) => r.text) && like) out.push({ ...like, runs: open });
      open = [];
    };
    let last: Paragraph | undefined;
    for (const b of blocks) {
      const own = byBlock.get(b.id) ?? [];
      if (b.kind !== "paragraph") {
        flush(last);
        if (own.some((m) => m.type === "block" && m.side === gone)) continue;
        out.push(b.kind === "table"
          ? { ...b, rows: b.rows.filter((_, i) => !own.some((m) => m.type === "row" && m.row === i && m.side === gone)).map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: list(c.blocks) })) })) }
          : b);
        continue;
      }
      let runs = b.runs;
      let style = b.style;
      if (which === "before") {
        for (const m of own) {
          if (m.type === "textFormat") runs = applyStylePatchToRuns(runs, m.start, m.end, m.before);
          if (m.type === "paragraphFormat") style = { ...style, ...m.before };
        }
      }
      for (const m of own.filter((x) => x.type === "text").sort((x, y) => y.start - x.start)) if (m.side === gone) runs = [...sliceRuns(runs, 0, m.start), ...sliceRuns(runs, m.end, Infinity)];
      if (style.sectionBreak) style = { ...style, sectionBreak: { ...style.sectionBreak, props: section(style.sectionBreak.props) } };
      last = { ...b, style };
      if (own.some((m) => m.type === "paragraph" && m.side === gone)) open.push(...runs);
      else {
        out.push({ ...b, style, runs: [...open, ...runs] });
        open = [];
      }
    }
    flush(last);
    return out;
  };
  const section = <S extends SectionProps | SectionPatch>(s: S): S => {
    const next = { ...s };
    for (const k of BAND_CONTAINERS) if (s[k]) next[k] = list(s[k]);
    return next;
  };
  const notes = (all: Record<string, Paragraph[]> | undefined): Record<string, Paragraph[]> => Object.fromEntries(Object.entries(all ?? {}).map(([id, ps]) => [id, list(ps) as Paragraph[]]));
  return { ...doc, section: section(doc.section), blocks: list(doc.blocks), footnotes: notes(doc.footnotes), endnotes: notes(doc.endnotes) };
}
