// What the plain text, Markdown and web page of a document have in common.

import { markerText, textOfRuns, type Block, type Document, type ListNumberFormat, type Paragraph, type Run, type ShapeBlock } from "@cw/shared";

export interface Marker {
  text: string;
  format: ListNumberFormat;
  number: number;
  level: number;
  listId: string;
}

export interface Note {
  id: string;
  kind: "footnote" | "endnote";
  /** "1" for a footnote, "e1" for an endnote. */
  label: string;
  paragraphs: Paragraph[];
}

export interface Reading {
  markers: Map<string, Marker>;
  notes: Note[];
  /** The note that a run refers to. */
  noteOf(run: Run): Note | undefined;
}

/** What is written in a shape, or in the shapes of a group. */
export const shapeText = (s: ShapeBlock): Paragraph[] => [...(s.text?.blocks ?? []), ...(s.group?.children.flatMap((c) => shapeText(c.shape)) ?? [])];

/** Go through every paragraph of the text in reading order. */
export function eachParagraph(blocks: Block[], visit: (p: Paragraph) => void): void {
  for (const b of blocks) {
    if (b.kind === "paragraph") visit(b);
    else if (b.kind === "table") for (const row of b.rows) for (const cell of row.cells) eachParagraph(cell.blocks, visit);
    else if (b.kind === "shape") eachParagraph(shapeText(b), visit);
  }
}

/** Numbers of the list items and the notes, which the model doesn't store. */
export function read(doc: Document): Reading {
  const counters = new Map<string, number[]>();
  const markers = new Map<string, Marker>();
  const byRef = new Map<string, Note>();
  const notes: Note[] = [];
  let [footnotes, endnotes] = [0, 0];
  eachParagraph(doc.blocks, (p) => {
    const ref = p.style.list;
    const def = ref && doc.lists?.[ref.listId];
    const level = def?.levels[ref!.level];
    if (ref && def && level) {
      const stack = counters.get(ref.listId) ?? [];
      stack[ref.level] = (stack[ref.level] ?? level.start - 1) + 1;
      stack.length = ref.level + 1;
      counters.set(ref.listId, stack);
      markers.set(p.id, { text: markerText(def, ref.level, stack), format: level.format, number: stack[ref.level]!, level: ref.level, listId: ref.listId });
    }
    for (const { style } of p.runs) {
      const kind = style.footnoteRef ? "footnote" : style.endnoteRef ? "endnote" : null;
      const id = style.footnoteRef ?? style.endnoteRef;
      if (!kind || !id || byRef.has(`${kind}:${id}`)) continue;
      const label = kind === "footnote" ? `${++footnotes}` : `e${++endnotes}`;
      const note = { id, kind, label, paragraphs: (kind === "footnote" ? doc.footnotes : doc.endnotes)?.[id] ?? [] } as const;
      byRef.set(`${kind}:${id}`, note);
      notes.push(note);
    }
  });
  notes.sort((a, b) => (a.kind === b.kind ? 0 : a.kind === "footnote" ? -1 : 1));
  return { markers, notes, noteOf: ({ style }) => byRef.get(style.footnoteRef ? `footnote:${style.footnoteRef}` : `endnote:${style.endnoteRef}`) };
}

/** The runs that are written: hidden text isn't. A page number is that of the only page. */
export const visibleRuns = (p: Paragraph): Run[] =>
  p.runs
    .filter((r) => !r.style.hidden && (r.text !== "" || r.style.equation))
    .map((r) => ({ ...r, text: r.text.replace(/\{pages?(:\w+)?\}/g, (all) => (r.style.fieldId ? "1" : all)).replace(/\n/g, "\v") }));

/** An empty paragraph with a line under it, which is how a line across the page is made. */
export const isRule = (p: Paragraph): boolean => p.style.borders?.bottom !== undefined && textOfRuns(p.runs) === "";

/** An entry of a table of contents without its page number, which means nothing without pages. */
export const isContents = (p: Paragraph): boolean => p.style.tocEntry !== undefined;
export function withoutPageNumber(runs: Run[]): Run[] {
  const all = runs.map((r) => r.text).join("");
  const end = all.trimEnd().length;
  let number = end;
  while (/[\divxlc]/i.test(all.charAt(number - 1))) number--;
  const at = number < end && all[number - 1] === "\t" ? number - 1 : all.indexOf("\t", end);
  if (at < 0) return runs;
  let left = at;
  return runs.flatMap((r) => {
    const text = r.text.slice(0, Math.max(0, left));
    left -= r.text.length;
    return text ? [{ ...r, text }] : [];
  });
}

/** Only addresses that go somewhere; not `javascript:`. */
export const safeLink = (link: string | undefined): string | undefined => (link && /^(https?:|mailto:|tel:|ftp:|#)/i.test(link.trim()) ? link.trim() : undefined);

/** The runs in stretches of one link, or of none. */
export function byLink(runs: Run[]): { link: string | undefined; runs: Run[] }[] {
  const out: { link: string | undefined; runs: Run[] }[] = [];
  for (const r of runs) {
    const link = safeLink(r.style.link);
    const last = out.at(-1);
    if (last && last.link === link) last.runs.push(r);
    else out.push({ link, runs: [r] });
  }
  return out;
}
