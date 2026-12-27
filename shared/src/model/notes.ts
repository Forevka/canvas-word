import type { Document, Paragraph, Run } from "./document";
import type { Op } from "./ops";
import { bodyParagraphs } from "./text";

/** A note reference marker's location: its host paragraph, run, start
 *  offset within the paragraph, and the note id it points at. */
export interface NoteRefAt {
  para: Paragraph;
  run: Run;
  offset: number;
  id: string;
}

/** Whether a note came from a .docx ("fn2", or "fn2__2" in a document that had one already). Its text has
 *  whatever stands between the note's number and its first word. For a note that was made here that is
 *  a space, which its text doesn't have. */
export const noteFromFile = (id: string): boolean => /^(?:fn|en)\d/.test(id);

/** Every footnote/endnote reference of one kind in document order, walking body
 *  AND table-cell paragraphs so numbering stays correct wherever a ref lives.
 *  Shared by the insert commands (renumber-on-insert) and `deleteNoteCmd`
 *  (renumber-on-delete). Callers that need document ORDER of arbitrary blocks
 *  keep `body` around separately for that lookup. */
export function noteRefsIn(body: Paragraph[], refKey: "footnoteRef" | "endnoteRef"): NoteRefAt[] {
  const refs: NoteRefAt[] = [];
  body.forEach((para) => {
    let off = 0;
    para.runs.forEach((run) => {
      const id = run.style[refKey];
      const last = refs.at(-1);
      if (id && last?.id === id && last.para === para && last.offset + last.run.text.length === off) last.run = { ...last.run, text: last.run.text + run.text }; // one digit is bold
      else if (id) refs.push({ para, run, offset: off, id });
      off += run.text.length;
    });
  });
  return refs;
}

/** Which of a note's paragraphs its number is in: the first, unless something stands before it in another. */
export const numberedParagraph = (paras: readonly Paragraph[]): number => Math.max(0, paras.findIndex((p) => p.runs.some((r) => r.style.noteMark)));

/** Whether a note is counted. One with a mark of its own isn't. */
export const isCounted = (ref: NoteRefAt): boolean => !ref.run.style.noteMark;

/** Ops that give each note its number, or take the mark away for "". They replace that and nothing
 *  else, so that what somebody types beside it meanwhile stays. The last comes first, as numbers
 *  can get longer. */
export const numberOps = (refs: NoteRefAt[], numberOf: (ref: NoteRefAt, i: number) => string): Op[] =>
  refs
    .flatMap((ref, i): Op[] => {
      const { para, run, offset } = ref;
      const text = numberOf(ref, i);
      return text === run.text ? [] : [{ type: "setRuns", blockId: para.id, runs: text === "" ? [] : [{ ...run, text }], range: { start: offset, end: offset + run.text.length } }];
    })
    .reverse();

/** Ops that number the notes again when others are left than `before`, or in another order.
 *  Without that, wherever a number is wrong. */
export const renumberedNotes = (before: Document | undefined, after: Document): Op[] => {
  const refs = (["footnoteRef", "endnoteRef"] as const).flatMap((key) => {
    const all = noteRefsIn(bodyParagraphs(after), key);
    const ids = all.map((r) => r.id);
    if (before && ids.join() === noteRefsIn(bodyParagraphs(before), key).map((r) => r.id).join()) return [];
    const counted = all.filter(isCounted);
    const order = [...new Set(counted.map((r) => r.id))];
    return counted.map((ref) => ({ ref, number: String(order.indexOf(ref.id) + 1) }));
  });
  refs.sort((a, b) => a.ref.offset - b.ref.offset); // both kinds can be in one paragraph
  return numberOps(refs.map((r) => r.ref), (_, i) => refs[i]!.number);
};

/** Whether there is a note's mark in what ops put in or, by their inverses, take away. */
export const withNotes = (ops: readonly Op[]): boolean => /"(?:foot|end)noteRef":/.test(JSON.stringify(ops));
