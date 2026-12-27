// The number of a note, a formula and a symbol are runs whose text stands for something else.
// They hold that and nothing more: the number is written anew when the notes change, and a file
// gets the note, the formula or the symbol instead of the text. What people type beside one must
// not become part of it. Versions before did that, so there are documents, and tabs still open,
// with such text in them; here it is told apart. No text changes, so all offsets stay.

import { DEFAULT_CHAR_STYLE } from "./defaults";
import type { Block, CharStyle, Document, Paragraph, Run, SectionPatch } from "./document";
import { BAND_CONTAINERS } from "./document";

const FORMULA = "\ufffc";

/** The note whose number this is. */
export const noteOf = (s: CharStyle | undefined): string | undefined =>
  s?.footnoteRef ? `footnote ${s.footnoteRef}` : s?.endnoteRef ? `endnote ${s.endnoteRef}` : undefined;

export const isMark = (s: CharStyle): boolean => !!(s.footnoteRef || s.endnoteRef || s.equation || s.symbol);

/** The text closest to `offset` that isn't a mark, before it if there is any. */
function textNear(runs: Run[], offset: number): CharStyle | undefined {
  let near: CharStyle | undefined;
  let at = 0;
  for (const r of runs) {
    if (at >= offset && near) break;
    if (r.text !== "" && !isMark(r.style)) near = r.style;
    at += r.text.length;
  }
  return near;
}

/** The style of a mark in `runs` as text at `offset` has it. */
export function besideMark(style: CharStyle, runs: Run[], offset: number): CharStyle {
  if (!isMark(style)) {
    if (!style.noteMark) return style;
    const { noteMark: _before, ...text } = style; // it stands before the number of a note
    return text;
  }
  const { footnoteRef, endnoteRef, noteMark: _own, equation: _, symbol, ...text } = style;
  const near = textNear(runs, offset);
  if (symbol) text.fontFamily = near?.fontFamily ?? DEFAULT_CHAR_STYLE.fontFamily;
  if (footnoteRef || endnoteRef) {
    delete text.verticalAlign;
    if (near) text.fontSizePx = near.fontSizePx;
    if (text.positionPx !== near?.positionPx) delete text.positionPx;
    if (text.charStyleId !== near?.charStyleId) delete text.charStyleId;
  }
  return text;
}

/** The number `n` that a note should have, of `count` notes. */
interface Expected {
  n: number;
  count: number;
}

/** Where the number of a note is in the text of its run. */
function numberIn(text: string, expected?: Expected): [from: number, to: number] {
  const found = /^\d+/.exec(text) ?? /\d+$/.exec(text) ?? /\d+/.exec(text);
  // An API may have given a sign instead, but nobody deletes a number and keeps the note.
  if (!found) return text.length <= 4 && !/\s/.test(text) ? [0, text.length] : [0, 0];
  const [digits] = found;
  const [from, to] = [found.index, found.index + digits.length];
  // Figures may have been typed right beside it, such as a year.
  const most = expected && (digits === text ? Math.max(99, 2 * expected.count) : expected.count);
  if (!expected || Number(digits) <= most!) return [from, to];
  const n = String(expected.n);
  if (from === 0 && digits.startsWith(n)) return [0, n.length];
  return digits.endsWith(n) ? [to - n.length, to] : [from, to];
}

/** The text of a run in pieces, and which of them are the mark. `goesOn`: the run before it is
 *  of the same note. */
function piecesOf({ text, style }: Run, goesOn: boolean, expected?: Expected): { text: string; mark: boolean }[] {
  if (noteOf(style)) {
    if (style.noteMark) return [{ text, mark: true }]; // of its own, and can be any text
    if (goesOn) return [{ text, mark: /^\d+$/.test(text) }];
    const [from, to] = numberIn(text, expected);
    return [{ text: text.slice(0, from), mark: false }, { text: text.slice(from, to), mark: true }, { text: text.slice(to), mark: false }];
  }
  let sign = FORMULA;
  if (style.equation) {
    if (text.length === 1) return [{ text, mark: true }];
  } else {
    const code = parseInt(style.symbol!.char, 16);
    sign = code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : "";
    if (sign === "" || !text.includes(sign)) sign = String.fromCodePoint(text.codePointAt(0) ?? 0);
  }
  const pieces: { text: string; mark: boolean }[] = [];
  text.split(sign).forEach((between, i) => {
    if (i > 0) {
      const last = pieces.at(-1);
      if (last?.mark) last.text += sign;
      else pieces.push({ text: sign, mark: true });
    }
    if (between !== "") pieces.push({ text: between, mark: false });
  });
  return pieces;
}

/** `runs` with the marks holding nothing but themselves; the same array if they do. `beside` is
 *  the note whose number they are put after, `expected` tells the number of each. */
export function partMarkRuns(runs: Run[], beside?: string, expected?: (note: string) => Expected | undefined): Run[] {
  if (!runs.some((r) => isMark(r.style))) return runs;
  const out: Run[] = [];
  let changed = false;
  let at = 0;
  let before = beside;
  for (const r of runs) {
    const note = noteOf(r.style);
    const pieces = isMark(r.style) ? piecesOf(r, note !== undefined && note === before, note === undefined ? undefined : expected?.(note)).filter((p) => p.text !== "") : [];
    if (!isMark(r.style) || (pieces.length === 1 && pieces[0]!.mark)) out.push(r);
    else {
      changed = true;
      const style = besideMark(r.style, runs, at);
      if (pieces.length === 0) out.push({ ...r, style });
      for (const p of pieces) out.push({ ...r, text: p.text, style: p.mark ? r.style : style });
    }
    if (r.text !== "") before = note;
    at += r.text.length;
  }
  return changed ? out : runs;
}

/** The document with one reference to each note: Word doesn't open a file with more. A number of
 *  which one digit is bold is one run again, and what else refers to the note is text. No text
 *  changes, so all offsets stay. */
export function withOneReference(doc: Document): Document {
  const seen = new Set<string>();
  const once = (p: Paragraph): Paragraph => {
    if (!p.runs.some((r) => noteOf(r.style))) return p;
    const runs: Run[] = [];
    let number: { note: string; at: number } | undefined; // the one that ends here
    for (const r of p.runs) {
      const note = noteOf(r.style);
      if (r.text === "" || note === undefined || !seen.has(note)) {
        if (r.text !== "") number = note === undefined || r.style.noteMark ? undefined : { note, at: runs.length };
        if (r.text !== "" && note !== undefined) seen.add(note);
        runs.push(r);
      } else if (number?.note === note && !r.style.noteMark) {
        runs[number.at] = { ...runs[number.at]!, text: runs[number.at]!.text + r.text };
      } else {
        const { footnoteRef: _f, endnoteRef: _e, noteMark: _m, ...style } = r.style;
        number = undefined;
        runs.push({ ...r, style });
      }
    }
    return { ...p, runs };
  };
  const blocks = mapParagraphs(doc.blocks, once);
  return blocks === doc.blocks ? doc : { ...doc, blocks };
}

/** `list` with each item through `fn`, or `list` itself if none changes. */
function mapped<T>(list: T[], fn: (item: T) => T): T[] {
  const next = list.map(fn);
  return next.some((item, i) => item !== list[i]) ? next : list;
}

function mapParagraphs(blocks: Block[], fn: (p: Paragraph) => Paragraph): Block[] {
  return mapped(blocks, (b): Block => {
    if (b.kind === "paragraph") {
      const p = fn(b);
      const props = p.style.sectionBreak && mapBands(p.style.sectionBreak.props, fn);
      return props && props !== p.style.sectionBreak!.props ? { ...p, style: { ...p.style, sectionBreak: { ...p.style.sectionBreak!, props } } } : p;
    }
    if (b.kind === "table") {
      const rows = mapped(b.rows, (row) => {
        const cells = mapped(row.cells, (cell) => {
          const inside = mapParagraphs(cell.blocks, fn);
          return inside === cell.blocks ? cell : { ...cell, blocks: inside };
        });
        return cells === row.cells ? row : { ...row, cells };
      });
      return rows === b.rows ? b : { ...b, rows };
    }
    if (b.kind === "shape" && b.text) {
      const inside = mapped(b.text.blocks, fn);
      return inside === b.text.blocks ? b : { ...b, text: { ...b.text, blocks: inside } };
    }
    return b;
  });
}

function mapBands<T extends SectionPatch>(section: T, fn: (p: Paragraph) => Paragraph): T {
  let next = section;
  for (const band of BAND_CONTAINERS) {
    const blocks = section[band];
    const now = blocks && mapParagraphs(blocks, fn);
    if (now !== blocks) next = { ...next, [band]: now };
  }
  return next;
}

/** Whether `text`, typed or put in as `style`, is a mark of its own. An editor from before gives
 *  what is typed after one the style of that. */
export function isNewMark(doc: Document, runs: Run[], text: string, style: CharStyle): boolean {
  const note = noteOf(style);
  if (note !== undefined) {
    let found = false;
    mapParagraphs(doc.blocks, (p) => ((found ||= p.runs.some((r) => r.text !== "" && noteOf(r.style) === note)), p));
    return !found;
  }
  if (style.equation) return text === FORMULA;
  const same = runs.find((r) => r.text !== "" && r.style.symbol?.font === style.symbol!.font && r.style.symbol.char === style.symbol!.char);
  return !same || text === same.text;
}

/** A document with no text in its marks; itself if there is none. */
export function partMarks(doc: Document): Document {
  const order: Record<string, number> = {};
  const count: Record<string, number> = { footnote: 0, endnote: 0 };
  let any = false;
  const look = (p: Paragraph): Paragraph => {
    for (const { style } of p.runs) {
      any ||= isMark(style);
      const note = noteOf(style);
      if (note !== undefined) order[note] ??= ++count[note.slice(0, note.indexOf(" "))]!;
    }
    return p;
  };
  const part = (p: Paragraph): Paragraph => {
    const runs = partMarkRuns(p.runs, undefined, (note) => (order[note] ? { n: order[note], count: count[note.slice(0, note.indexOf(" "))]! } : undefined));
    return runs === p.runs ? p : { ...p, runs, revision: p.revision + 1 };
  };
  try {
    mapParagraphs(doc.blocks, look);
    const blocks = any ? mapParagraphs(doc.blocks, part) : doc.blocks;
    const section = mapBands(doc.section, part);
    let next = blocks === doc.blocks && section === doc.section ? doc : { ...doc, blocks, section };
    for (const kind of ["footnotes", "endnotes"] as const) {
      for (const [id, paras] of Object.entries(doc[kind] ?? {})) {
        const now = mapped(paras, part);
        if (now !== paras) next = { ...next, [kind]: { ...next[kind], [id]: now } };
      }
    }
    return next;
  } catch {
    return doc; // it isn't made as it should be, which isn't for this to put right
  }
}
