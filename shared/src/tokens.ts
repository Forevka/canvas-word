// "{page}", "{pages}", "{date}": letters in the document for what layout puts there on each page.
// Nobody sees them, so for the caret, deleting, copying and reading aloud each is one thing.

import type { Document, FieldSpec, Paragraph, Run } from "./model/document";
import { bandParagraphIds, textOfRuns } from "./model/text";

/** Such a token, wherever it stands: see `tokensIn` for whether it is one. */
export const TOKEN = /\{(?:page(?::(?:arabic|[rR]oman|[aA]lpha))?|pages|sectionpages|date|time)\}/g;

export interface Token {
  start: number;
  end: number;
  text: string;
  /** What its field says about it. */
  spec?: FieldSpec | undefined;
}

/** The tokens of a paragraph. In the text they belong to a field, and without one somebody typed
 *  the letters; in a header or footer they need none. */
export function tokensIn(doc: Document, p: Paragraph): Token[] {
  if (!p.runs.some((r) => r.text.includes("{"))) return [];
  const inBand = bandParagraphIds(doc).has(p.id);
  const out: Token[] = [];
  for (const m of textOfRuns(p.runs).matchAll(TOKEN)) {
    let at = 0;
    const id = p.runs.find((r) => (at += r.text.length) > m.index)?.style.fieldId;
    const field = id !== undefined ? doc.fields?.[id] : undefined;
    if (field || inBand) out.push({ start: m.index, end: m.index + m[0].length, text: m[0], spec: field?.spec });
  }
  return out;
}

const NAMES: Record<string, string> = { page: "page number", pages: "number of pages", sectionpages: "number of pages", date: "date", time: "time" };
/** What a token is called where there is no page to take its number from. */
export const tokenName = (token: string): string => NAMES[/\w+/.exec(token)?.[0] ?? ""] ?? token;

/** Runs of a paragraph with the names of its tokens, for reading aloud and for a list of changes. */
export function withTokenNames(doc: Document, p: Paragraph, runs: Run[] = p.runs, name: (token: string) => string = tokenName): Run[] {
  if (!runs.some((r) => r.text.includes("{"))) return runs;
  const inBand = bandParagraphIds(doc).has(p.id);
  return runs.map((r) => (inBand || (r.style.fieldId !== undefined && doc.fields?.[r.style.fieldId]) ? { ...r, text: r.text.replace(TOKEN, (token) => name(token)) } : r));
}

/** `changed` with the tokens as they were in `text`, which is as long. */
export const keepTokens = (text: string, changed: string): string =>
  [...text.matchAll(TOKEN)].reduce((s, m) => s.slice(0, m.index) + m[0] + s.slice(m.index + m[0].length), changed);
