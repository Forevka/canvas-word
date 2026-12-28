import { holdsEmptyField, paragraphsOf, resolveReferences, textOfRuns, tokensIn, toModelOffset, type Document, type Paragraph, type Run, type StruckText } from "@cw/shared";

export interface FindQuery {
  q: string;
  matchCase: boolean;
  wholeWord: boolean;
}

export interface Match {
  blockId: string;
  start: number;
  end: number;
}

const isWordChar = (c: string | undefined): boolean => c !== undefined && /[\p{L}\p{N}]/u.test(c);

/** Where each letter is that isn't the place of an empty field. */
function placesSeen(runs: readonly Run[]): number[] {
  const seen: number[] = [];
  let at = 0;
  for (const r of runs) for (let i = 0; i < r.text.length; i++, at++) if (!holdsEmptyField(r)) seen.push(at);
  return seen;
}

/** Every place of a text: in the body with its tables and text boxes, then in headers and footers,
 *  then in notes. `isShown` leaves out what is on no page, such as the first page's header when
 *  it is turned off, and `struck` says where text is suggested as deleted, which isn't found. */
export function findMatches(doc: Document, { q, matchCase, wholeWord }: FindQuery, isShown: (p: Paragraph) => boolean = () => true, struck?: StruckText): Match[] {
  const matches: Match[] = [];
  if (q.length === 0) return matches;
  // Lower case can be longer ("İ"), which would shift what comes after it.
  const fold = (s: string): string => (matchCase ? s : [...s].map((c) => (c.toLowerCase().length === c.length ? c.toLowerCase() : c)).join(""));
  const needle = fold(q);
  // What is read is searched; where it is, is a place in the model.
  const { doc: shown, ranges } = resolveReferences(doc, struck);
  for (const p of paragraphsOf(shown)) {
    let text = textOfRuns(p.runs);
    // Nobody sees the letters of a page number, so they aren't found.
    for (const t of tokensIn(shown, p)) text = text.slice(0, t.start) + "\0".repeat(t.end - t.start) + text.slice(t.end);
    // Nor is there anything to see where a field shows nothing: the words around it are one text.
    const seen = p.runs.some(holdsEmptyField) ? placesSeen(p.runs) : undefined;
    if (seen) text = seen.map((at) => text[at]).join("");
    const hay = fold(text);
    let from = 0;
    for (;;) {
      const i = hay.indexOf(needle, from);
      if (i < 0) break;
      const end = i + needle.length;
      const ok = !wholeWord || (!isWordChar(text[i - 1]) && !isWordChar(text[end]));
      if (ok) {
        if (matches.at(-1)?.blockId !== p.id && !isShown(p)) break;
        const differ = ranges.get(p.id);
        const [start, stop] = [toModelOffset(differ, seen ? seen[i]! : i), toModelOffset(differ, seen ? seen[end - 1]! + 1 : end, true)];
        if (struck?.get(p.id)?.some((s) => s.start < stop && s.end > start)) {
          from = i + 1;
          continue;
        }
        matches.push({ blockId: p.id, start, end: stop });
      }
      from = end;
    }
  }
  return matches;
}
