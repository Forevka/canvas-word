import type { Stretch } from "../review/struck";
import { paragraphsOf, resolveReferences, textOfRuns, tokensIn, toModelOffset, type Document, type Paragraph } from "@cw/shared";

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

/** Every place of a text: in the body with its tables and text boxes, then in headers and footers,
 *  then in notes. `isShown` leaves out what is on no page, such as the first page's header when
 *  it is turned off, and `struckIn` says where text is suggested as deleted, which isn't found. */
export function findMatches(doc: Document, { q, matchCase, wholeWord }: FindQuery, isShown: (p: Paragraph) => boolean = () => true, struckIn: (blockId: string) => Stretch[] = () => []): Match[] {
  const matches: Match[] = [];
  if (q.length === 0) return matches;
  // Lower case can be longer ("İ"), which would shift what comes after it.
  const fold = (s: string): string => (matchCase ? s : [...s].map((c) => (c.toLowerCase().length === c.length ? c.toLowerCase() : c)).join(""));
  const needle = fold(q);
  // What is read is searched; where it is, is a place in the model.
  const { doc: shown, ranges } = resolveReferences(doc);
  for (const p of paragraphsOf(shown)) {
    let text = textOfRuns(p.runs);
    // Nobody sees the letters of a page number, so they aren't found.
    for (const t of tokensIn(shown, p)) text = text.slice(0, t.start) + "\0".repeat(t.end - t.start) + text.slice(t.end);
    const hay = fold(text);
    let from = 0;
    let struck: Stretch[] | undefined;
    for (;;) {
      const i = hay.indexOf(needle, from);
      if (i < 0) break;
      const end = i + needle.length;
      const ok = !wholeWord || (!isWordChar(text[i - 1]) && !isWordChar(text[end]));
      if (ok) {
        if (matches.at(-1)?.blockId !== p.id && !isShown(p)) break;
        const differ = ranges.get(p.id);
        const [start, stop] = [toModelOffset(differ, i), toModelOffset(differ, end, true)];
        struck ??= struckIn(p.id);
        if (struck.some((s) => s.start < stop && s.end > start)) {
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
