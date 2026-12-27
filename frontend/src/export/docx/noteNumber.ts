import { noteFromFile } from "@cw/shared";

/** Goes behind each run that stands before the number of its note (CharStyle.noteMark), until `numbered` puts that there. */
export const BEHIND_THIS = "<!--number-->";
export const withoutPlaces = (body: string): string => body.replaceAll(BEHIND_THIS, "");

/** Put a note's own number in front of its text, raised, in the text's font and size. The importer leaves
 *  it out, since the editor draws it itself; without it Word shows a note that has no number. A space
 *  goes after it if the note was made here and doesn't begin with a space or a tab. What a file has in
 *  front of the number, such as a bracket, stays there. */
export function numbered(body: string, ref: "w:footnoteRef" | "w:endnoteRef", id: string): string {
  const text = /<w:r(?: [^>]*)?>(?:<w:rPr>(.*?)<\/w:rPr>)?(<w:tab\/>|<w:t(?: [^>]*)?>\s)?/s.exec(body);
  const look = (text?.[1]?.match(/<w:(?:rFonts|color|kern|sz|szCs)(?: [^>]*)?\/>/g) ?? []).join("");
  const space = text?.[2] || noteFromFile(id) ? "" : `<w:r>${look ? `<w:rPr>${look}</w:rPr>` : ""}<w:t xml:space="preserve"> </w:t></w:r>`;
  const mark = `<w:r><w:rPr>${look}<w:vertAlign w:val="superscript"/></w:rPr><${ref}/></w:r>${space}`;
  const last = body.lastIndexOf(BEHIND_THIS);
  if (last >= 0) return withoutPlaces(body.slice(0, last)) + mark + body.slice(last + BEHIND_THIS.length);
  // The first paragraph, which may be inside a content control.
  const p = /<w:p(?: [^>]*?)?(\/?)>(?:<w:pPr\/>|<w:pPr>.*?<\/w:pPr>)?/s.exec(body);
  if (!p) return body;
  const end = p.index + p[0].length;
  return p[1] ? `${body.slice(0, end - 2)}>${mark}</w:p>${body.slice(end)}` : body.slice(0, end) + mark + body.slice(end);
}

/** The w:id of each note. One from a file ("fn2") keeps its number; one made here has an id of
 *  the editor's own, and Word takes nothing but numbers. */
export function noteNumbers(...notes: (Record<string, unknown> | undefined)[]): Map<string, number> {
  const ids = new Map<string, number>();
  for (const all of notes) {
    const keys = Object.keys(all ?? {});
    const fromFile = (key: string): number => Number(/^(?:fn|en)([1-9]\d{0,8})$/.exec(key)?.[1] ?? 0);
    let next = Math.max(0, ...keys.map(fromFile));
    for (const key of keys) ids.set(key, fromFile(key) || ++next);
  }
  return ids;
}
