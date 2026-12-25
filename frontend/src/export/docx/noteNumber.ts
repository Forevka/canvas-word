/** Put a note's own number in front of its text. The importer leaves it out, since the editor
 *  draws it itself; without it Word shows a note that has no number. */
export function numbered(body: string, ref: "w:footnoteRef" | "w:endnoteRef"): string {
  const mark = `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><${ref}/></w:r>`;
  const at = /^<w:p(?: [^>]*)?>(?:<w:pPr\/>|<w:pPr>.*?<\/w:pPr>)?/s.exec(body);
  return at && !at[0].endsWith("/>") ? body.slice(0, at[0].length) + mark + body.slice(at[0].length) : body;
}
