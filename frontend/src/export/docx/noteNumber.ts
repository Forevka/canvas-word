/** Put a note's own number in front of its text. The importer leaves it out, since the editor
 *  draws it itself; without it Word shows a note that has no number. */
export function numbered(body: string, ref: "w:footnoteRef" | "w:endnoteRef"): string {
  const mark = `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><${ref}/></w:r>`;
  // The first paragraph, which may be inside a content control.
  const p = /<w:p(?: [^>]*?)?(\/?)>(?:<w:pPr\/>|<w:pPr>.*?<\/w:pPr>)?/s.exec(body);
  if (!p) return body;
  const end = p.index + p[0].length;
  return p[1] ? `${body.slice(0, end - 2)}>${mark}</w:p>${body.slice(end)}` : body.slice(0, end) + mark + body.slice(end);
}
