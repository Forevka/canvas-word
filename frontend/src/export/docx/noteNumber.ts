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

/** The w:id of every footnote, or of every endnote. Word takes whole numbers only and calls the
 *  file damaged otherwise. Notes of an opened file keep theirs ("fn3" is 3); those made here
 *  have ids of our own, and get the numbers that are left. */
export function noteDocxIds(notes: Record<string, unknown> | undefined, prefix: "fn" | "en"): Map<string, number> {
  const out = new Map<string, number>();
  const own: string[] = [];
  for (const id of Object.keys(notes ?? {})) {
    const docxId = id.startsWith(prefix) ? id.slice(prefix.length) : "";
    if (/^[1-9]\d{0,8}$/.test(docxId)) out.set(id, Number(docxId));
    else own.push(id);
  }
  let next = Math.max(0, ...out.values());
  for (const id of own) out.set(id, ++next);
  return out;
}
