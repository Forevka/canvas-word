// Ribbon icon set — hand-authored 16×16 SVGs (Fluent-like single-color
// strokes/fills on currentColor) so the toolbar carries no emoji glyphs.
// Pure data: each entry is an innerHTML-ready <svg> string.

const svg = (body: string): string =>
  `<svg viewBox="0 0 16 16" xmlns="http://www.w3.org/2000/svg" fill="none" stroke="currentColor" stroke-width="1.3" stroke-linecap="round" stroke-linejoin="round">${body}</svg>`;

const filled = (body: string): string =>
  `<svg viewBox="0 0 16 16" xmlns="http://www.w3.org/2000/svg" fill="currentColor">${body}</svg>`;

export const ICONS = {
  settings: svg(`<circle cx="8" cy="8" r="2.1"/><path d="M8 1.5v1.8M8 12.7v1.8M14.5 8h-1.8M3.3 8H1.5M12.6 3.4l-1.3 1.3M4.7 11.3l-1.3 1.3M12.6 12.6l-1.3-1.3M4.7 4.7 3.4 3.4"/>`),
  bookmark: svg(`<path d="M4 2.5h8v11l-4-3-4 3z"/>`),
  cite: svg(`<path d="M6.5 4.5C4.5 5 3.3 6.4 3.3 8.7M3.3 8.7h3v3.1h-3zM12.7 4.5c-2 .5-3.2 1.9-3.2 4.2M9.5 8.7h3v3.1h-3z"/>`),
  sources: svg(`<path d="M3 3v10M5.8 3v10M8.6 3.2l3.9 9.4M2 13.3h12"/>`),
  bibliography: svg(`<path d="M2.5 4h11M5.5 6.5h8M2.5 9.5h11M5.5 12h8"/>`),
  compare: svg(`<path d="M2.5 2.5h5v11h-5zM8.5 2.5h5v11h-5z"/><path d="M4 5.5h2M4 8h2M10 5.5h2M10 10.5h2"/>`),
  recipients: svg(`<circle cx="5.5" cy="5" r="2.2"/><path d="M1.5 13c0-3 1.6-4.5 4-4.5s4 1.5 4 4.5"/><path d="M10.5 3.2a2 2 0 0 1 0 3.9M11.5 8.8c1.9.4 3 1.8 3 4.2"/>`),
  mergeField: svg(`<path d="M5.5 4 2 8l3.5 4M10.5 4 14 8l-3.5 4"/><path d="M8 6v4M6 8h4"/>`),
  mergeRule: svg(`<path d="M8 2v3M8 5 3.5 9.5M8 5l4.5 4.5"/><path d="M1.5 9.5h4v4h-4zM10.5 9.5h4v4h-4z"/>`),
  mergePreview: svg(`<path d="M3 1.5h7l3 3v3M3 1.5v13h4"/><circle cx="10.5" cy="11" r="2.5"/><path d="m12.4 12.9 1.8 1.8"/>`),
  mergeFinish: svg(`<path d="M1.5 4.5h9v8h-9z"/><path d="m1.5 5 4.5 4 4.5-4"/><path d="M5 2.5h9.5v7.5"/>`),
  comment: svg(`<path d="M2.5 3.5h11v8H7l-3 2.5V11.5H2.5z"/>`),
  commentPrev: svg(`<path d="M2.5 3.5h11v8H7l-3 2.5V11.5H2.5z"/><path d="M10.5 7.5h-5M7.3 5.7 5.5 7.5l1.8 1.8"/>`),
  commentNext: svg(`<path d="M2.5 3.5h11v8H7l-3 2.5V11.5H2.5z"/><path d="M5.5 7.5h5M8.7 5.7l1.8 1.8-1.8 1.8"/>`),
  reviewPane: svg(`<path d="M2 2.5h12v11H2z"/><path d="M9.5 2.5v11M11.2 5.5h1.3M11.2 8h1.3"/>`),
  suggestionAccept: svg(`<path d="M3 2.5h7l3 3v8H3z"/><path d="m5.5 9 1.8 1.8L10.7 7"/>`),
  suggestionReject: svg(`<path d="M3 2.5h7l3 3v8H3z"/><path d="m6 7 4 4M10 7l-4 4"/>`),
  suggestionPrev: svg(`<path d="M3 2.5h7l3 3v8H3z"/><path d="M10.5 9h-5M7.3 7.2 5.5 9l1.8 1.8"/>`),
  suggestionNext: svg(`<path d="M3 2.5h7l3 3v8H3z"/><path d="M5.5 9h5M8.7 7.2 10.5 9l-1.8 1.8"/>`),
  spelling: svg(`<path d="m1.8 9.5 2.7-7 2.7 7M2.8 7h3.4"/><path d="M8.5 11.5 10.7 14l4-5.5"/><path d="M9 2.5v7M9 6.2c2-1.8 4-.6 4 1"/>`),
  language: svg(`<circle cx="8" cy="8" r="5.8"/><path d="M2.2 8h11.6M8 2.2c-3.4 3.4-3.4 8.2 0 11.6M8 2.2c3.4 3.4 3.4 8.2 0 11.6"/>`),
  print: svg(`<path d="M4.5 6V2h7v4M4.5 11.5H2.5V6h11v5.5h-2"/><path d="M4.5 9.5h7V14h-7z"/>`),
  wordCount: svg(`<path d="M2.5 3h11M2.5 6h11M2.5 9h6"/><path d="M4 11.5v3M6.5 11.5h2v1.5h-2v1.5h2M11 11.5h2v3h-2M11.5 13H13"/>`),
  undo: svg(`<path d="M5.5 3.5 2.5 6.5l3 3"/><path d="M2.5 6.5h7a4 4 0 0 1 0 8H6"/>`),
  redo: svg(`<path d="M10.5 3.5l3 3-3 3"/><path d="M13.5 6.5h-7a4 4 0 0 0 0 8H10"/>`),
  painter: svg(
    `<path d="M3 2.5h8v3H3z"/><path d="M11 4h2.5v3.5H7V10"/><path d="M6 10h2v4H6z"/>`,
  ),
  open: svg(`<path d="M1.5 4.5v8h11l2-5H4l-1.5 5"/><path d="M1.5 4.5l1-2h4l1 2h5v2"/>`),
  save: svg(`<path d="M2.5 2.5h9l2 2v9h-11z"/><path d="M5 2.5v3.5h5V2.5"/><path d="M4.5 13.5V9h7v4.5"/>`),
  link: svg(
    `<path d="M6.5 9.5 9.5 6.5"/><path d="M7.5 4.5 9 3a2.8 2.8 0 0 1 4 4l-1.5 1.5"/><path d="M8.5 11.5 7 13a2.8 2.8 0 0 1-4-4l1.5-1.5"/>`,
  ),
  share: svg(
    `<circle cx="12" cy="3.5" r="1.7"/><circle cx="4" cy="8" r="1.7"/><circle cx="12" cy="12.5" r="1.7"/><path d="M10.5 4.4 5.5 7.1"/><path d="M5.5 8.9l5 2.7"/>`,
  ),
  activity: svg(`<circle cx="8" cy="8" r="6"/><path d="M8 4.5V8l2.6 1.5"/>`),
  devtools: svg(`<path d="M6 5.5 3 8l3 2.5"/><path d="M10 5.5 13 8l-3 2.5"/><path d="M9 3.5 7 12.5"/>`),
  highlight: svg(
    `<path d="M3 13.5h4"/><path d="M5.5 11 11 4.5l2 2L7.5 13l-2.5.5z"/><path d="M10 5.5l2 2"/>`,
  ),
  bullets: filled(
    `<circle cx="3" cy="4" r="1.2"/><circle cx="3" cy="8" r="1.2"/><circle cx="3" cy="12" r="1.2"/><rect x="6" y="3.4" width="8" height="1.2" rx=".6"/><rect x="6" y="7.4" width="8" height="1.2" rx=".6"/><rect x="6" y="11.4" width="8" height="1.2" rx=".6"/>`,
  ),
  numbering: filled(
    `<text x="1.4" y="5.4" font-size="5" font-family="Arial" stroke="none">1</text><text x="1.4" y="9.6" font-size="5" font-family="Arial" stroke="none">2</text><text x="1.4" y="13.8" font-size="5" font-family="Arial" stroke="none">3</text><rect x="6" y="3.4" width="8" height="1.2" rx=".6"/><rect x="6" y="7.6" width="8" height="1.2" rx=".6"/><rect x="6" y="11.8" width="8" height="1.2" rx=".6"/>`,
  ),
  alignLeft: filled(
    `<rect x="2" y="3" width="12" height="1.2" rx=".6"/><rect x="2" y="6" width="8" height="1.2" rx=".6"/><rect x="2" y="9" width="12" height="1.2" rx=".6"/><rect x="2" y="12" width="8" height="1.2" rx=".6"/>`,
  ),
  alignCenter: filled(
    `<rect x="2" y="3" width="12" height="1.2" rx=".6"/><rect x="4" y="6" width="8" height="1.2" rx=".6"/><rect x="2" y="9" width="12" height="1.2" rx=".6"/><rect x="4" y="12" width="8" height="1.2" rx=".6"/>`,
  ),
  alignRight: filled(
    `<rect x="2" y="3" width="12" height="1.2" rx=".6"/><rect x="6" y="6" width="8" height="1.2" rx=".6"/><rect x="2" y="9" width="12" height="1.2" rx=".6"/><rect x="6" y="12" width="8" height="1.2" rx=".6"/>`,
  ),
  alignJustify: filled(
    `<rect x="2" y="3" width="12" height="1.2" rx=".6"/><rect x="2" y="6" width="12" height="1.2" rx=".6"/><rect x="2" y="9" width="12" height="1.2" rx=".6"/><rect x="2" y="12" width="12" height="1.2" rx=".6"/>`,
  ),
  lineSpacing: svg(
    `<path d="M3.5 3v10"/><path d="M2 4.5 3.5 3 5 4.5"/><path d="M2 11.5 3.5 13 5 11.5"/><path d="M8 4h6"/><path d="M8 8h6"/><path d="M8 12h6"/>`,
  ),
  image: svg(
    `<rect x="2" y="3" width="12" height="10" rx="1"/><circle cx="5.5" cy="6.5" r="1.2"/><path d="M2 11l3.5-3 3 2.5L11 8l3 3"/>`,
  ),
  // Arc-arrow (rotation): a ~300° clockwise arc with an arrowhead at the top — the
  // object rotate handle glyph.
  rotate: svg(`<path d="M12.5 5.2A5 5 0 1 0 13.4 9"/><path d="M13.7 2.8 12.7 5.6l-2.9-.7"/>`),
  shapes: svg(`<rect x="1.5" y="8" width="6" height="6" rx=".8"/><circle cx="11" cy="5" r="3.5"/>`),
  shapeRect: svg(`<rect x="2" y="4" width="12" height="8" rx="1"/>`),
  shapeRoundRect: svg(`<rect x="2" y="4" width="12" height="8" rx="3"/>`),
  shapeEllipse: svg(`<ellipse cx="8" cy="8" rx="6" ry="4.5"/>`),
  shapeTriangle: svg(`<path d="M8 2.5 14 13.5H2z"/>`),
  shapeDiamond: svg(`<path d="M8 2.5 14 8 8 13.5 2 8z"/>`),
  shapeRightArrow: svg(`<path d="M2 6h7V3.5L14 8 9 12.5V10H2z"/>`),
  shapeLeftArrow: svg(`<path d="M14 6H7V3.5L2 8l5 4.5V10h7z"/>`),
  shapeLine: svg(`<path d="M2.5 13.5 13.5 2.5"/>`),
  shapePentagon: svg(`<path d="M8 2 14 7 11.7 14 4.3 14 2 7z"/>`),
  shapeHexagon: svg(`<path d="M5 2 11 2 14 8 11 14 5 14 2 8z"/>`),
  shapeStar5: svg(`<path d="M8 2 9.4 6.1 13.7 6.2 10.3 8.7 11.5 12.9 8 10.4 4.5 12.9 5.7 8.7 2.3 6.2 6.6 6.1z"/>`),
  shapeParallelogram: svg(`<path d="M5 3 14 3 11 13 2 13z"/>`),
  shapeTrapezoid: svg(`<path d="M5 3 11 3 14 13 2 13z"/>`),
  shapeUpArrow: svg(`<path d="M8 2 13 7 10 7 10 14 6 14 6 7 3 7z"/>`),
  shapeDownArrow: svg(`<path d="M8 14 13 9 10 9 10 2 6 2 6 9 3 9z"/>`),
  shapeTextBox: svg(`<rect x="2" y="4" width="12" height="8" rx="1"/><path d="M5 7h6M5 9.3h4"/>`),
  // Group: two overlapping shapes bound by corner selection ticks. Ungroup: the same
  // pair pulled apart (F5 authoring, issue #244).
  group: svg(`<rect x="4.5" y="4.5" width="7" height="7" rx="1"/><path d="M1.5 3.5v-2h2M12.5 1.5h2v2M14.5 12.5v2h-2M3.5 14.5h-2v-2"/>`),
  ungroup: svg(`<rect x="1.5" y="6" width="6" height="6" rx="1"/><rect x="8.5" y="2" width="6" height="6" rx="1"/>`),
  shapeFill: svg(`<path d="M6 2.5 12.5 9 8 13.5a2 2 0 0 1-2.8 0L2.5 10.8a2 2 0 0 1 0-2.8z"/><path d="M12.5 11.5c1 1.2 1.5 2 1.5 2.6a1.2 1.2 0 0 1-2.4 0c0-.6.5-1.4 1.4-2.6z" fill="currentColor" stroke="none"/>`),
  table: svg(
    `<rect x="2" y="2.5" width="12" height="11" rx="1"/><path d="M2 6h12"/><path d="M2 9.7h12"/><path d="M6.5 2.5v11"/><path d="M10.7 2.5v11"/>`,
  ),
  pageBreak: svg(
    `<path d="M3 2.5h10v4H3z"/><path d="M3 13.5h10v-4H3z" /><path d="M2 8h2.4M6 8h1.6M9.6 8h1.6M13 8h1"/>`,
  ),
  header: svg(`<rect x="3" y="1.5" width="10" height="13" rx="1"/><path d="M5 4h6" stroke-width="2"/><path d="M5 8h6M5 10.5h6" opacity=".45"/>`),
  footer: svg(`<rect x="3" y="1.5" width="10" height="13" rx="1"/><path d="M5 12h6" stroke-width="2"/><path d="M5 5.5h6M5 8h6" opacity=".45"/>`),
  pageNumber: svg(`<rect x="3" y="1.5" width="10" height="13" rx="1"/><path d="M6.8 5.2 7.2 11M9.2 5.2 8.8 11M5.6 7h5M5.4 9.2h5"/>`),
  sectionBreak: svg(
    `<path d="M3 4h10"/><path d="M3 12h10"/><path d="M2 8h2.4M6 8h1.6M9.6 8h1.6M13 8h1"/><path d="M6 1.5h4M6 14.5h4"/>`,
  ),
  columns: svg(
    `<rect x="2" y="3" width="5" height="10" rx=".8"/><rect x="9" y="3" width="5" height="10" rx=".8"/>`,
  ),
  columnsOne: svg(`<rect x="3" y="3" width="10" height="10" rx=".8"/>`),
  watermark: svg(`<path d="M3 1.5h7l3 3v10H3z"/><path d="M5.3 11.6 9.6 6.8" stroke-width="2.4" opacity=".55"/>`),
  columnsThree: svg(`<rect x="1.5" y="3" width="3.2" height="10" rx=".6"/><rect x="6.4" y="3" width="3.2" height="10" rx=".6"/><rect x="11.3" y="3" width="3.2" height="10" rx=".6"/>`),
  columnsLeft: svg(`<rect x="2" y="3" width="3.4" height="10" rx=".8"/><rect x="7.4" y="3" width="6.6" height="10" rx=".8"/>`),
  columnsRight: svg(`<rect x="2" y="3" width="6.6" height="10" rx=".8"/><rect x="10.6" y="3" width="3.4" height="10" rx=".8"/>`),
  toc: filled(
    `<rect x="2" y="3" width="7" height="1.2" rx=".6"/><rect x="11.5" y="3" width="2.5" height="1.2" rx=".6"/><rect x="3.5" y="7" width="5.5" height="1.2" rx=".6"/><rect x="11.5" y="7" width="2.5" height="1.2" rx=".6"/><rect x="2" y="11" width="7" height="1.2" rx=".6"/><rect x="11.5" y="11" width="2.5" height="1.2" rx=".6"/>`,
  ),
  organizePages: svg(
    `<rect x="1.5" y="3" width="6" height="10" rx="1"/><rect x="8.5" y="3" width="6" height="10" rx="1"/><path d="M6 8h4"/><path d="M8.5 6.5 10 8 8.5 9.5"/>`,
  ),
  pageSetup: svg(
    `<rect x="3" y="2" width="10" height="12" rx="1"/><path d="M3 5h10"/><path d="M5.5 8h5M5.5 10.5h5"/>`,
  ),
  caption: svg(`<rect x="2.5" y="2" width="11" height="7.5" rx="1"/><path d="m4 8 2.5-2.5L8.5 7.5l1.5-1.5L12 8"/><path d="M4 12h2M8 12h4.5"/>`),
  captionList: svg(`<rect x="2" y="2.5" width="3.5" height="3" rx=".5"/><rect x="2" y="10" width="3.5" height="3" rx=".5"/><path d="M7.5 4h4M13.5 4h.2M7.5 11.5h4M13.5 11.5h.2"/>`),
  crossReference: svg(`<path d="M9.5 2H4a1 1 0 0 0-1 1v10a1 1 0 0 0 1 1h8a1 1 0 0 0 1-1V8"/><path d="M8 8.5 13.5 3M10.5 2.5h3.2v3.2"/>`),
  numberHeadings: svg(`<path d="M2.2 4 3.4 3v4M7 5h7M4 10.2 5.2 9.2v4M7.6 13.2h.1M9.2 10l1.2-.8v4M12.5 11.5H14"/>`),
  tocRefresh: svg(
    `<path d="M13 8a5 5 0 1 1-1.6-3.7"/><path d="M13 2.2V5h-2.8"/>`,
  ),
  rowAbove: svg(
    `<rect x="2" y="8" width="12" height="6" rx="1"/><path d="M8 8v6M2 11h12"/><path d="M8 5.5V1.5"/><path d="M6 3.5 8 1.5l2 2"/>`,
  ),
  rowBelow: svg(
    `<rect x="2" y="2" width="12" height="6" rx="1"/><path d="M8 2v6M2 5h12"/><path d="M8 10.5v4"/><path d="M6 12.5l2 2 2-2"/>`,
  ),
  colLeft: svg(
    `<rect x="8" y="2" width="6" height="12" rx="1"/><path d="M8 8h6M11 2v12"/><path d="M5.5 8h-4"/><path d="M3.5 6 1.5 8l2 2"/>`,
  ),
  colRight: svg(
    `<rect x="2" y="2" width="6" height="12" rx="1"/><path d="M2 8h6M5 2v12"/><path d="M10.5 8h4"/><path d="M12.5 6l2 2-2 2"/>`,
  ),
  deleteRow: svg(
    `<rect x="2" y="5" width="12" height="6" rx="1"/><path d="M6.2 5v6M9.8 5v6"/><path d="M11 1.5l3 3M14 1.5l-3 3"/>`,
  ),
  deleteCol: svg(
    `<rect x="5" y="2" width="6" height="12" rx="1"/><path d="M5 6.2h6M5 9.8h6"/><path d="M11.5 11.5l3 3M14.5 11.5l-3 3"/>`,
  ),
  deleteTable: svg(
    `<rect x="2" y="2.5" width="12" height="11" rx="1"/><path d="M2 6h12M6.5 2.5v11"/><path d="M9 9l4 4M13 9l-4 4"/>`,
  ),
  mergeCells: svg(
    `<rect x="2" y="3" width="12" height="10" rx="1"/><path d="M5.5 8h5"/><path d="M8.5 6.5 10.5 8l-2 1.5"/><path d="M2 3v10M14 3v10"/>`,
  ),
  unmergeCells: svg(
    `<rect x="2" y="3" width="12" height="10" rx="1"/><path d="M8 3v10"/><path d="M6.5 6.5 4.5 8l2 1.5"/><path d="M9.5 6.5 11.5 8l-2 1.5"/>`,
  ),
  wrapSquare: svg(
    `<rect x="2" y="5" width="5" height="5" rx=".8"/><path d="M2 2.5h12M9 5.5h5M9 8h5M2 12.5h12"/>`,
  ),
  wrapInline: svg(
    `<rect x="5" y="5" width="6" height="5" rx=".8"/><path d="M2 2.5h12M2 12.5h12"/>`,
  ),
  // Bring-to-front: a solid square lifted above an outlined one (z-order up).
  bringFront: svg(
    `<rect x="2.5" y="2.5" width="7" height="7" rx="1" fill="currentColor" stroke="none"/><rect x="6.5" y="6.5" width="7" height="7" rx="1"/>`,
  ),
  // Send-to-back: an outlined square dropped behind a solid one (z-order down).
  sendBack: svg(
    `<rect x="6.5" y="6.5" width="7" height="7" rx="1" fill="currentColor" stroke="none"/><rect x="2.5" y="2.5" width="7" height="7" rx="1"/>`,
  ),
  // Move-behind-text: a receded (dashed) shape with the text lines running in front.
  behindText: svg(
    `<rect x="5.5" y="4" width="8" height="8" rx="1" stroke-dasharray="2.3 1.5"/><path d="M2 6.5h10M2 9.5h8.5"/>`,
  ),
  // Move-in-front-of-text: a solid shape covering the text lines behind it.
  inFrontText: svg(
    `<path d="M2 6.5h6M2 9.5h6"/><rect x="5.5" y="4" width="8" height="8" rx="1" fill="currentColor" stroke="none"/>`,
  ),
  sdtText: svg(
    `<rect x="1.5" y="3.5" width="13" height="9" rx="1.5"/><path d="M5 6.2h6"/><path d="M8 6.2v4"/>`,
  ),
  sdtCheckbox: svg(
    `<rect x="1.5" y="3.5" width="13" height="9" rx="1.5"/><path d="M5.5 8l1.8 1.8L10.8 6"/>`,
  ),
  sdtDropdown: svg(
    `<rect x="1.5" y="3.5" width="13" height="9" rx="1.5"/><path d="M10.5 3.5v9"/><path d="M11.6 7l1.2 1.4L14 7"/><path d="M3.5 7h4.5"/>`,
  ),
  sdtDate: svg(
    `<rect x="2" y="3" width="12" height="11" rx="1.5"/><path d="M2 6.5h12"/><path d="M5 1.8v2.4M11 1.8v2.4"/><path d="M4.5 9.5h2M9.5 9.5h2M4.5 12h2"/>`,
  ),
  sdtRemove: svg(
    `<rect x="1.5" y="3.5" width="13" height="9" rx="1.5" stroke-dasharray="2.5 1.8"/><path d="M6 6l4 4M10 6l-4 4"/>`,
  ),
  sdtProps: svg(
    `<rect x="1.5" y="3.5" width="13" height="9" rx="1.5"/><path d="M8 6.2v.2"/><path d="M8 8v2.3"/>`,
  ),
  find: svg(`<circle cx="7" cy="7" r="4.5"/><path d="M10.5 10.5 14 14"/>`),
  stylePencil: svg(`<path d="M3 13l.8-3L10.5 3.3a1.5 1.5 0 0 1 2.2 2.2L6 12.2 3 13z"/><path d="M9.5 4.5l2 2"/>`),
  styleNew: svg(`<path d="M8 3v10M3 8h10"/>`),
  cut: svg(`<circle cx="4" cy="11.5" r="2"/><circle cx="12" cy="11.5" r="2"/><path d="M5.4 10.1 13 2.5M10.6 10.1 3 2.5"/>`),
  copy: svg(`<rect x="5" y="5" width="8" height="9" rx="1"/><path d="M3 11V2.5h7"/>`),
  paste: svg(`<rect x="3" y="3" width="10" height="11" rx="1"/><path d="M5.5 3V2h5v1"/><path d="M6 3h4"/>`),
  clearFormat: svg(`<path d="M5 13h7"/><path d="M9.5 3.5 6 13"/><path d="M3.5 3.5h8"/><path d="M11 9.5l3 3M14 9.5l-3 3"/>`),
  indentIncrease: filled(`<path d="M2 3.5h12v1.2H2zM6 6.7h8v1.2H6zM6 9.9h8v1.2H6zM2 13.1h12v1.2H2z" stroke="none"/><path d="M2 6.4l2.6 2.1L2 10.6z" stroke="none"/>`),
  indentDecrease: filled(`<path d="M2 3.5h12v1.2H2zM6 6.7h8v1.2H6zM6 9.9h8v1.2H6zM2 13.1h12v1.2H2z" stroke="none"/><path d="M4.6 6.4 2 8.5l2.6 2.1z" stroke="none"/>`),
  sort: svg(`<path d="M4 3v10M2.3 11l1.7 2 1.7-2"/><path d="M8 4h6M8 7h4M8 10h2"/>`),
  shading: svg(`<path d="M8 2.5 12.5 7a3.2 3.2 0 1 1-4.5-4.5z" transform="rotate(45 8 7)"/><path d="M3 13.5h10"/>`),
  borders: svg(`<rect x="2" y="2.5" width="12" height="11" rx=".5"/><path d="M2 8h12M8 2.5v11"/>`),
  replace: svg(`<path d="M2.5 4.5h7l-2-2M9.5 4.5l-2 2"/><path d="M13.5 11.5h-7l2-2M6.5 11.5l2 2"/>`),
  select: svg(`<path d="M2.5 2.5h3M10.5 2.5h3M2.5 13.5h3M10.5 13.5h3M2.5 2.5v3M2.5 10.5v3M13.5 2.5v3M13.5 10.5v3"/><path d="M6.5 8h3M8 6.5v3"/>`),
  multilevel: filled(`<path d="M2 3.4h2v1.2H2zM5.5 3.4h8.5v1.2H5.5zM4 7.4h2v1.2H4zM7.5 7.4h6.5v1.2H7.5zM6 11.4h2v1.2H6zM9.5 11.4h4.5v1.2H9.5z" stroke="none"/>`),
  marks: svg(`<path d="M11.5 3.5H7a2.5 2.5 0 0 0 0 5h1.5"/><path d="M9 3.5v9M11.5 3.5v9"/>`),
  textEffects: svg(`<path d="M4 12.5 7 4l3 8.5M5 9.5h4"/><path d="M11.5 4.5l.7 1.4 1.4.2-1 1 .2 1.4-1.3-.7-1.3.7.2-1.4-1-1 1.4-.2z" fill="currentColor" stroke="none"/>`),
  outline: svg(`<rect x="2" y="2.5" width="12" height="11" rx="1"/><path d="M6 2.5v11"/><path d="M8 5.5h4M8 8h4M8 10.5h3"/>`),
  ruler: svg(`<rect x="1.5" y="5" width="13" height="6" rx="1"/><path d="M4 5v2.2M6.5 5v3M9 5v2.2M11.5 5v3"/>`),
  rulerV: svg(`<rect x="5" y="1.5" width="6" height="13" rx="1"/><path d="M5 4h2.2M5 6.5h3M5 9h2.2M5 11.5h3"/>`),
  grid: svg(`<rect x="2.5" y="2.5" width="11" height="11" rx="1"/><path d="M6 2.5v11M10 2.5v11M2.5 6h11M2.5 10h11"/>`),
  snap: svg(`<path d="M4 2.5v5a4 4 0 0 0 8 0v-5"/><path d="M4 2.5h2.5v5M12 2.5H9.5v5"/>`),
  trash: svg(`<path d="M3 4.5h10"/><path d="M5.5 4.5V3h5v1.5"/><path d="M4 4.5l.8 9h6.4l.8-9"/><path d="M6.5 7v4M9.5 7v4"/>`),
  filter: svg(`<path d="M2.5 3.5h11l-4.2 5v4l-2.6 1.3v-5.3z"/>`),
  symbol: svg(`<path d="M2.5 13h4v-1.5a4.5 4.5 0 1 1 3 0V13h4"/>`),
} as const;

export type IconName = keyof typeof ICONS;
