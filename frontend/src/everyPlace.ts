// A document with something in every place that a document has, for tests that put something
// else there. `Required` sees to it that a new place gets into it.
import {
  BIBLIOGRAPHY_BLOCK, CARRIED_OBJECT, DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE,
  type Block, type CellBorder, type CharStyle, type CustomBlock, type Document, type EquationBlock, type FieldDef, type ImageBlock, type ListLevel, type MathEquation, type MathNode,
  type NamedStyle, type ObjectSpacing, type Op, type Paragraph, type ParaStyle, type ReviewLayer, type SdtProps, type Suggestion, type SectionPatch, type SectionProps, type ShapeBlock, type TableBlock, type TableCell, type TableStyle, type Watermark,
} from "@cw/shared";

const border: Required<CellBorder> = { color: "#112233", widthPx: 1, style: "double", spacePx: 2 };
const own = (id: string) => ({ id, revision: 0, fieldId: "custom", sdtPath: ["control"] });
const say = (text: string): MathNode => ({ type: "ident", text, variant: "bold" });
const math: { [T in MathNode["type"]]: Required<Extract<MathNode, { type: T }>> } = {
  row: { type: "row", children: [say("a")] }, ident: { type: "ident", text: "x", variant: "italic" }, number: { type: "number", text: "2", variant: "bold" },
  op: { type: "op", text: "+", stretchy: false, form: "infix", variant: "bold" }, text: { type: "text", text: "if" }, space: { type: "space", widthEm: 1 },
  frac: { type: "frac", num: say("n"), den: say("d"), bevelled: false, thickness: "normal" }, script: { type: "script", base: say("x"), sub: say("i"), sup: say("j") },
  radical: { type: "radical", radicand: say("r"), index: say("3") }, fenced: { type: "fenced", open: "(", close: ")", separators: ",", child: say("f") },
  limit: { type: "limit", base: say("lim"), under: say("0"), over: say("1"), accent: false, accentUnder: false },
  nary: { type: "nary", op: "\u2211", sub: say("i"), sup: say("n"), body: say("i"), hideOp: false, around: false }, matrix: { type: "matrix", rows: [[say("m"), say("o")]], colAlign: ["left", "right"], equations: "aligned" },
  phantom: { type: "phantom", child: say("p") }, unknown: { type: "unknown", omml: "<m:r/>", mathml: "<mi/>" },
};
const equation: MathEquation = { root: { type: "row", children: Object.values(math) }, display: false };

const char: Required<Omit<CharStyle, "footnoteRef" | "endnoteRef" | "noteMark" | "equation" | "symbol" | "hidden" | "fieldId">> = {
  ...DEFAULT_CHAR_STYLE, fontFamily: "Arial", fontFamilyComplexScript: "Arial", fontFamilyEastAsia: "SimSun", lang: { val: "en-US", eastAsia: "zh-CN", bidi: "ar-SA" }, noProof: true, bold: true,
  italic: true, underline: true, underlineStyle: "wave", underlineColor: "#ff0000", strikethrough: true, letterSpacingPx: 1, highlightColor: "#ffff00", highlightCleared: false, verticalAlign: "super",
  link: "https://example.com", sdtPath: ["control"], charStyleId: "Strong", rtl: false, doubleStrikethrough: false, positionPx: 2, kerningMinPx: 8, widthScalePct: 90, emphasisMark: "dot",
  outline: true, shadow: true, emboss: false, imprint: false, runBorder: border, fitTextPx: 80, caps: false, smallCaps: true, snapToGrid: true, carried: { "w:rFonts": '<w:rFonts w:asciiTheme="minorHAnsi"/>', fonts: "Arial|Arial|SimSun", theme: "1" },
};
const run = (text: string, more: Partial<CharStyle> = {}) => ({ text, style: { ...DEFAULT_CHAR_STYLE, ...more } });
const field = (id: string, text: string) => run(text, { fieldId: id });
const paragraph = (id: string, runs: Paragraph["runs"], style: Partial<ParaStyle> = {}): Paragraph => ({ kind: "paragraph", id, revision: 0, runs, style: { ...DEFAULT_PARA_STYLE, ...style } });

const para: Required<Omit<ParaStyle, "sectionBreak" | "tocEntry">> = {
  ...DEFAULT_PARA_STYLE, carried: { "w:framePr": "<w:framePr/>" }, direction: "ltr", lineRule: "atLeast", lineHeightPx: 20, spaceBeforeAuto: false, spaceAfterAuto: false, indentFirstLinePx: 5, indentLeftPx: 10,
  indentRightPx: 5, keepWithNext: true, keepLinesTogether: true, contextualSpacing: true, pageBreakBefore: false, pageBreakOnly: "line", markShown: false, list: { listId: "list", level: 1 }, listCleared: false, namedStyle: "Heading1", outlineLevel: 1,
  columnBreakBefore: false, tabStops: [{ posPx: 100, align: "right", leader: "dot", cleared: false }], borders: { top: border, right: border, bottom: border, left: border, between: border },
  bordersCleared: false, shading: "#eeeeee", shadingCleared: false, widowControl: true, suppressLineNumbers: false, textAlignment: "center", mirrorIndents: false, adjustRightInd: true, snapToGrid: true,
  suppressAutoHyphens: true, kinsoku: true, overflowPunct: true, wordWrap: true, topLinePunct: false, autoSpaceDE: true, autoSpaceDN: true,
};

const anchor: Required<NonNullable<ImageBlock["anchor"]>> = { behind: false, offsetXPx: 5, offsetYPx: 5, relFromH: "margin", relFromV: "paragraph", decorative: false, z: 1 };
const drawingId = { anchorId: "00000001", editId: "00000002" };
export const PIXEL = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";
const spacing: Required<ObjectSpacing> = {
  spaceBeforePx: 5, spaceAfterPx: 5, lineHeight: 1.5, lineRule: "atLeast", lineHeightPx: 20, spaceBeforeAuto: false, spaceAfterAuto: false, fontFamily: "Arial", fontSizePx: 12, effectAbovePx: 1, effectBelowPx: 1,
};
const image: Required<ImageBlock> = {
  ...own("image"), kind: "image", src: PIXEL, mediaId: "m1", externalSrc: "https://example.com/a.png", widthPx: 40, heightPx: 30, crop: { left: 0.1, top: 0, right: 0, bottom: 0 }, alt: "A dot",
  align: "center", rotation: 10, wrap: "square", anchor, drawingId, spacing, carried: { "wp:align": "center" },
};
const shape = (id: string): ShapeBlock => ({ kind: "shape", id, revision: 0, geometry: { preset: "ellipse" }, widthPx: 20, heightPx: 20, align: "left" });
const shapes: Required<ShapeBlock> = {
  ...own("shape"), kind: "shape",
  geometry: {
    preset: "roundRect", adjust: { adj: 0.2 },
    custom: { segments: [{ type: "moveTo", x: 0, y: 0 }, { type: "lineTo", x: 1, y: 0 }, { type: "cubicBezierTo", x1: 1, y1: 0, x2: 1, y2: 1, x: 0, y: 1 }, { type: "close" }] },
  },
  group: {
    children: [{ xPx: 1, yPx: 1, shape: { ...shape("child"), fill: { none: true }, stroke: { none: true } } }], childOffsetXPx: 0, childOffsetYPx: 0, childExtentXPx: 50, childExtentYPx: 50,
  },
  fill: { color: "#ff0000" }, stroke: { color: "#00ff00", widthPt: 1, dash: "dash" }, text: { blocks: [paragraph("boxed", [run("In a box")])], insetsPx: { left: 1, top: 2, right: 3, bottom: 4 }, anchor: "b" }, widthPx: 100, heightPx: 60, alt: "A box", align: "left",
  rotation: 5, wrap: "square", anchor, drawingId, spacing, carried: { "wp:align": "left" },
};

const cell = (id: string, more: Partial<TableCell> = {}): TableCell => ({ id, blocks: [paragraph(`${id}-text`, [run(id)])], ...more });
const fullCell: Required<TableCell> = {
  id: "cell", blocks: [paragraph("in-cell", [run("cell")])], colSpan: 1, rowSpan: 1, shading: "#dddddd", shadingCleared: false, borders: { top: border, right: border, bottom: border, left: border },
  margin: { top: 1, right: 2, bottom: 1, left: 2 }, preferredWidth: { px: 100, type: "abs" }, vAlign: "center", textDirection: "lrTb", noWrap: false, fitText: false, hideMark: false,
};
const table: Required<TableBlock> = {
  ...own("table"), kind: "table", carried: { "w:tblLayout": "<w:tblLayout/>" },
  rows: [
    { cells: [fullCell, cell("b", { textDirection: "tbRl" })], props: { carried: { "w:jc": '<w:jc w:val="center"/>' }, height: { value: 30, rule: "atLeast" }, cantSplit: true, repeatHeader: true } },
    { cells: [cell("c", { colSpan: 2 })] },
  ],
  colFractions: [0.5, 0.5], widthMode: "fixed", preferredWidth: { type: "px", value: 300 }, align: "center", indentPx: 5, bidiVisual: false, overlap: "never", caption: "Sums", description: "All sums",
  defaultBorders: { top: border, right: border, bottom: border, left: border, insideH: border, insideV: border }, defaultShading: "#fafafa", defaultCellMargin: { top: 1, right: 2, bottom: 1, left: 2 },
  styleId: "Grid", condOverrides: { firstRow: true, lastRow: false, firstCol: true, lastCol: false, bandRows: true, bandCols: false },
};
const equations: Required<EquationBlock> = { ...own("equation"), kind: "equation", equation: { ...equation, display: true }, align: "center", scale: 1.2, spacing };
const custom: Required<CustomBlock> = {
  ...own("custom"), kind: "custom", customType: CARRIED_OBJECT, spacing,
  data: {
    label: "Chart", alt: "A chart", widthPx: 50, heightPx: 40, align: "left", xml: '<w:drawing r:id="rId1"/>',
    parts: { rId1: { path: "charts/chart1.xml", contentType: "application/xml", relType: "chart", text: "<c/>", base64: "AA==", parts: {} } },
  },
};

const columns = { count: 2, gapPx: 20, sep: true, cols: [{ widthPx: 200, spaceAfterPx: 20 }, { widthPx: 300, spaceAfterPx: 0 }] };
const edge = { style: "single", widthPx: 1, color: "#000000", spacePx: 4 } as const;
const band = (id: string): Block[] => [paragraph(id, [field("page", "{page}"), run(" of "), field("pages", "{pages}")])];
const bands = (at: string) => ({ header: band(`${at}h`), footer: band(`${at}f`), headerFirst: band(`${at}h1`), headerEven: band(`${at}h2`), footerFirst: band(`${at}f1`), footerEven: band(`${at}f2`) });
const patch: Required<SectionPatch> = {
  carried: { "w:docGrid": "<w:docGrid/>" }, pageWidthPx: 700, pageHeightPx: 900, marginPx: { top: 60, right: 60, bottom: 60, left: 60 }, columns, pageNumberStart: 3, pageNumberFormat: "roman", pageColorHex: "#ffffee",
  pageBorders: { top: edge, right: edge, bottom: edge, left: edge, offsetFrom: "text" }, headerDistancePx: 30, footerDistancePx: 30,
  lineNumbering: { countBy: 2, start: 1, restart: "newPage", distancePx: 10 }, ...bands("s"),
};
const section: Required<SectionProps> = { ...patch, columns, breakType: "continuous", ...bands("d") };

const level: Required<ListLevel> = { format: "lowerRoman", text: "%1.%2)", bulletChar: "\u2022", indentLeftPx: 20, hangingPx: 10, start: 2, markerStyle: { bold: true }, carried: { "w:suff": '<w:suff w:val="space"/>' } };
const heading: Required<NamedStyle> = { id: "Heading1", name: "heading 1", type: "paragraph", basedOn: "Normal", char: { bold: true, fontSizePx: 20 }, para: { outlineLevel: 0, spaceBeforePx: 10 }, carried: { "w:qFormat": "<w:qFormat/>" } };
const tableStyle: Required<TableStyle> = {
  id: "Grid", name: "Grid", basedOn: "Plain", conds: { firstRow: { char: { bold: true }, para: { align: "center" }, shading: "#cccccc", borders: { bottom: border }, margin: { top: 1, right: 1, bottom: 1, left: 1 } } },
  rowBandSize: 1, colBandSize: 1, carried: { "w:tblInd": "<w:tblInd/>" },
};
const control: Required<SdtProps> = {
  carried: { "w:id": '<w:id w:val="1"/>' }, type: "dropDown", alias: "Choice", tag: "choice", placeholder: false, prompt: "Choose", temporary: false, listItems: [{ display: "One", value: "1" }], dateFormat: "yyyy", checked: true,
  checkedSymbol: { font: "MS Gothic", val: "2612" }, uncheckedSymbol: { font: "MS Gothic", val: "2610" }, lockContent: false, lockControl: false,
  object: { xml: '<w:object r:id="rId1"/>', parts: { rId1: { path: "word/embeddings/oleObject1.bin", contentType: "application/octet-stream", relType: "oleObject", text: "", base64: "AA==", parts: {} } } },
};
const specs: { [T in NonNullable<FieldDef["spec"]>["type"]]: Required<Extract<NonNullable<FieldDef["spec"]>, { type: T }>> } = {
  PAGE: { type: "PAGE", numFmt: "arabic" }, NUMPAGES: { type: "NUMPAGES", numFmt: "arabic", ofSection: true }, DATE: { type: "DATE", format: "yyyy" }, TIME: { type: "TIME", format: "HH:mm" },
  IF: { type: "IF", operandA: "1", op: "=", operandB: "1", trueRuns: [run("yes")], falseRuns: [run("no")] }, REF: { type: "REF", bookmark: "_Ref1", show: "fullNumber" }, PAGEREF: { type: "PAGEREF", bookmark: "_Ref1" },
  SEQ: { type: "SEQ", label: "Figure", numFmt: "Roman", resetLevel: 1, start: 2, repeat: true }, STYLEREF: { type: "STYLEREF", level: 1, style: "heading 1", number: true, show: "number", last: true }, NOTEREF: { type: "NOTEREF", bookmark: "_Ref2", superscript: true },
  MERGEFIELD: { type: "MERGEFIELD", name: "City" },
  CITATION: { type: "CITATION", items: [{ tag: "Doe", locator: "12", prefix: "see ", suffix: ", too", suppressAuthor: false, suppressYear: true, suppressTitle: false, volume: "2" }], lcid: "1033" },
};
const inText = Object.keys(specs).filter((type) => !/^(PAGE|NUMPAGES)$/.test(type));
const def = (id: string, type: keyof typeof specs): FieldDef => ({ id, instruction: ` ${type} `, name: type, kind: "builtin", spec: specs[type] });

export const TEXT_WATERMARK: Required<Extract<Watermark, { kind: "text" }>> = {
  kind: "text", text: "DRAFT", fontFamily: "Arial", color: "#c0c0c0", bold: true, italic: false, fontSizePx: 80, diagonal: true, semitransparent: true, widthPx: 300, heightPx: 100, notOnFirst: false,
};
export const PICTURE_WATERMARK: Required<Extract<Watermark, { kind: "picture" }>> = { kind: "picture", src: PIXEL, mediaId: "m2", widthPx: 100, heightPx: 100, washout: true, notOnFirst: false };

export const everyPlace = (): Document => {
  const doc: Required<Document> = {
    parts: [{ path: "customXml/item1.xml", contentType: "application/xml", relType: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml", text: "<a/>", base64: "AA==", parts: {} }], carried: { "word/settings.xml": "<w:zoom/>" }, section,
    blocks: [
      { ...paragraph("full", [{ text: "Everything ", style: char }, run("hidden", { hidden: true })], para), paraId: "0000000A", textId: "0000000B", fieldId: "custom", sdtPath: ["control"] },
      paragraph("contents", [run("1 Heading")], { tocEntry: { targetId: "heading", level: 1, tocId: "figures", number: "1" } }),
      paragraph("heading", [run("Heading")], { namedStyle: "Heading1" }),
      paragraph("special", [
        run("note", { footnoteRef: "fn" }), run("end", { endnoteRef: "en" }), run("*", { footnoteRef: "own", noteMark: true }), run("\uFFFC", { equation }), run("\uFFFC", { equation: { ...equation, object: { objectRef: "control", widthPx: 30, heightPx: 20, raisePx: -5 } } }), run("\uF0E0", { symbol: { font: "Wingdings", char: "F0E0" } }),
        ...inText.map((type) => field(type, type)), field("page", "{page}"), field("pages", "{pages}"),
      ]),
      image, shapes, table, equations, custom, { ...custom, id: "own", customType: "chart", data: { any: 1 } },
      { ...custom, id: "sources", customType: BIBLIOGRAPHY_BLOCK, data: { all: true } },
      paragraph("break", [run("The section ends")], { sectionBreak: { type: "evenPage", props: patch } }),
      paragraph("last", [run("Last words")]),
      { kind: "table", id: "auto", revision: 0, widthMode: "autofitContents", rows: [{ cells: [cell("auto1"), cell("auto2")] }] }, // no widths
    ],
    watermark: TEXT_WATERMARK, stylesheet: { styles: [{ id: "Normal", name: "Normal", char: {}, para: {} }, heading, { id: "Strong", name: "Strong", type: "character", char: { bold: true }, para: {} }], defaultStyleId: "Normal", carried: { "w:latentStyles": "<w:latentStyles/>" } },
    lists: { list: { id: "list", levels: [level, level], carried: { "w:multiLevelType": '<w:multiLevelType w:val="multilevel"/>' } } }, tableStyles: { Grid: tableStyle },
    footnotes: { fn: [paragraph("fn1", [run("A "), run("footnote", { link: "https://example.com/1" })])], own: [paragraph("fn2", [run("* Its own mark")])] }, endnotes: { en: [paragraph("en1", [run("An "), run("endnote", { link: "https://example.com/2" })])] }, sdts: { control },
    bookmarks: { _Ref1: { start: { blockId: "heading", offset: 0 }, end: { blockId: "heading", offset: 7 }, whole: true }, _Ref2: { start: { blockId: "special", offset: 0 }, end: { blockId: "special", offset: 4 }, lost: { start: [{ block: "last", offset: 1, near: [1, 76, 3, 114] }], end: [{ block: "last", cut: 4, offset: 2 }] } } },
    tocInstruction: ' TOC \\o "1-3" ', tocAnchorBlockId: "contents", tocs: { figures: { instruction: ' TOC \\c "Figure" ' } },
    fields: { ...Object.fromEntries(inText.map((type) => [type, def(type, type as keyof typeof specs)])), page: def("page", "PAGE"), pages: def("pages", "NUMPAGES"), custom: { id: "custom", instruction: " MINE ", name: "MINE", kind: "custom", data: ["AA==", ""], startsBefore: true, endsAfter: true } },
    defaultTabStopPx: 48, sumParagraphSpacing: true, compatSettings: [{ name: "compatibilityMode", uri: "http://schemas.microsoft.com/office/word", val: "15" }], docId: "00000001", wordGoal: 500,
    sources: {
      Doe: {
        tag: "Doe", type: "chapter", title: "On rivers", author: [{ family: "Doe", given: "Ann", suffix: "Jr." }], editor: [{ literal: "The Editors" }], translator: [{ family: "Roe", given: "Bo" }], containerTitle: "Waters",
        publisher: "Press", publisherPlace: "Kyiv", year: "2020", month: 5, day: 4, volume: "2", issue: "3", pages: "10-20", edition: "2nd", DOI: "10.1/x", ISBN: "1", URL: "https://example.com", accessed: { year: "2021", month: 1, day: 2 },
        number: "7", genre: "Essay", language: "en", guid: "{1}", carried: ["<b:Comments>x</b:Comments>"],
      },
    },
    citationSettings: { style: "apa", order: "alphabet", word: { selectedStyle: "\\\\APA.XSL", styleName: "APA", version: "6" } },
  };
  return structuredClone(doc);
};

const suggested = (id: string, more: Partial<Suggestion>): Suggestion => ({
  id, kind: "insert", anchor: { start: { blockId: "heading", offset: 1 }, end: { blockId: "heading", offset: 4 } }, author: { id: "u1", firstName: "Ada", lastName: "L" }, createdAt: 1, ...more,
});
const structural = (id: string, blockId: string, op: Op, inverse: Op): Suggestion =>
  suggested(id, { kind: "structural", anchor: { start: { blockId, offset: 0 }, end: { blockId, offset: 0 } }, structural: { op, inverse, blockId, order: 1, seam: false, was: "before", beside: { above: ["c"], below: ["c"] }, ends: ["heading"] } });
const row = { cells: [cell("r1"), cell("r2", { blocks: [{ ...image, id: "in-row" }] })] };

/** Comments and suggestions on that document. */
export const everyReview = (): ReviewLayer =>
  structuredClone<ReviewLayer>({
    docId: "d", baseVersion: 0,
    suggestions: [
      suggested("s1", { groupId: "g", exact: true }),
      suggested("s2", { kind: "delete", exact: true, parts: [[1, 2], [3, 4]].map(([from, to]) => ({ start: { blockId: "heading", offset: from! }, end: { blockId: "heading", offset: to! } })) }),
      suggested("s3", { kind: "format", patch: { bold: true }, inverse: { bold: false }, inverseUnset: ["link"] }),
      structural("s4", "image", { type: "insertBlock", index: 4, block: image }, { type: "removeBlock", blockId: "image" }),
      structural("s5", "last", { type: "removeBlock", blockId: "gone" }, { type: "insertBlock", index: 12, block: { ...table, id: "gone", rows: [row] } }),
      structural("s6", "table", { type: "removeTableRow", tableId: "table", rowIndex: 2 }, { type: "insertTableRow", tableId: "table", rowIndex: 2, row }),
      structural("s7", "table", { type: "removeTableColumn", tableId: "table", colIndex: 2 }, { type: "insertTableColumn", tableId: "table", colIndex: 2, cells: row.cells, fractions: [0.3, 0.3, 0.4] }),
      structural("s8", "last", { type: "splitParagraph", at: { blockId: "break", offset: 3 }, newBlockId: "last" }, { type: "mergeParagraphs", firstBlockId: "break" }),
      structural("s9", "table", { type: "setTableStructure", tableId: "table", rows: [table.rows[0]!], change: { row: { index: 1, back: false } } }, { type: "setTableStructure", tableId: "table", rows: table.rows, change: { row: { index: 1, back: true } } }),
    ],
    threads: [{
      id: "t1", anchor: { start: { blockId: "last", offset: 0 }, end: { blockId: "last", offset: 4 } }, lost: { start: [{ block: "last", offset: 1, near: [1, 76, 3, 114] }], end: [{ block: "last", cut: 4, offset: 2 }] }, status: "open",
      comments: [{ id: "c1", author: { id: "u1", firstName: "Ada", lastName: "L" }, body: [run("Why?")], createdAt: 1, editedAt: 2, mentions: [{ id: "u2", firstName: "Bo", lastName: "M" }] }],
    }, {
      id: "t2", anchor: { start: { blockId: "full", offset: 0 }, end: { blockId: "full", offset: 4 } }, status: "resolved",
      comments: [{ id: "c2", author: { id: "u1", firstName: "Ada", lastName: "L" }, body: [run("In a control")], createdAt: 1 }],
    }],
  });

type Path = (string | number)[];
/** Every place in it, however deep. */
export const places = (v: unknown, at: Path = []): Path[] =>
  typeof v !== "object" || v === null ? [] : Object.entries(v).flatMap(([key, inside]) => { const path = [...at, Array.isArray(v) ? Number(key) : key]; return [path, ...places(inside, path)]; });

/** A copy of it with `v` in that place, or with nothing there. */
export function withAt<T>(whole: T, at: Path, v: unknown): T {
  const copy = structuredClone(whole);
  const last = at.at(-1)!;
  const holder = at.slice(0, -1).reduce((o: any, key) => o[key], copy);
  if (v !== undefined) holder[last] = structuredClone(v);
  else if (Array.isArray(holder)) holder.splice(Number(last), 1);
  else delete holder[last];
  return copy;
}
