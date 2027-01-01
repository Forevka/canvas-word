// A document may come from anywhere: a host, another editor, somebody who writes to the
// server directly. This is what every place in it can hold, and `soundDocument` puts right
// what holds something else, so that nobody after it has to ask.
//
// The stored document and its log stay as they are. Everyone who replays them must get the
// same, and an older version carries on with what it finds; so it is what is shown and
// written that is put right, not what is stored, unless no edit would be possible otherwise
// (tryApplyEdit). What this version doesn't know is kept.

import type { CitationItem, CitationSettings, Source } from "./citations/types";
import type { Carried, CarriedObject, CarriedPart } from "./model/carried";
import { CARRIED_OBJECT } from "./model/carried";
import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE } from "./model/defaults";
import type {
  Block, BookmarkRange, CellBorder, CellBorders, CellMargin, CharStyle, ColumnEntry, CustomBlock, Document, EquationBlock, FieldDef, FieldSpec, ImageBlock,
  LineNumbering, ObjectSpacing, PageBorderEdge, PageBorders, Paragraph, ParaBorders, ParaStyle, PictureWatermark, RowProps, Run, RunLang, SdtProps, SectionPatch, SectionProps,
  ShapeBlock, ShapeFill, ShapeGroup, ShapeGroupChild, ShapePath, ShapePathSegment, ShapeStroke, TableBlock, TableBorders, TableCell, TableCondOverrides, TableRow,
  TabStop, TextWatermark, TocEntryRef,
} from "./model/document";
import type { ListDefinition, ListLevel } from "./model/lists";
import type { EmbeddedObject, MathEquation, MathNode, MathRow, MathVariant } from "./model/math";
import type { DocPosition } from "./model/position";
import type { NamedStyle, Stylesheet } from "./model/stylesheet";
import type { TableCondProps, TableStyle } from "./model/tableStyles";
import type { UserInfo } from "./change";
import type { Stretch } from "./kept";
import type { Kept, Op, SectionGeometry, TableChange } from "./model/ops";
import type { Comment, CommentThread, LostPlace, LostPlaces, ReviewAnchor, ReviewLayer, StructuralChange, Suggestion } from "./review/model";
import type { ReviewOp } from "./review/ops";

/** What is found on the way through a document. */
interface Found {
  depth: number;
  /** How many blocks and cells had no id. */
  unnamed: number;
  /** Something is `missing`. */
  lost: boolean;
  /** Blocks, rows, cells or text aren't what they have to be. Older versions stop at that
   *  whenever they look for a paragraph, and drop the edit. */
  broken: boolean;
}

/** `v` itself if it can stand there, what comes nearest, or undefined for nothing at all. */
type Rule<T> = (v: unknown, found: Found) => T | undefined;
type RequiredKeys<T> = { [K in keyof T]-?: object extends Pick<T, K> ? never : K }[keyof T];
type Rules<T> = { [K in keyof T]-?: Rule<NonNullable<T[K]>> };
type Needed<T> = { [K in RequiredKeys<T>]: (found: Found) => T[K] };

/** Tables in tables, equations in equations. Each level costs a call or more. */
const MAX_DEPTH = 50;
/** No length, count or size in a document comes near it. */
const MAX_NUMBER = 1e6;

const isRecord = (v: unknown): v is Record<string, unknown> => typeof v === "object" && v !== null && !Array.isArray(v);

const text: Rule<string> = (v) => (typeof v === "string" ? v : undefined);
/** One of a few words. Any other is left: a later version may know it. */
const word = text as Rule<never>;
const flag: Rule<boolean> = (v) => (typeof v === "boolean" ? v : undefined);
const yes: Rule<true> = (v) => (v === true ? v : undefined);
const number: Rule<number> = (v) => (typeof v !== "number" || Number.isNaN(v) ? undefined : Math.abs(v) <= Number.MAX_SAFE_INTEGER ? v : Math.sign(v) * Number.MAX_SAFE_INTEGER);
const size: Rule<number> = (v) => (typeof v !== "number" || Number.isNaN(v) ? undefined : Math.min(MAX_NUMBER, Math.max(-MAX_NUMBER, v)));
/** The name of something of the document. A few names mean something in every object. */
const name: Rule<string> = (v) => (typeof v === "string" && !(v in Object.prototype) ? v : undefined);
/** How many columns or rows a cell covers, at most as many as in a browser. */
const span: Rule<number> = (v) => (typeof v !== "number" || Number.isNaN(v) ? undefined : Math.min(1000, Math.max(1, Math.floor(v))));
/** The sources, and what a citation says of them, are put right where they are read
 *  (citations/clean.ts), which takes a number for text, and any name for a tag. */
const ofCitations = ((v) => (isRecord(v) ? v : undefined)) as Rule<never>;
const anything: Rule<NonNullable<unknown>> = (v) => v as NonNullable<unknown>;

const list = <T>(rule: Rule<T>, instead?: (found: Found) => T): Rule<T[]> => (v, found) => {
  if (!Array.isArray(v)) return undefined;
  let same = true;
  const out: T[] = [];
  for (const item of v) {
    const good = rule(item, found);
    if (good !== item || good === undefined) same = false;
    if (good !== undefined) out.push(good);
    else if (instead) out.push(broken(instead)(found));
  }
  return same ? (v as T[]) : out;
};

const map = <T>(rule: Rule<T>): Rule<Record<string, T>> => (v, found) => {
  if (!isRecord(v)) return undefined;
  let same = true;
  const out = Object.entries(v).flatMap(([key, item]): [string, T][] => {
    const good = key === "__proto__" ? undefined : rule(item, found);
    same &&= good === item && good !== undefined;
    return good === undefined ? [] : [[key, good]];
  });
  return same ? (v as Record<string, T>) : Object.fromEntries(out);
};

/** An object with these fields; `needed` says what a missing one is. */
function shape<T extends object>(rules: Rules<T>, needed: Needed<T>): Rule<T> {
  const sound = new WeakSet<object>(); // most of a document is the same after an edit
  return (v, found) => {
    if (!isRecord(v)) return undefined;
    if (sound.has(v)) return v as T;
    const before = found.lost;
    found.lost = false;
    let out = v;
    const set = (key: string, value: unknown): void => {
      if (out === v) out = { ...v };
      if (value === undefined) delete out[key];
      else out[key] = value;
    };
    for (const key of Object.keys(v)) {
      if (!Object.hasOwn(rules, key) || v[key] === undefined) continue;
      const good = rules[key as keyof T](v[key], found);
      if (good === v[key]) continue;
      set(key, good);
    }
    for (const key of Object.keys(needed)) {
      if (out[key] !== undefined) continue;
      const instead = needed[key as RequiredKeys<T>](found);
      if (instead !== undefined) set(key, instead);
    }
    if (out === v && !found.lost) sound.add(v);
    found.lost ||= before;
    return out as T;
  };
}

/** The object is one of several, which its field `tag` tells apart. */
const either = <T extends object>(tag: string, kinds: Record<string, Rule<T>>): Rule<T> => (v, found) => {
  const kind = isRecord(v) ? v[tag] : undefined;
  return typeof kind === "string" && Object.hasOwn(kinds, kind) ? kinds[kind]!(v, found) : undefined;
};

const deeper = <T>(rule: Rule<T>): Rule<T> => (v, found) => {
  if (found.depth >= MAX_DEPTH) return undefined;
  found.depth++;
  const good = rule(v, found);
  found.depth--;
  return good;
};

const always = <T>(v: T) => (): T => v;
const none = always(""), zero = always(0), no = always(false);

/** Without it the whole is of no use (`complete`). */
const missing = (found: Found): never => {
  found.lost = true;
  return undefined as never;
};
/** Nor can the document do without this. */
const broken = <T>(instead: (found: Found) => T) => (found: Found): T => {
  found.broken = true;
  return instead(found);
};
const orBroken = <T>(rule: Rule<T>): Rule<T> => (v, found) => rule(v, found) ?? broken(() => undefined as never)(found);
/** What `rule` gives, unless something is `missing`. */
const complete = <T>(rule: Rule<T>): Rule<T> => (v, found) => {
  const before = found.lost;
  found.lost = false;
  const good = rule(v, found);
  const lost = found.lost;
  found.lost = before;
  return lost ? undefined : good;
};
/** The same for everybody who has the document: people edit the paragraph under this id. */
const newId = (found: Found): string => `~${++found.unnamed}`;

// ---- text ----

const carried: Rule<Carried> = map(text);
const border = shape<CellBorder>({ color: text, widthPx: size, style: word, spacePx: size }, { color: always("#000000"), widthPx: always(1) });
const path = list(name);
const symbolOf = <K extends string>(key: K) => shape({ font: text, [key]: text } as Rules<{ font: string } & Record<K, string>>, { font: none, [key]: none } as unknown as Needed<{ font: string } & Record<K, string>>);

const VARIANTS: readonly MathVariant[] = [
  "normal", "bold", "italic", "bold-italic", "double-struck", "fraktur", "bold-fraktur", "script", "bold-script", "sans-serif", "bold-sans-serif", "sans-serif-italic",
  "sans-serif-bold-italic", "monospace",
];
const variant: Rule<MathVariant> = (v) => (typeof v === "string" ? (VARIANTS.find((known) => known === v) ?? "normal") : undefined);
const mathNode: Rule<MathNode> = (v, found) => {
  const good = deeper(mathNodes)(v, found);
  return good ?? { type: "text", text: "" };
};
const nodes = list(mathNode);
const noNode = always<MathNode>({ type: "text", text: "" });
type Math_<T extends MathNode["type"]> = Extract<MathNode, { type: T }>;
const row = shape<MathRow>({ type: word, children: nodes }, { type: always("row"), children: always([]) });
const mathNodes: Rule<MathNode> = either<MathNode>("type", {
  row,
  ident: shape<Math_<"ident">>({ type: word, text, variant }, { type: always("ident"), text: none }),
  number: shape<Math_<"number">>({ type: word, text, variant }, { type: always("number"), text: none }),
  op: shape<Math_<"op">>({ type: word, text, stretchy: flag, form: word, variant }, { type: always("op"), text: none }),
  text: shape<Math_<"text">>({ type: word, text }, { type: always("text"), text: none }),
  space: shape<Math_<"space">>({ type: word, widthEm: size }, { type: always("space") }),
  frac: shape<Math_<"frac">>({ type: word, num: mathNode, den: mathNode, bevelled: flag, thickness: word }, { type: always("frac"), num: noNode, den: noNode }),
  script: shape<Math_<"script">>({ type: word, base: mathNode, sub: mathNode, sup: mathNode }, { type: always("script"), base: noNode }),
  radical: shape<Math_<"radical">>({ type: word, radicand: mathNode, index: mathNode }, { type: always("radical"), radicand: noNode }),
  fenced: shape<Math_<"fenced">>({ type: word, open: text, close: text, separators: text, child: mathNode }, { type: always("fenced"), open: none, close: none, child: noNode }),
  limit: shape<Math_<"limit">>({ type: word, base: mathNode, under: mathNode, over: mathNode, accent: flag, accentUnder: flag }, { type: always("limit"), base: noNode }),
  nary: shape<Math_<"nary">>({ type: word, op: text, sub: mathNode, sup: mathNode, body: mathNode, hideOp: flag, around: flag }, { type: always("nary"), op: none, body: noNode }),
  matrix: shape<Math_<"matrix">>({ type: word, rows: list(nodes), colAlign: list(word), equations: word }, { type: always("matrix"), rows: always([]) }),
  phantom: shape<Math_<"phantom">>({ type: word, child: mathNode }, { type: always("phantom"), child: noNode }),
  unknown: shape<Math_<"unknown">>({ type: word, omml: text, mathml: text }, { type: always("unknown") }),
});
const embedded = shape<EmbeddedObject>({ objectRef: text, widthPx: size, heightPx: size, raisePx: size }, { objectRef: none, widthPx: always(1), heightPx: always(1) });
const equation = shape<MathEquation>({ root: row, display: flag, object: embedded }, { root: always<MathRow>({ type: "row", children: [] }), display: no });

const charRules: Rules<CharStyle> = {
  fontFamily: text, fontFamilyComplexScript: text, fontFamilyEastAsia: text, lang: shape<RunLang>({ val: text, eastAsia: text, bidi: text }, {}), noProof: flag,
  fontSizePx: size, bold: flag, italic: flag, underline: flag, underlineStyle: word, underlineColor: text, strikethrough: flag, color: text, hidden: flag,
  letterSpacingPx: size, highlightColor: text, highlightCleared: flag, verticalAlign: word, link: text, footnoteRef: name, endnoteRef: name, noteMark: flag, sdtPath: path,
  fieldId: name, charStyleId: text, equation, rtl: flag, doubleStrikethrough: flag, positionPx: size, kerningMinPx: size, widthScalePct: size, emphasisMark: word, carried,
  outline: flag, shadow: flag, emboss: flag, imprint: flag, runBorder: border, fitTextPx: size, caps: flag, smallCaps: flag, snapToGrid: flag, symbol: symbolOf("char"),
};
const { fontFamily, fontSizePx, color } = DEFAULT_CHAR_STYLE;
const charStyle = shape<CharStyle>(charRules, {
  fontFamily: always(fontFamily), fontSizePx: always(fontSizePx), bold: no, italic: no, underline: no, strikethrough: no, color: always(color),
});
const charPatch = shape<Partial<CharStyle>>(charRules, {});
const run = shape<Run>({ text, style: charStyle }, { text: broken(none), style: broken(always(DEFAULT_CHAR_STYLE)) });
const runs = list(run, () => ({ text: "", style: DEFAULT_CHAR_STYLE }));

// ---- blocks ----

/** Held in functions, as what follows contains itself. */
const blocks: Rule<Block[]> = (v, found) => blockList(v, found);
const paragraphs: Rule<Paragraph[]> = (v, found) => paragraphList(v, found);

const sides = shape<CellMargin>({ top: size, right: size, bottom: size, left: size }, { top: zero, right: zero, bottom: zero, left: zero });
const pageEdge = shape<PageBorderEdge>({ style: word, widthPx: size, color: text, spacePx: size }, { style: always("none"), widthPx: zero, color: always("#000000") });
type Columns = NonNullable<SectionProps["columns"]>;
const columns = shape<Columns>(
  { count: number, gapPx: size, sep: flag, cols: list(shape<ColumnEntry>({ widthPx: size, spaceAfterPx: size }, { widthPx: always(1), spaceAfterPx: zero })) },
  { count: always(1), gapPx: zero },
);
const lineNumbering = shape<LineNumbering>({ countBy: number, start: number, restart: word, distancePx: size }, {});
const pageBorders = shape<PageBorders>({ top: pageEdge, right: pageEdge, bottom: pageEdge, left: pageEdge, offsetFrom: word }, {});
const sectionRules: Rules<Omit<SectionPatch, "columns">> = {
  carried, pageWidthPx: size, pageHeightPx: size, marginPx: sides, pageNumberStart: number, pageNumberFormat: word, pageColorHex: text, pageBorders,
  headerDistancePx: size, footerDistancePx: size, lineNumbering, header: blocks, footer: blocks, headerFirst: blocks, headerEven: blocks, footerFirst: blocks, footerEven: blocks,
};
const sectionPatch = shape<SectionPatch>({ ...sectionRules, columns: (v, found) => (v === null ? (null as never) : columns(v, found)) }, {});
const geometryRules = { ...sectionRules, columns, breakType: word };
const margins = always({ top: 96, right: 96, bottom: 96, left: 96 });
const section = shape<SectionProps>(geometryRules, { pageWidthPx: always(816), pageHeightPx: always(1056), marginPx: margins });

const paraRules: Rules<ParaStyle> = {
  carried, align: word, direction: word, lineHeight: size, lineRule: word, lineHeightPx: size, spaceBeforePx: size, spaceAfterPx: size, spaceBeforeAuto: flag, spaceAfterAuto: flag,
  indentFirstLinePx: size, indentLeftPx: size, indentRightPx: size, keepWithNext: flag, keepLinesTogether: flag, contextualSpacing: flag, pageBreakBefore: flag, pageBreakOnly: word, markShown: flag,
  list: shape<NonNullable<ParaStyle["list"]>>({ listId: name, level: number }, { listId: none, level: zero }), listCleared: flag, namedStyle: text, outlineLevel: number,
  sectionBreak: shape<NonNullable<ParaStyle["sectionBreak"]>>({ type: word, props: sectionPatch }, { type: always("nextPage"), props: always({}) }), columnBreakBefore: flag,
  tocEntry: shape<TocEntryRef>({ targetId: text, level: number, tocId: name, number: text }, { targetId: none, level: always(1) }),
  tabStops: list(shape<TabStop>({ posPx: size, align: word, leader: word, cleared: flag }, { posPx: zero })),
  borders: shape<ParaBorders>({ top: border, right: border, bottom: border, left: border, between: border }, {}), bordersCleared: flag, shading: text, shadingCleared: flag,
  widowControl: flag, suppressLineNumbers: flag, textAlignment: word, mirrorIndents: flag, adjustRightInd: flag, snapToGrid: flag, suppressAutoHyphens: flag, kinsoku: flag,
  overflowPunct: flag, wordWrap: flag, topLinePunct: flag, autoSpaceDE: flag, autoSpaceDN: flag,
};
const { align, lineHeight, spaceAfterPx } = DEFAULT_PARA_STYLE;
const paraStyle = shape<ParaStyle>(paraRules, {
  align: always(align), lineHeight: always(lineHeight), spaceBeforePx: zero, spaceAfterPx: always(spaceAfterPx), indentFirstLinePx: zero, indentLeftPx: zero,
});
const paraPatch = shape<Partial<ParaStyle>>(paraRules, {});

const own = { id: text, revision: number, fieldId: name, sdtPath: path };
const newOwn = { id: newId, revision: zero };
const spacing = shape<ObjectSpacing>(
  {
    spaceBeforePx: size, spaceAfterPx: size, lineHeight: size, lineRule: word, lineHeightPx: size, spaceBeforeAuto: flag, spaceAfterAuto: flag,
    fontFamily: text, fontSizePx: size, effectAbovePx: size, effectBelowPx: size,
  },
  { spaceBeforePx: zero, spaceAfterPx: zero },
);
const noRuns = always<Run[]>([{ text: "", style: DEFAULT_CHAR_STYLE }]);
const paragraph = shape<Paragraph>(
  { ...own, kind: word, runs: (v, found) => { const good = runs(v, found); return good?.length === 0 ? noRuns() : good; }, style: paraStyle, paraId: text, textId: text },
  { ...newOwn, kind: always("paragraph"), runs: broken(noRuns), style: always(DEFAULT_PARA_STYLE) },
);
const emptyParagraph = (found: Found): Paragraph => ({ kind: "paragraph", id: newId(found), revision: 0, runs: noRuns(), style: DEFAULT_PARA_STYLE });

const anchor = shape<NonNullable<ImageBlock["anchor"]>>(
  { behind: flag, offsetXPx: size, offsetYPx: size, relFromH: word, relFromV: word, decorative: flag, z: number },
  { behind: no, offsetXPx: zero, offsetYPx: zero, relFromH: always("column"), relFromV: always("paragraph") },
);
const drawingId = shape<NonNullable<ImageBlock["drawingId"]>>({ anchorId: text, editId: text }, {});
const image = shape<ImageBlock>(
  { ...own, carried, spacing, kind: word, src: text, mediaId: text, externalSrc: text, widthPx: size, heightPx: size, crop: sides, alt: text, align: word, rotation: size, wrap: word, anchor, drawingId },
  { ...newOwn, kind: always("image"), src: none, widthPx: always(1), heightPx: always(1), align: always("left") },
);

const fill: Rule<ShapeFill> = (v, found) => (isRecord(v) && v.none === true ? (v as ShapeFill) : shape<Extract<ShapeFill, { color: string }>>({ color: text, gradient: text }, { color: always("#ffffff") })(v, found));
const line = shape<Extract<ShapeStroke, { color: string }>>({ color: text, widthPt: size, dash: word }, { color: always("#000000"), widthPt: always(1) });
const stroke: Rule<ShapeStroke> = (v, found) => (isRecord(v) && v.none === true ? (v as ShapeStroke) : line(v, found));
type Segment<T extends ShapePathSegment["type"]> = Extract<ShapePathSegment, { type: T }>;
const segment = either<ShapePathSegment>("type", {
  moveTo: shape<Segment<"moveTo">>({ type: word, x: size, y: size }, { type: always("moveTo"), x: zero, y: zero }),
  lineTo: shape<Segment<"lineTo">>({ type: word, x: size, y: size }, { type: always("lineTo"), x: zero, y: zero }),
  cubicBezierTo: shape<Segment<"cubicBezierTo">>(
    { type: word, x1: size, y1: size, x2: size, y2: size, x: size, y: size },
    { type: always("cubicBezierTo"), x1: zero, y1: zero, x2: zero, y2: zero, x: zero, y: zero },
  ),
  close: shape<Segment<"close">>({ type: word }, { type: always("close") }),
});
const geometry = shape<ShapeBlock["geometry"]>(
  { preset: word, adjust: map(size), custom: shape<ShapePath>({ segments: list(segment) }, { segments: always([]) }) },
  { preset: always("rect") },
);
const shapeText = shape<NonNullable<ShapeBlock["text"]>>(
  { blocks: paragraphs, insetsPx: shape<NonNullable<NonNullable<ShapeBlock["text"]>["insetsPx"]>>({ left: size, top: size, right: size, bottom: size }, {}), anchor: word },
  { blocks: broken(always([])) },
);
const shapeBlock: Rule<ShapeBlock> = (v, found) => shapes(v, found);
const group: Rule<ShapeGroup> = shape<ShapeGroup>(
  {
    children: list(shape<ShapeGroupChild>({ xPx: size, yPx: size, shape: deeper(shapeBlock) }, { xPx: zero, yPx: zero, shape: (found) => shapes({ kind: "shape" }, found)! })),
    childOffsetXPx: size, childOffsetYPx: size, childExtentXPx: size, childExtentYPx: size,
  },
  { children: always([]), childOffsetXPx: zero, childOffsetYPx: zero, childExtentXPx: always(1), childExtentYPx: always(1) },
);
const shapes: Rule<ShapeBlock> = shape<ShapeBlock>(
  { ...own, carried, spacing, kind: word, geometry, group, fill, stroke, text: orBroken(shapeText), widthPx: size, heightPx: size, alt: text, align: word, rotation: size, wrap: word, anchor, drawingId },
  { ...newOwn, kind: always("shape"), geometry: always({ preset: "rect" }), widthPx: always(1), heightPx: always(1), align: always("left") },
);

const cellRules = { top: border, right: border, bottom: border, left: border };
const cellBorders = shape<CellBorders>(cellRules, {});
const tableBorders = shape<TableBorders>({ ...cellRules, insideH: border, insideV: border }, {});
const cell = shape<TableCell>(
  {
    id: text, blocks, colSpan: span, rowSpan: span, shading: text, shadingCleared: flag, borders: cellBorders, margin: sides,
    preferredWidth: shape<NonNullable<TableCell["preferredWidth"]>>({ px: size, type: word }, { px: zero, type: always("abs") }),
    vAlign: word, textDirection: word, noWrap: flag, fitText: flag, hideMark: flag,
  },
  { id: newId, blocks: broken((found) => [emptyParagraph(found)]) },
);
const cells = list(cell, (found) => ({ id: newId(found), blocks: [emptyParagraph(found)] }));
const rowHeight = shape<NonNullable<RowProps["height"]>>({ value: size, rule: word }, { value: zero, rule: always("atLeast") });
const tableRow = shape<TableRow>(
  { cells, props: shape<RowProps>({ carried, height: rowHeight, cantSplit: flag, repeatHeader: flag }, {}) },
  { cells: broken(always([])) },
);
const tableRows = list(tableRow, always({ cells: [] }));
const condOverrides = shape<TableCondOverrides>({ firstRow: flag, lastRow: flag, firstCol: flag, lastCol: flag, bandRows: flag, bandCols: flag }, {});
const tableWidth = shape<NonNullable<TableBlock["preferredWidth"]>>({ type: word, value: size }, { type: always("px"), value: zero });
const table = shape<TableBlock>(
  {
    ...own, carried, kind: word, rows: tableRows, colFractions: list(size), widthMode: word, preferredWidth: tableWidth, align: word, indentPx: size,
    bidiVisual: flag, overlap: word, caption: text, description: text, defaultBorders: tableBorders, defaultShading: text, defaultCellMargin: sides, styleId: name, condOverrides,
  },
  { ...newOwn, kind: always("table"), rows: broken(always([])) },
);

const carriedPartRules: Rules<CarriedPart> = { path: text, contentType: text, relType: text, text, base64: text, parts: (v, found) => carriedParts(v, found) };
const carriedPart = shape<CarriedPart>(carriedPartRules, { path: none, contentType: none, relType: none });
const carriedParts: Rule<Record<string, CarriedPart>> = deeper(map(carriedPart));
const carriedObject = shape<CarriedObject>(
  { label: text, alt: text, widthPx: size, heightPx: size, align: word, xml: text, parts: carriedParts },
  { label: none, widthPx: always(1), heightPx: always(1), align: always("left"), xml: none, parts: always({}) },
);
const custom = shape<CustomBlock>({ ...own, spacing, kind: word, customType: text, data: anything }, { ...newOwn, kind: always("custom"), customType: none, data: always(null) });

const block: Rule<Block> = deeper(either<Block>("kind", {
  paragraph, image, table, shape: shapes,
  equation: shape<EquationBlock>(
    { ...own, spacing, kind: word, equation, align: word, scale: size },
    { ...newOwn, kind: always("equation"), equation: always<MathEquation>({ root: { type: "row", children: [] }, display: true }) },
  ),
  // What it holds is the host's, unless it came from a Word file.
  custom: (v, found) => {
    const good = custom(v, found);
    if (good?.customType !== CARRIED_OBJECT) return good;
    const data = carriedObject(good.data, found) ?? carriedObject({}, found);
    return data === good.data ? good : { ...good, data };
  },
}));
/** Another block in its place, not none: the blocks after it are counted. */
const blockList = list(block, emptyParagraph);
const paragraphList = list(either<Paragraph>("kind", { paragraph }), emptyParagraph);

// ---- what is kept next to the text ----

const listLevel = shape<ListLevel>(
  { format: word, text, bulletChar: text, indentLeftPx: size, hangingPx: size, start: number, markerStyle: charPatch, carried },
  { format: always("decimal"), text: none, indentLeftPx: zero, hangingPx: zero, start: always(1) },
);
const listDefinition = shape<ListDefinition>(
  { id: text, levels: list(listLevel, (found) => listLevel({}, found)!), carried },
  { id: none, levels: always([]) },
);
const namedStyle = shape<NamedStyle>(
  { id: text, name: text, type: word, basedOn: text, char: charPatch, para: paraPatch, carried },
  { id: none, name: none, char: always({}), para: always({}) },
);
const stylesheet = shape<Stylesheet>({ styles: list(namedStyle), defaultStyleId: text, carried }, { styles: always([]), defaultStyleId: always("Normal") });
const cond = shape<TableCondProps>({ char: charPatch, para: paraPatch, shading: text, borders: cellBorders, margin: sides }, {});
const tableStyles = map(
  shape<TableStyle>({ id: text, name: text, basedOn: name, conds: map(cond), rowBandSize: number, colBandSize: number, carried }, { id: none, name: none, conds: always({}) }),
);
const contentControl = shape<SdtProps>(
  {
    carried, type: word, alias: text, tag: text, placeholder: flag, prompt: text, temporary: flag, listItems: list(shape<{ display: string; value: string }>({ display: text, value: text }, { display: none, value: none })),
    dateFormat: text, checked: flag, checkedSymbol: symbolOf("val"), uncheckedSymbol: symbolOf("val"), lockContent: flag, lockControl: flag,
    object: shape<NonNullable<SdtProps["object"]>>({ xml: text, parts: carriedParts }, { xml: none, parts: always({}) }),
  },
  { type: always("richText") },
);

type Spec<T extends FieldSpec["type"]> = Extract<FieldSpec, { type: T }>;
const spec = complete(either<FieldSpec>("type", {
  PAGE: shape<Spec<"PAGE">>({ type: word, numFmt: word }, { type: always("PAGE") }),
  NUMPAGES: shape<Spec<"NUMPAGES">>({ type: word, numFmt: word, ofSection: yes }, { type: always("NUMPAGES") }),
  DATE: shape<Spec<"DATE">>({ type: word, format: text }, { type: always("DATE"), format: missing }),
  TIME: shape<Spec<"TIME">>({ type: word, format: text }, { type: always("TIME"), format: missing }),
  IF: shape<Spec<"IF">>(
    { type: word, operandA: text, op: word, operandB: text, trueRuns: runs, falseRuns: runs },
    { type: always("IF"), operandA: missing, op: missing, operandB: missing, trueRuns: missing, falseRuns: missing },
  ),
  REF: shape<Spec<"REF">>({ type: word, bookmark: text, show: word }, { type: always("REF"), bookmark: missing }),
  PAGEREF: shape<Spec<"PAGEREF">>({ type: word, bookmark: text }, { type: always("PAGEREF"), bookmark: missing }),
  SEQ: shape<Spec<"SEQ">>({ type: word, label: text, numFmt: word, resetLevel: number, start: number, repeat: yes }, { type: always("SEQ"), label: missing }),
  STYLEREF: shape<Spec<"STYLEREF">>({ type: word, level: number, style: text, number: yes, show: word, last: yes }, { type: always("STYLEREF"), level: missing }),
  NOTEREF: shape<Spec<"NOTEREF">>({ type: word, bookmark: text, superscript: yes }, { type: always("NOTEREF"), bookmark: missing }),
  MERGEFIELD: shape<Spec<"MERGEFIELD">>({ type: word, name: text }, { type: always("MERGEFIELD"), name: missing }),
  CITATION: shape<Spec<"CITATION">>({ type: word, items: list<CitationItem>(ofCitations), lcid: text }, { type: always("CITATION"), items: missing }),
}));
/** A field that isn't known, or lacks something, shows what is stored for it. */
const fieldDef = shape<FieldDef>(
  { id: text, instruction: text, name: text, kind: word, spec, data: list((v) => (typeof v === "string" ? v : "")), startsBefore: yes, endsAfter: yes, locked: yes },
  { id: none, instruction: none, name: none, kind: always("custom") },
);

const position = shape<DocPosition>({ blockId: text, offset: number }, { blockId: none, offset: zero });
/** Lengths and checksums of the text on both sides (review/places.ts). */
const near: Rule<NonNullable<LostPlace["near"]>> = (v) =>
  Array.isArray(v) && v.length === 4 && v.every(Number.isInteger) && [v[0], v[2]].every((n) => n >= 0 && n <= 8) ? (v as NonNullable<LostPlace["near"]>) : undefined;
const lostPlaces = list(complete(shape<LostPlace>({ block: text, cut: size, offset: size, near }, { block: missing, offset: missing })));
const lost = shape<LostPlaces>({ start: lostPlaces, end: lostPlaces }, {});
const bookmark = shape<BookmarkRange>(
  { start: position, end: position, whole: yes, lost },
  { start: always({ blockId: "", offset: 0 }), end: always({ blockId: "", offset: 0 }) },
);
const watermark = either<NonNullable<Document["watermark"]>>("kind", {
  text: shape<TextWatermark>(
    { kind: word, text, fontFamily: text, color: text, bold: flag, italic: flag, fontSizePx: size, diagonal: flag, semitransparent: flag, widthPx: size, heightPx: size, notOnFirst: flag },
    { kind: always("text"), text: none, fontFamily: always(fontFamily), color: always("#c0c0c0") },
  ),
  picture: shape<PictureWatermark>(
    { kind: word, src: text, mediaId: text, widthPx: size, heightPx: size, washout: flag, notOnFirst: flag },
    { kind: always("picture"), src: none, widthPx: always(1), heightPx: always(1) },
  ),
});

const citationSettings = shape<CitationSettings>(
  { style: word, order: word, language: word, word: shape<NonNullable<CitationSettings["word"]>>({ selectedStyle: text, styleName: text, version: text }, { selectedStyle: none }) },
  { style: always("apa") },
);

const notes = map(orBroken(paragraphs));
const document = shape<Document>(
  {
    parts: list(carriedPart), carried, section, blocks, watermark, stylesheet, lists: map(listDefinition), tableStyles, footnotes: notes, endnotes: notes, sdts: map(contentControl),
    bookmarks: map(bookmark), tocInstruction: text, tocAnchorBlockId: text, tocs: map(shape<{ instruction: string }>({ instruction: text }, { instruction: none })), fields: map(fieldDef),
    defaultTabStopPx: size, sumParagraphSpacing: flag, compatSettings: list(shape<{ name: string; uri: string; val: string }>({ name: text, uri: text, val: text }, { name: none, uri: none, val: none })),
    docId: text, wordGoal: number, sources: ofCitations, citationSettings,
  },
  {
    section: broken(() => ({ pageWidthPx: 816, pageHeightPx: 1056, marginPx: margins() })),
    blocks: broken((found) => [emptyParagraph(found)]),
  },
);

// ---- operations ----

/** It may be missing: a number that was none, or something that is undefined on purpose. */
const open = (): never => undefined as never;
const orNull = <T>(rule: Rule<T>): Rule<T> => (v, found) => (v === null ? (null as never) : rule(v, found));
type O<T extends Op["type"]> = Extract<Op, { type: T }>;
const place = { blockId: missing, type: missing };
const inTable = { tableId: missing, type: missing };
const sectionGeometry: Rules<SectionGeometry> = {
  pageWidthPx: size, pageHeightPx: size, marginPx: sides, columns: orNull(columns), pageNumberStart: orNull(number), pageNumberFormat: orNull(word), headerDistancePx: orNull(size),
  footerDistancePx: orNull(size), pageColorHex: orNull(text), pageBorders: orNull(pageBorders), breakType: orNull(word), lineNumbering: orNull(lineNumbering),
};
/** Looked at where it is read (transformTables.ts), and left out there if it is of no use. Which row it is about is read in more places. */
const TEXTS: readonly unknown[] = ["insertRuns", "deleteRange", "setRuns"];
const tableChange: Rule<TableChange> = (v, found) => {
  if (!isRecord(v) || (v.row !== undefined && !(isRecord(v.row) && typeof v.row.index === "number"))) return undefined;
  // These are carried out, and lead positions through.
  if (v.texts !== undefined && !(Array.isArray(v.texts) && v.texts.every((op) => isRecord(op) && TEXTS.includes(op.type) && isPossibleOp(op as unknown as Op)))) found.lost = true;
  return v;
};
const stretch = shape<Stretch>({ was: number, is: number, length: number }, { was: missing, is: missing, length: missing });
const kept = shape<Kept>({ id: text, length: number, stretches: list(stretch) }, { id: missing, length: missing, stretches: () => [] });
const ops: { [T in Op["type"]]: Rule<O<T>> } = {
  insertText: shape<O<"insertText">>({ type: word, at: position, text, style: charStyle, suggestion: text, continues: yes }, { type: missing, at: missing, text: missing }),
  insertRuns: shape<O<"insertRuns">>({ type: word, at: position, runs, suggestion: text, back: yes, continues: yes }, { type: missing, at: missing, runs: missing }),
  deleteRange: shape<O<"deleteRange">>({ type: word, blockId: text, start: number, end: number }, { ...place, start: open, end: open }),
  setRuns: shape<O<"setRuns">>({ type: word, blockId: text, runs, range: shape<{ start: number; end: number }>({ start: number, end: number }, { start: open, end: open }) }, { ...place, runs: missing }),
  setParaStyle: shape<O<"setParaStyle">>({ type: word, blockId: text, patch: paraPatch, unset: list(word) as Rule<NonNullable<O<"setParaStyle">["unset"]>>, breakChanges: orBroken(list(text)) }, { ...place, patch: missing }),
  splitParagraph: shape<O<"splitParagraph">>({ type: word, at: position, newBlockId: text, newStyle: paraStyle, newSdtPath: path, tailAfter: text, index: number }, { type: missing, at: missing, newBlockId: missing }),
  mergeParagraphs: shape<O<"mergeParagraphs">>(
    {
      type: word, firstBlockId: text,
      second: shape<NonNullable<O<"mergeParagraphs">["second"]>>({ blockId: text, offset: number, length: number, style: paraStyle, sdtPath: path }, { blockId: missing, offset: open, length: open, style: missing }),
    },
    { type: missing, firstBlockId: missing },
  ),
  insertBlock: shape<O<"insertBlock">>({ type: word, index: number, block, where: word, after: orNull(text), before: orNull(text), moved: yes }, { type: missing, index: open, block: missing }),
  removeBlock: shape<O<"removeBlock">>({ type: word, blockId: text, moved: yes, index: number }, place),
  setImageProps: shape<O<"setImageProps">>(
    {
      type: word, blockId: text,
      patch: shape<O<"setImageProps">["patch"]>({ widthPx: size, heightPx: size, align: word, rotation: orNull(size), wrap: orNull(word), anchor: orNull(anchor), crop: orNull(sides), alt: orNull(text) }, {}),
    },
    { ...place, patch: missing },
  ),
  setShapeProps: shape<O<"setShapeProps">>(
    {
      type: word, blockId: text,
      patch: shape<O<"setShapeProps">["patch"]>(
        { widthPx: size, heightPx: size, align: word, geometry, fill: orNull(fill), stroke: orNull(stroke), rotation: orNull(size), wrap: orNull(word), anchor: orNull(anchor), text: orNull(orBroken(shapeText)), alt: orNull(text) },
        {},
      ),
    },
    { ...place, patch: missing },
  ),
  setEquation: shape<O<"setEquation">>({ type: word, blockId: text, equation }, { ...place, equation: missing }),
  setEquationAlign: shape<O<"setEquationAlign">>({ type: word, blockId: text, align: word }, { ...place, align: open }),
  setEquationScale: shape<O<"setEquationScale">>({ type: word, blockId: text, scale: size }, { ...place, scale: open }),
  setCustomBlockData: shape<O<"setCustomBlockData">>({ type: word, blockId: text, data: anything }, { ...place, data: open }),
  setTableRow: shape<O<"setTableRow">>({ type: word, tableId: text, rowIndex: number, row: tableRow, change: tableChange }, { ...inTable, rowIndex: open, row: missing }),
  setTableStructure: shape<O<"setTableStructure">>({ type: word, tableId: text, rows: tableRows, colFractions: list(size), change: tableChange }, { ...inTable, rows: missing }),
  setTableStyleRef: shape<O<"setTableStyleRef">>({ type: word, tableId: text, styleId: orNull(text), condOverrides: orNull(condOverrides) }, { ...inTable, styleId: open }),
  setTableColFractions: shape<O<"setTableColFractions">>({ type: word, blockId: text, fractions: list(size) }, { ...place, fractions: missing }),
  setTableWidthMode: shape<O<"setTableWidthMode">>({ type: word, blockId: text, mode: word }, { ...place, mode: open }),
  setTablePreferredWidth: shape<O<"setTablePreferredWidth">>({ type: word, blockId: text, width: orNull(tableWidth) }, { ...place, width: open }),
  setTableAlign: shape<O<"setTableAlign">>({ type: word, blockId: text, align: orNull(word) }, { ...place, align: open }),
  setTableProps: shape<O<"setTableProps">>(
    {
      type: word, blockId: text,
      patch: shape<O<"setTableProps">["patch"]>({ indentPx: orNull(size), defaultBorders: orNull(tableBorders), defaultShading: orNull(text), defaultCellMargin: orNull(sides) }, {}),
    },
    { ...place, patch: missing },
  ),
  insertTableRow: shape<O<"insertTableRow">>({ type: word, tableId: text, rowIndex: number, row: tableRow }, { ...inTable, rowIndex: open, row: missing }),
  removeTableRow: shape<O<"removeTableRow">>({ type: word, tableId: text, rowIndex: number }, { ...inTable, rowIndex: open }),
  setRowHeight: shape<O<"setRowHeight">>({ type: word, tableId: text, rowIndex: number, height: orNull(rowHeight) }, { ...inTable, rowIndex: open, height: open }),
  insertTableColumn: shape<O<"insertTableColumn">>({ type: word, tableId: text, colIndex: number, cells, fractions: list(size) }, { ...inTable, colIndex: open, cells: missing }),
  removeTableColumn: shape<O<"removeTableColumn">>({ type: word, tableId: text, colIndex: number }, { ...inTable, colIndex: open }),
  setStylesheet: shape<O<"setStylesheet">>({ type: word, stylesheet }, { type: missing, stylesheet: missing }),
  setStyle: shape<O<"setStyle">>({ type: word, id: text, style: orNull(namedStyle), before: text, unused: yes }, { type: missing, id: missing, style: open }),
  setDefaultStyle: shape<O<"setDefaultStyle">>({ type: word, id: text }, { type: missing, id: missing }),
  setTableStyleSheet: shape<O<"setTableStyleSheet">>({ type: word, tableStyles }, { type: missing, tableStyles: missing }),
  setListDefinition: shape<O<"setListDefinition">>({ type: word, listId: text, def: orNull(listDefinition) }, { type: missing, listId: missing, def: open }),
  setSectionProps: shape<O<"setSectionProps">>(
    { type: word, geometry: shape<O<"setSectionProps">["geometry"]>(sectionGeometry, { pageWidthPx: open, pageHeightPx: open, marginPx: missing, columns: open, pageNumberStart: open, headerDistancePx: open, footerDistancePx: open, pageColorHex: open, pageBorders: open, breakType: open, lineNumbering: open }), changes: orBroken(list(text)) },
    { type: missing, geometry: missing },
  ),
  setSectionBand: shape<O<"setSectionBand">>({ type: word, band: word, blocks: orNull(orBroken(blocks)) }, { type: missing, band: missing, blocks: open }),
  setWatermark: shape<O<"setWatermark">>({ type: word, watermark: orNull(watermark) }, { type: missing, watermark: open }),
  setFootnote: shape<O<"setFootnote">>({ type: word, noteId: text, paras: orNull(orBroken(paragraphs)) }, { type: missing, noteId: missing, paras: open }),
  setEndnote: shape<O<"setEndnote">>({ type: word, noteId: text, paras: orNull(orBroken(paragraphs)) }, { type: missing, noteId: missing, paras: open }),
  setSdtProps: shape<O<"setSdtProps">>({ type: word, id: text, props: orNull(contentControl) }, { type: missing, id: missing, props: open }),
  setField: shape<O<"setField">>({ type: word, id: text, def: orNull(fieldDef) }, { type: missing, id: missing, def: open }),
  setSource: shape<O<"setSource">>({ type: word, tag: text, source: orNull<Source>(ofCitations), lost: yes }, { type: missing, tag: missing, source: open }),
  setCitationSettings: shape<O<"setCitationSettings">>({ type: word, settings: orNull(citationSettings) }, { type: missing, settings: open }),
  setTocInstruction: shape<O<"setTocInstruction">>({ type: word, instruction: orNull(text) }, { type: missing, instruction: open }),
  setTocList: shape<O<"setTocList">>({ type: word, tocId: text, instruction: orNull(text) }, { type: missing, tocId: missing, instruction: open }),
  setWordGoal: shape<O<"setWordGoal">>({ type: word, words: orNull(number) }, { type: missing, words: open }),
  setBookmark: shape<O<"setBookmark">>({ type: word, name: text, range: orNull(bookmark) }, { type: missing, name: missing, range: open }),
  setDocument: shape<O<"setDocument">>({ type: word, doc: document, replaced: list(text), kept: list(kept) }, { type: missing, doc: missing }),
};
const knownOp = complete(either<Op>("type", ops));
/** One of an unknown kind stays: it may come from a later version. */
const op: Rule<Op> = (v, found) => (isRecord(v) && typeof v.type === "string" && !Object.hasOwn(ops, v.type) ? (v as unknown as Op) : knownOp(v, found));

// ---- comments and suggestions ----

const user = shape<UserInfo>({ id: text, firstName: text, lastName: text }, { id: none, firstName: none, lastName: none });
const nobody = always<UserInfo>({ id: "", firstName: "", lastName: "" });
const range = shape<ReviewAnchor>({ start: position, end: position }, { start: always({ blockId: "", offset: 0 }), end: always({ blockId: "", offset: 0 }) });
const nowhere = always<ReviewAnchor>({ start: { blockId: "", offset: 0 }, end: { blockId: "", offset: 0 } });
const structural = complete(shape<StructuralChange>({ op, inverse: op, blockId: text, order: number, seam: flag, was: word, beside: shape<NonNullable<StructuralChange["beside"]>>({ above: list(text), below: list(text) }, {}), ends: list(text) }, { op: missing, inverse: missing, blockId: missing }));
const comment = shape<Comment>({ id: text, author: user, body: runs, createdAt: number, editedAt: number, mentions: list(user), copyOf: text }, { id: none, author: nobody, body: always([]), createdAt: zero });
const thread = shape<CommentThread>({ id: text, anchor: range, lost, status: word, comments: list(comment) }, { id: none, anchor: nowhere, status: always("open"), comments: always([]) });
const suggestions = shape<Suggestion>(
  {
    id: text, kind: word, anchor: range, parts: list(range), exact: flag, author: user, createdAt: number, patch: charPatch, inverse: charPatch,
    inverseUnset: list(word) as Rule<NonNullable<Suggestion["inverseUnset"]>>, structural, groupId: text,
  },
  { id: none, kind: always("format"), anchor: nowhere, author: nobody, createdAt: zero },
);
const suggestion: Rule<Suggestion> = (v, found) => {
  const good = suggestions(v, found);
  return good?.kind === "structural" && !good.structural ? undefined : good;
};
const review = shape<ReviewLayer>(
  { docId: text, baseVersion: number, suggestions: list(suggestion), threads: list(thread) },
  { docId: none, baseVersion: zero, suggestions: always([]), threads: always([]) },
);

type R<T extends ReviewOp["type"]> = Extract<ReviewOp, { type: T }>;
const reviewOps: { [T in ReviewOp["type"]]: Rule<R<T>> } = {
  addSuggestion: shape<R<"addSuggestion">>({ type: word, s: suggestion, moved: yes }, { type: missing, s: missing }),
  removeSuggestion: shape<R<"removeSuggestion">>({ type: word, id: text }, { type: missing, id: missing }),
  growSuggestion: shape<R<"growSuggestion">>({ type: word, id: text, end: position }, { type: missing, id: missing, end: missing }),
  addThread: shape<R<"addThread">>({ type: word, t: thread }, { type: missing, t: missing }),
  removeThread: shape<R<"removeThread">>({ type: word, id: text }, { type: missing, id: missing }),
  addComment: shape<R<"addComment">>({ type: word, threadId: text, c: comment }, { type: missing, threadId: missing, c: missing }),
  removeComment: shape<R<"removeComment">>({ type: word, threadId: text, commentId: text }, { type: missing, threadId: missing, commentId: missing }),
  editComment: shape<R<"editComment">>({ type: word, threadId: text, commentId: text, body: runs }, { type: missing, threadId: missing, commentId: missing, body: missing }),
  setThreadStatus: shape<R<"setThreadStatus">>({ type: word, threadId: text, status: word }, { type: missing, threadId: missing, status: missing }),
};
const reviewOp = complete(either<ReviewOp>("type", reviewOps));

/** Null for one that can't be carried out. */
export const soundReviewOp = (v: ReviewOp): ReviewOp | null => reviewOp(v, nothingFound()) ?? null;
export const soundReview = (layer: ReviewLayer): ReviewLayer => review(layer, nothingFound()) ?? review({}, nothingFound())!;

/** Whether an operation has what it needs, and leaves a document that others can edit. A style
 *  in it, say, can be malformed all the same, as an editor copies that from the document. One
 *  of an unknown kind may come from a later version. */
export function isPossibleOp(v: Op | ReviewOp): boolean {
  const found = nothingFound();
  const isEdit = Object.hasOwn(ops, v.type);
  const kinds: object = isEdit ? ops : reviewOps;
  return !Object.hasOwn(kinds, v.type) || ((kinds as Record<string, Rule<unknown>>)[v.type]!(v, found) !== undefined && !found.lost && !(isEdit && found.broken));
}

const nothingFound = (): Found => ({ depth: 0, unnamed: 0, lost: false, broken: false });

/** The document with everything in it of the type that it has to be, or `doc` itself if that
 *  is so already. */
export const soundDocument = (doc: Document): Document => document(doc, nothingFound()) ?? document({}, nothingFound())!;
