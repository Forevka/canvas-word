// styles.xml → StyleResolver. This is where docx fidelity lives or dies:
// most real-world formatting (fonts, sizes, heading looks) arrives through the
// style cascade, not direct formatting.
//
// Resolution order (ECMA-376 §17.7.2):
//   docDefaults → table style and its bands → paragraph-style basedOn chain → character-style chain → direct
//
// Within a basedOn chain, properties inherit child-over-parent (plain override).
// ACROSS the hierarchy levels, *toggle* properties (bold/italic/strike/vanish)
// combine by XOR (§17.7.3): paragraph style bold + character style bold = NOT
// bold. Direct formatting is absolute and exempt from XOR. Getting this wrong
// is the classic "everything is bold" import bug.
//
// Theme indirections (w:asciiTheme, w:themeColor) are translated to concrete
// values here, after merging — any layer may carry the reference.

import { activeConds, cellCondFlags, type Carried, type TableCond, type TableCondOverrides } from "@cw/shared";
import { carry, CARRY, escapeAttr } from "./carry";
import { decodeBorders, decodeCellMargin, decodeShdFill, mergeBorders } from "./borders";
import { decodeParaProps, decodeRunProps } from "./props";
import { applyTintShade, themeColor, themeFont, type Theme } from "./theme";
import type { IRBorders, IRCellMargin, IRParaProps, IRRunProps, IRTable } from "./types";
import { WarningSink } from "./types";
import { attr, el, els, numAttr, parseXml, rootEl, val, type XmlNode } from "./xml";

export interface StyleDef {
  id: string;
  type: string; // "paragraph" | "character" | "table" | "numbering"
  /** w:name — the human-readable name ("Heading 2"); generated documents use
   *  opaque numeric styleIds, so the NAME is what the style gallery shows. */
  name?: string;
  basedOnId?: string;
  /** What the model doesn't know (see carry.ts). */
  carried?: Carried;
  /** The same of its w:tblPr. */
  tableCarried?: Carried;
  rPr: IRRunProps;
  pPr: IRParaProps;
  /** Table styles only: w:tblPr/w:tblBorders. */
  tblBorders?: IRBorders;
  /** Table styles only: w:tblPr/w:shd → CSS fill. */
  tblShd?: string;
  /** Table styles only: each w:tblStylePr conditional band, keyed by its w:type
   *  (firstRow, band1Horz, …) — these map 1:1 to the model's TableCond. */
  tblStylePr?: Record<string, TblCondDef>;
  /** Table styles only: w:tblPr/w:tblCellMar and w:tblPr/w:tblInd. */
  marginTwips?: IRCellMargin;
  tblIndentTwips?: number;
  /** Table styles only: w:tblStyleRowBandSize / w:tblStyleColBandSize. */
  rowBandSize?: number;
  colBandSize?: number;
}

/** One w:tblStylePr conditional band's captured formatting. */
export interface TblCondDef {
  rPr: IRRunProps;
  pPr: IRParaProps;
  marginTwips?: IRCellMargin;
  borders?: IRBorders;
  shd?: string;
}

/** What a table style says about what is in a cell: between the defaults and the styles of its
 *  paragraphs. */
export interface TableLayer {
  key: string;
  /** Lines of the conditions that hold for the cell, the more specific later. */
  lines: { cond: TableCond; borders: IRBorders }[];
  run: IRRunProps;
  para: IRParaProps;
  marginTwips: Required<IRCellMargin>;
}

/** A table style's borders/shd, with its basedOn chain already collapsed. */
export interface ResolvedTableStyle {
  borders?: IRBorders;
  shd?: string;
}

export interface StylesData {
  docDefaultsRun: IRRunProps;
  docDefaultsPara: IRParaProps;
  styles: Map<string, StyleDef>;
  /** The w:default="1" paragraph style (usually "Normal") — applies to
   *  paragraphs that carry no w:pStyle at all. */
  defaultParaStyleId?: string;
  /** The same for tables ("Normal Table"). */
  defaultTableStyleId?: string;
  /** What the model doesn't know (see carry.ts). */
  carried?: Carried;
}

export const EMPTY_STYLES: StylesData = { docDefaultsRun: {}, docDefaultsPara: {}, styles: new Map() };

/** w:tblInd in twips, also 0. One in percent isn't read. */
export function decodeTableIndent(tblPr: XmlNode): number | undefined {
  const node = el(tblPr, "w:tblInd");
  const type = node && attr(node, "w:type");
  return type === "dxa" || type === undefined ? numAttr(node, "w:w") : undefined;
}

export function parseStylesXml(xmlText: string, warnings: WarningSink): StylesData {
  const data: StylesData = { docDefaultsRun: {}, docDefaultsPara: {}, styles: new Map() };
  const root = rootEl(parseXml(xmlText, "styles.xml"), "w:styles");
  if (!root) return data;
  const kept = carry(root, CARRY.styles);
  if (kept) data.carried = kept;

  const docDefaults = el(root, "w:docDefaults");
  if (docDefaults) {
    const rPrDefault = el(docDefaults, "w:rPrDefault");
    const rPr = rPrDefault && el(rPrDefault, "w:rPr");
    if (rPr) data.docDefaultsRun = decodeRunProps(rPr);
    const pPrDefault = el(docDefaults, "w:pPrDefault");
    const pPr = pPrDefault && el(pPrDefault, "w:pPr");
    if (pPr) data.docDefaultsPara = decodeParaProps(pPr, warnings);
  }

  for (const style of els(root, "w:style")) {
    const id = attr(style, "w:styleId");
    const type = attr(style, "w:type");
    if (!id || !type) continue;
    const rPrEl = el(style, "w:rPr");
    const pPrEl = el(style, "w:pPr");
    const def: StyleDef = {
      id,
      type,
      rPr: rPrEl ? decodeRunProps(rPrEl, type === "character") : {},
      pPr: pPrEl ? decodeParaProps(pPrEl, warnings) : {},
    };
    const carried = carry(style, CARRY.style);
    if (carried) def.carried = carried;
    const fonts = rPrEl && !def.rPr.fontAscii ? carry(rPrEl, CARRY.styleRun) : undefined;
    if (fonts?.["w:rFonts"]?.includes("Theme=")) def.carried = { ...def.carried, ...fonts };
    const name = val(style, "w:name");
    if (name) def.name = name;
    const basedOnId = val(style, "w:basedOn");
    if (basedOnId) def.basedOnId = basedOnId;
    if (type === "table") {
      const tblPr = el(style, "w:tblPr");
      if (tblPr) {
        const kept = { ...carry(tblPr, CARRY.tableStyle), ...carry(el(tblPr, "w:tblBorders"), CARRY.tableStyleBorders) };
        if (Object.keys(kept).length > 0) def.tableCarried = kept;
        const borders = decodeBorders(el(tblPr, "w:tblBorders"));
        if (borders) def.tblBorders = borders;
        const shd = decodeShdFill(el(tblPr, "w:shd"));
        if (shd) def.tblShd = shd;
        const margin = decodeCellMargin(el(tblPr, "w:tblCellMar"));
        if (margin) def.marginTwips = margin;
        const indent = decodeTableIndent(tblPr);
        if (indent !== undefined) def.tblIndentTwips = indent;
        const rowBand = val(tblPr, "w:tblStyleRowBandSize");
        if (rowBand && Number.isFinite(Number(rowBand))) def.rowBandSize = Number(rowBand);
        const colBand = val(tblPr, "w:tblStyleColBandSize");
        if (colBand && Number.isFinite(Number(colBand))) def.colBandSize = Number(colBand);
      }
      const conds: Record<string, TblCondDef> = {};
      for (const sp of els(style, "w:tblStylePr")) {
        const condType = attr(sp, "w:type");
        if (!condType) continue;
        const rPrEl = el(sp, "w:rPr");
        const pPrEl = el(sp, "w:pPr");
        const tcPr = el(sp, "w:tcPr");
        const cond: TblCondDef = {
          rPr: rPrEl ? decodeRunProps(rPrEl) : {},
          pPr: pPrEl ? decodeParaProps(pPrEl, warnings) : {},
        };
        const cb = tcPr && decodeBorders(el(tcPr, "w:tcBorders"));
        if (cb) cond.borders = cb;
        const cs = tcPr && decodeShdFill(el(tcPr, "w:shd"));
        if (cs) cond.shd = cs;
        const margin = tcPr && decodeCellMargin(el(tcPr, "w:tcMar"));
        if (margin) cond.marginTwips = margin;
        conds[condType] = cond;
      }
      if (Object.keys(conds).length > 0) def.tblStylePr = conds;
    }
    data.styles.set(id, def);
    const isDefault = attr(style, "w:default");
    if (type === "paragraph" && (isDefault === "1" || isDefault === "true")) {
      data.defaultParaStyleId = id;
    }
    if (type === "table" && (isDefault === "1" || isDefault === "true")) data.defaultTableStyleId = id;
  }
  // Files of other programs (OnlyOffice) don't always say which one is the default. Word then
  // takes the one with this name. Not so for tables.
  const normal = [...data.styles.values()].find((x) => x.type === "paragraph" && x.name?.toLowerCase() === "normal");
  if (data.defaultParaStyleId === undefined && normal) data.defaultParaStyleId = normal.id;
  return data;
}

/** The padding of cells in Word, in twips, which each table's w:tblCellMar and each cell's
 *  w:tcMar override per side: with its own table style (TableNormal) and those based on it, with
 *  other styles, and with none. Measured. Vertical is 0 — a single-line row is only as tall as
 *  its line. */
const WORD_PADDING = { top: 0, right: 108, bottom: 0, left: 108 };
const NO_PADDING = { top: 0, right: 0, bottom: 0, left: 0 };
const UNSTYLED_PADDING = { top: 0, right: 10, bottom: 0, left: 10 };
/** Without w:tblLook. */
const DEFAULT_LOOK = { firstRow: true, firstCol: true, bandRows: true };

/** What the style of a table (or the default one) makes of the cell at a place in it. */
export type TableLayers = (styleId: string | undefined, look: IRTable["look"], row: number, col: number, rows: number, cols: number) => TableLayer;

export function createTableLayers(data: StylesData): TableLayers {
  const layers = new Map<string, TableLayer>();
  return (styleId, look, row, col, rows, cols) => {
    const chain = styleChain(data, styleId !== undefined && data.styles.has(styleId) ? styleId : data.defaultTableStyleId);
    const size = (k: "rowBandSize" | "colBandSize"): number => chain.reduce((n, s) => s[k] ?? n, 1);
    const flags = cellCondFlags(row, col, rows, cols, { ...(look ?? DEFAULT_LOOK), rowBandSize: size("rowBandSize"), colBandSize: size("colBandSize") });
    // For its lines a last row or column has the stripes too, where the style says nothing of its own.
    const says = (cond: TableCond): boolean => chain.some((s) => s.tblStylePr?.[cond]);
    const on: TableCondOverrides = look ?? DEFAULT_LOOK;
    const drawn = cellCondFlags(row, col, rows, cols, { ...on, lastRow: !!on.lastRow && says("lastRow"), lastCol: !!on.lastCol && says("lastCol"), rowBandSize: size("rowBandSize"), colBandSize: size("colBandSize") });
    const key = `${chain.at(-1)?.id ?? ""} ${JSON.stringify(flags)} ${JSON.stringify(drawn)}`;
    const known = layers.get(key);
    if (known) return known;
    const own = data.styles.get(data.defaultTableStyleId ?? "")?.name?.toLowerCase() === "normal table";
    const standard = own && chain.some((s) => s.id === data.defaultTableStyleId);
    const layer: TableLayer = { key, lines: [], run: {}, para: {}, marginTwips: { ...(standard ? WORD_PADDING : chain.length > 0 ? NO_PADDING : UNSTYLED_PADDING) } };
    const add = (c: { rPr: IRRunProps; pPr: IRParaProps; marginTwips?: IRCellMargin }): void => {
      layer.run = mergeRun(layer.run, c.rPr);
      layer.para = mergeProps(layer.para, c.pPr);
      layer.marginTwips = { ...layer.marginTwips, ...c.marginTwips };
    };
    // Word doesn't heed what its own default style says about padding.
    for (const s of chain) add(own && s.id === data.defaultTableStyleId ? { rPr: s.rPr, pPr: s.pPr } : s);
    for (const cond of activeConds(flags)) for (const s of chain) if (s.tblStylePr?.[cond]) add(s.tblStylePr[cond]);
    for (const cond of activeConds(drawn)) {
      let lines: IRBorders | undefined;
      for (const s of chain) lines = mergeBorders(lines, s.tblStylePr?.[cond]?.borders);
      // Word draws no stripes for a style that doesn't say how wide they are.
      const stripe = cond.endsWith("Horz") ? "rowBandSize" : cond.endsWith("Vert") ? "colBandSize" : undefined;
      if (lines && cond !== "wholeTable" && (!stripe || chain.some((s) => s[stripe]))) layer.lines.push({ cond, borders: lines });
    }
    layers.set(key, layer);
    return layer;
  };
}

/** A style and those it is based on, the root first. */
function styleChain(data: StylesData, id: string | undefined): StyleDef[] {
  const chain: StyleDef[] = [];
  const seen = new Set<string>(); // cycle guard (corrupt files exist)
  for (let cur = data.styles.get(id ?? ""); cur && !seen.has(cur.id); cur = cur.basedOnId ? data.styles.get(cur.basedOnId) : undefined) {
    seen.add(cur.id);
    chain.unshift(cur);
  }
  return chain;
}

/** The indent of a table from its style, or the default one. The style "Normal Table" has Word's own,
 *  whatever the file says. None: nothing says so, which isn't the same as 0 before Word 2013. */
export function styledIndent(data: StylesData, styleId: string | undefined): number | undefined {
  let indent: number | undefined;
  for (const def of styleChain(data, styleId !== undefined && data.styles.has(styleId) ? styleId : data.defaultTableStyleId)) {
    const own = def.id === data.defaultTableStyleId && def.name?.toLowerCase() === "normal table";
    indent = own ? 0 : (def.tblIndentTwips ?? indent);
  }
  return indent;
}

/** Collapse a table style's basedOn chain into one borders/shd spec
 *  (root → leaf, child overriding per edge). */
export function resolveTableStyle(data: StylesData, styleId: string): ResolvedTableStyle {
  let borders: IRBorders | undefined;
  let shd: string | undefined;
  for (const def of styleChain(data, styleId)) {
    borders = mergeBorders(borders, def.tblBorders);
    if (def.tblShd !== undefined) shd = def.tblShd;
  }
  const out: ResolvedTableStyle = {};
  if (borders) out.borders = borders;
  if (shd !== undefined) out.shd = shd;
  return out;
}

// ---------------------------------------------------------------------------
// Resolver

export interface StyleResolver {
  /** Effective run props: cascade + direct formatting, theme refs translated. */
  run(pStyleId: string | undefined, direct: IRRunProps, table?: TableLayer): IRRunProps;
  /** Effective paragraph props: cascade + direct formatting. */
  para(direct: IRParaProps, table?: TableLayer): IRParaProps;
  /** True when this style (or a basedOn ancestor) is a built-in heading — its
   *  w:name is "Heading 1".."Heading 9". Such a paragraph is kept with a
   *  figure that follows it. */
  isHeading(pStyleId: string | undefined): boolean;
  /** True when it is the one for captions, or based on it. */
  isCaption(pStyleId: string | undefined): boolean;
  /** Is there such a style in the file? */
  has(styleId: string | undefined): boolean;
}

/** Toggle properties per §17.7.3 — XOR across hierarchy levels.
 *  (underline is NOT a toggle: it's an enumerated value, plain override.) */
const RUN_TOGGLES = ["bold", "italic", "strikethrough", "vanish", "caps", "smallCaps"] as const;

/** The indent of a list's level replaces that of the styles before it. Without numbers there is none. */
function withoutIndent({ indentLeftTwips: _, indentFirstLineTwips: __, ...rest }: IRParaProps): IRParaProps {
  return rest;
}

/** `oldTables`: before Word 2013, 12 pt and alignment to the left in a paragraph style counted
 *  as nothing said when the table style said otherwise. */
export function createStyleResolver(data: StylesData, theme: Theme, oldTables = false): StyleResolver {
  // basedOn chains resolved root→leaf with override semantics, memoized per style.
  const chainRunCache = new Map<string, IRRunProps>();
  const chainParaCache = new Map<string, IRParaProps>();

  const chainOf = (id: string): StyleDef[] => styleChain(data, id);

  const chainRun = (id: string): IRRunProps => {
    let out = chainRunCache.get(id);
    if (!out) {
      out = chainOf(id).reduce<IRRunProps>((acc, def) => mergeRun(acc, def.rPr), {});
      chainRunCache.set(id, out);
    }
    return out;
  };

  const chainPara = (id: string): IRParaProps => {
    let out = chainParaCache.get(id);
    if (!out) {
      out = chainOf(id).reduce<IRParaProps>((acc, def) => mergeProps(def.pPr.list !== undefined ? withoutIndent(acc) : acc, def.pPr), {});
      chainParaCache.set(id, out);
    }
    return out;
  };

  // Style-layer run props (no direct formatting) memoized by (pStyle, rStyle) —
  // a 70-page document reuses a handful of combinations thousands of times.
  const layerCache = new Map<string, IRRunProps>();
  const styleLayerRun = (pStyleId: string | undefined, rStyleId: string | undefined, table: TableLayer | undefined): IRRunProps => {
    const key = `${pStyleId ?? ""}|${rStyleId ?? ""}|${table?.key ?? ""}`;
    let out = layerCache.get(key);
    if (out) return out;

    let p = pStyleId ? chainRun(pStyleId) : {};
    const r = rStyleId ? chainRun(rStyleId) : {};
    const t = table?.run ?? {};
    if (oldTables && t.sizeHalfPoints !== undefined && p.sizeHalfPoints === 24) p = { ...p, sizeHalfPoints: t.sizeHalfPoints };
    out = mergeRun(mergeRun(mergeRun(data.docDefaultsRun, t), p), r);

    // Toggles: XOR across levels, overriding what the plain merge produced.
    for (const k of RUN_TOGGLES) {
      const said = [data.docDefaultsRun, t, p, r].filter((l) => l[k] !== undefined);
      if (said.length > 0) out[k] = said.filter((l) => l[k]).length % 2 === 1;
    }
    layerCache.set(key, out);
    return out;
  };

  return {
    run(pStyleId, direct, table) {
      const effectivePid = pStyleId ?? data.defaultParaStyleId;
      const layer = styleLayerRun(effectivePid, direct.styleId, table);
      // Direct formatting is absolute — toggles included (§17.7.3 exempts it from XOR).
      const merged = mergeRun(layer, direct);
      // A run keeps the reference that is its own. One of a style is kept where the theme names no
      // font for the Latin text (Japanese themes name theirs by script): nothing else says it then.
      const out = translateTheme(merged);
      if (direct.themeFonts) out.themeFonts = direct.themeFonts;
      else if (!merged.fontThemeAscii || out.fontAscii) delete out.themeFonts;
      if (out.themeFonts && theme.fontSchemeId) out.themeId = theme.fontSchemeId;
      const latin = out.fontAscii ?? out.fontHAnsi;
      if (latin) {
        if ((direct.fontEastAsia ?? direct.fontThemeEastAsia) && out.fontEastAsia === latin && (translateTheme(layer).fontEastAsia ?? latin) !== latin) out.ownEastAsia = true;
        // The model has no word for a font that is the Latin one too, so the reference has to say it.
        for (const [slot, font] of [["cs", out.fontCs], ["eastAsia", out.fontEastAsia]] as const) {
          if (font === latin && out.themeFonts && !new RegExp(` w:${slot}(?:T|t|=)`).test(out.themeFonts)) out.themeFonts = out.themeFonts.replace(/\s*\/>$/, () => ` w:${slot}="${escapeAttr(font)}"/>`);
        }
      }
      return out;
    },
    para(direct, table) {
      const pid = direct.styleId ?? data.defaultParaStyleId;
      let chain = pid ? chainPara(pid) : {};
      if (oldTables && table?.para.align && chain.align === "left") chain = { ...chain, align: table.para.align };
      let eff = table ? mergeProps(data.docDefaultsPara, table.para) : data.docDefaultsPara;
      eff = mergeProps(chain.list !== undefined ? withoutIndent(eff) : eff, chain);
      eff = mergeProps(direct.list !== undefined ? withoutIndent(eff) : eff, direct);
      // namedStyle in the model should reflect the document's own reference.
      if (direct.styleId) eff.styleId = direct.styleId;
      else delete eff.styleId;
      return eff;
    },
    isHeading(pStyleId) {
      if (!pStyleId) return false;
      // "heading" as a whole word, or immediately before a level digit — matches
      // "Heading 1" / "Heading1" (name or styleId) and named variants like "TOC
      // Heading Custom" (the TOC's own title style), but NOT "toc 1" (the entry
      // style) or "Subheading". Word's built-in headings use either name or id;
      // generated docs keep the human name on an opaque numeric id.
      const isHeadingLabel = (s: string | undefined): boolean => s !== undefined && /(^|\s)heading(\s|\d|$)/i.test(s);
      return chainOf(pStyleId).some((def) => isHeadingLabel(def.name) || isHeadingLabel(def.id));
    },
    isCaption: (pStyleId) => pStyleId !== undefined && chainOf(pStyleId).some((def) => def.name?.toLowerCase() === "caption"),
    has: (styleId) => styleId !== undefined && data.styles.has(styleId),
  };

  function translateTheme(props: IRRunProps): IRRunProps {
    const out = { ...props };
    if (!out.fontAscii && out.fontThemeAscii) {
      const font = themeFont(theme, out.fontThemeAscii);
      if (font) out.fontAscii = font;
    }
    if (!out.fontHAnsi && out.fontThemeHAnsi) {
      const font = themeFont(theme, out.fontThemeHAnsi);
      if (font) out.fontHAnsi = font;
    }
    if (!out.fontCs && out.fontThemeCs) {
      const font = themeFont(theme, out.fontThemeCs);
      if (font) out.fontCs = font;
    }
    if (!out.fontEastAsia && out.fontThemeEastAsia) {
      const font = themeFont(theme, out.fontThemeEastAsia);
      if (font) out.fontEastAsia = font;
    }
    if ((out.color === undefined || out.color === "auto") && out.colorTheme) {
      const base = themeColor(theme, out.colorTheme);
      // Apply w:themeTint / w:themeShade so a tinted/shaded theme color resolves to
      // its actual shade, not the flat base hex.
      if (base) out.color = applyTintShade(base, out.colorThemeTint, out.colorThemeShade);
    }
    if ((out.underlineColor === undefined || out.underlineColor === "auto") && out.underlineColorTheme) {
      const color = themeColor(theme, out.underlineColorTheme);
      if (color) out.underlineColor = color;
    }
    return out;
  }
}

// ---------------------------------------------------------------------------
// Property merging (defined fields of `add` override `base`)

/** Font and color each span two linked fields (concrete + theme ref). A layer
 *  that specifies either form of the slot replaces the whole slot — otherwise a
 *  child's concrete font would lose to a grandparent's lingering theme ref. */
function mergeRun(base: IRRunProps, add: IRRunProps): IRRunProps {
  const out: IRRunProps = { ...base };
  // Each w:rFonts slot (ascii / hAnsi / cs / eastAsia) cascades independently; a
  // layer that respecifies a slot (concrete or theme ref) replaces just that slot.
  if (add.fontAscii !== undefined || add.fontThemeAscii !== undefined) {
    delete out.fontAscii;
    delete out.fontThemeAscii;
  }
  if (add.fontHAnsi !== undefined || add.fontThemeHAnsi !== undefined) {
    delete out.fontHAnsi;
    delete out.fontThemeHAnsi;
  }
  if (add.fontCs !== undefined || add.fontThemeCs !== undefined) {
    delete out.fontCs;
    delete out.fontThemeCs;
  }
  if (add.fontEastAsia !== undefined || add.fontThemeEastAsia !== undefined) {
    delete out.fontEastAsia;
    delete out.fontThemeEastAsia;
  }
  if (add.color !== undefined || add.colorTheme !== undefined) {
    delete out.color;
    delete out.colorTheme;
    delete out.colorThemeTint; // tint/shade belong to the color slot — drop with it
    delete out.colorThemeShade;
  }
  // A w:u in `add` re-declares the WHOLE underline (style + color), so a child's
  // bare underline mustn't inherit a grandparent's lingering underline color.
  if (add.underline !== undefined || add.underlineStyle !== undefined || add.underlineColor !== undefined || add.underlineColorTheme !== undefined) {
    delete out.underlineStyle;
    delete out.underlineColor;
    delete out.underlineColorTheme;
  }
  return mergeProps(out, add);
}

function mergeProps<T extends object>(base: T, add: T): T {
  const out = { ...base };
  for (const [k, v] of Object.entries(add)) {
    if (v !== undefined) (out as Record<string, unknown>)[k] = v;
  }
  return out;
}
