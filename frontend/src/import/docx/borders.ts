// Table border & shading decode + cascade resolution.
//
// OOXML resolves a cell edge through: table style (styles.xml) → table direct
// (w:tblBorders) → cell direct (w:tcBorders), with the table layer choosing its
// OUTER edge (top/left/bottom/right) on the table boundary and its INTERIOR
// edge (insideH/insideV) between cells. A cell's own w:tcBorders are already
// written per-edge by Word, so they map straight onto the named edge.
//
// "First definition wins" (incl. an explicit w:val="nil" → no line), so the
// cascade picks the most-specific source that DEFINES the edge, even to suppress.

import { paraBorderSpacePx, type CellBorder, type CellBorders, type ParaBorders, type TableBorders } from "@cw/shared";
import type { IRBorders, IRCellMargin, IRParaBorders, IRRawBorder } from "./types";
import { round2 } from "./units";
import { attr, el, numAttr, type XmlNode } from "./xml";

const EDGES: [keyof IRBorders, string][] = [
  ["top", "w:top"],
  ["left", "w:left"],
  ["bottom", "w:bottom"],
  ["right", "w:right"],
  ["insideH", "w:insideH"],
  ["insideV", "w:insideV"],
];

export function decodeBorders(bordersEl: XmlNode | undefined): IRBorders | undefined {
  if (!bordersEl) return undefined;
  const out: IRBorders = {};
  for (const [key, tag] of EDGES) {
    const e = el(bordersEl, tag);
    if (!e) continue;
    const raw: IRRawBorder = { val: attr(e, "w:val") ?? "single" };
    const sz = numAttr(e, "w:sz");
    if (sz !== undefined) raw.sizeEighthPt = sz;
    const color = attr(e, "w:color");
    if (color) raw.color = color;
    out[key] = raw;
  }
  return Object.keys(out).length > 0 ? out : undefined;
}

/** w:shd → paragraph/cell shading, tri-state (issue #147):
 *  - a CSS fill string when the element carries a real fill (or a pattern with a
 *    concrete foreground color),
 *  - `null` when the element is PRESENT but resolves to no fill
 *    (`w:val="clear"/"nil"` with `w:fill="auto"` — Word's "Shading → No Color",
 *    an explicit override that clears an inherited style fill),
 *  - `undefined` when the element is absent (inherit from the cascade).
 *  Cell/table callers use a truthiness check and so still treat `null` as "no
 *  shading here" (unchanged); only the paragraph path keeps the `null` (via a
 *  `!== undefined` check) so an explicit clear can override an inherited fill. */
export function decodeShdFill(shd: XmlNode | undefined): string | null | undefined {
  if (!shd) return undefined;
  const fill = attr(shd, "w:fill");
  if (fill && fill !== "auto") return `#${fill.toLowerCase()}`;
  // Pattern shading with a foreground color but "auto" fill — approximate with
  // the pattern color so e.g. a solid-color cell still shows.
  const val = attr(shd, "w:val");
  const color = attr(shd, "w:color");
  if (val && val !== "clear" && val !== "nil" && color && color !== "auto") {
    return `#${color.toLowerCase()}`;
  }
  return null; // element present but no effective fill → explicit clear
}

/** Merge two border sets edge-by-edge (child overrides parent) — for resolving
 *  a table style's basedOn chain. */
export function mergeBorders(base: IRBorders | undefined, over: IRBorders | undefined): IRBorders | undefined {
  if (!base) return over;
  if (!over) return base;
  return { ...base, ...over };
}

export interface BorderSources {
  cell?: IRBorders | undefined;
  /** Of the table style's conditions, the more specific later. They are over the table's own lines. */
  conds?: readonly { cond: string; borders: IRBorders }[] | undefined;
  table?: IRBorders | undefined;
  style?: IRBorders | undefined;
}

export interface CellPosition {
  top: boolean;
  bottom: boolean;
  left: boolean;
  right: boolean;
}

/** Collapse the cascade for one cell into concrete per-edge borders. */
export function resolveCellBorders(src: BorderSources, pos: CellPosition): CellBorders {
  const pick = (named: keyof IRBorders, inside: keyof IRBorders, outer: boolean): IRRawBorder | undefined => {
    // Cell edges are named directly; the table/style layers use the named edge
    // on the boundary and the inside edge between cells.
    const beneath = src.table?.[outer ? named : inside] ?? src.style?.[outer ? named : inside];
    const own = src.cell?.[named];
    // "none" of no width, in a cell, says nothing about the table's lines, only about the conditions'.
    if (own) return own.val === "none" && !own.sizeEighthPt ? beneath : own;
    for (let i = (src.conds?.length ?? 0) - 1; i >= 0; i--) {
      const { cond, borders } = src.conds![i]!;
      // A condition is for a row, a column or a corner cell: between its cells are its inside lines.
      const row = cond === "firstRow" || cond === "lastRow" || cond.endsWith("Horz");
      const column = cond === "firstCol" || cond === "lastCol" || cond.endsWith("Vert");
      const across = named === "left" || named === "right";
      const said = borders[(row && across) || (column && !across) ? (outer ? named : inside) : named];
      if (said) return said;
    }
    return beneath;
  };

  const out: CellBorders = {};
  const top = toCellBorder(pick("top", "insideH", pos.top));
  if (top) out.top = top;
  const bottom = toCellBorder(pick("bottom", "insideH", pos.bottom));
  if (bottom) out.bottom = bottom;
  const left = toCellBorder(pick("left", "insideV", pos.left));
  if (left) out.left = left;
  const right = toCellBorder(pick("right", "insideV", pos.right));
  if (right) out.right = right;
  return out;
}

/** Map an IRBorders' four outer edges to model CellBorders (used by table-style
 *  conditional bands, which apply per-cell). Inside edges (insideH/V) are not
 *  represented in per-cell CellBorders and are dropped. */
export function cellBordersFromIR(b: IRBorders | undefined): CellBorders | undefined {
  if (!b) return undefined;
  const out: CellBorders = {};
  const t = toCellBorder(b.top); if (t) out.top = t;
  const r = toCellBorder(b.right); if (r) out.right = r;
  const bot = toCellBorder(b.bottom); if (bot) out.bottom = bot;
  const l = toCellBorder(b.left); if (l) out.left = l;
  return Object.keys(out).length > 0 ? out : undefined;
}

/** Map a table-level IRBorders to model TableBorders, PRESERVING the two interior
 *  edges (insideH/insideV) so w:tblBorders round-trips intact (unlike
 *  cellBordersFromIR, which targets the four per-cell edges only). */
export function tableBordersFromIR(b: IRBorders | undefined): TableBorders | undefined {
  if (!b) return undefined;
  const out: TableBorders = {};
  const t = toCellBorder(b.top); if (t) out.top = t;
  const r = toCellBorder(b.right); if (r) out.right = r;
  const bot = toCellBorder(b.bottom); if (bot) out.bottom = bot;
  const l = toCellBorder(b.left); if (l) out.left = l;
  const ih = toCellBorder(b.insideH); if (ih) out.insideH = ih;
  const iv = toCellBorder(b.insideV); if (iv) out.insideV = iv;
  return Object.keys(out).length > 0 ? out : undefined;
}

/** Map raw w:pBdr edges to model ParaBorders (each edge collapses through the
 *  same px/style conversion as table cell borders). Returns undefined when no
 *  edge survives (all nil/none). */
export function paraBordersFromIR(b: IRParaBorders | undefined): ParaBorders | undefined {
  if (!b) return undefined;
  const out: ParaBorders = {};
  for (const edge of ["top", "right", "bottom", "left", "between"] as const) {
    const border = toCellBorder(b[edge]);
    if (!border) continue;
    const spacePx = round2(((b[edge]!.spacePt ?? 0) * 96) / 72);
    if (spacePx !== round2(paraBorderSpacePx(edge, border))) border.spacePx = spacePx;
    out[edge] = border;
  }
  return Object.keys(out).length > 0 ? out : undefined;
}

/** Map a raw run border (w:bdr) to a model CellBorder, reusing the same px/style
 *  collapse as table/paragraph edges. Returns undefined for nil/none. */
export function runBorderFromIR(raw: IRRawBorder | undefined): CellBorder | undefined {
  return toCellBorder(raw);
}

function toCellBorder(raw: IRRawBorder | undefined): CellBorder | undefined {
  if (!raw || raw.val === "nil" || raw.val === "none") return undefined;
  // w:sz is eighths of a point: px = sz/8 pt × 96/72 = sz/6. Rows and paragraphs are higher
  // by exactly that in Word: with 0 not at all, though a hairline is drawn. The painters see
  // to it that a thin line stays visible.
  const widthPx = round2((raw.sizeEighthPt ?? 4) / 6);
  const color = !raw.color || raw.color === "auto" ? "#000000" : `#${raw.color.toLowerCase()}`;
  const border: CellBorder = { color, widthPx };
  const style = mapBorderStyle(raw.val);
  if (style !== "single") border.style = style;
  return border;
}

function mapBorderStyle(val: string): NonNullable<CellBorder["style"]> {
  if (val === "double") return "double";
  if (/dash/i.test(val)) return "dashed";
  if (/dot/i.test(val)) return "dotted";
  return "single"; // single, thick, wave, 3D variants → a plain line
}

/** w:tcMar / w:tblCellMar → per-side twips. Each side is a <w:top w:w=".."/> etc.
 *  Returns undefined when no side is present so the cascade can fall through. */
export function decodeCellMargin(node: XmlNode | undefined): IRCellMargin | undefined {
  if (!node) return undefined;
  const m: IRCellMargin = {};
  for (const [side, ...names] of [["top", "w:top"], ["right", "w:right", "w:end"], ["bottom", "w:bottom"], ["left", "w:left", "w:start"]] as const) {
    const width = names.map((name) => numAttr(el(node, name), "w:w")).find((w) => w !== undefined);
    if (width !== undefined) m[side] = width;
  }
  return Object.keys(m).length > 0 ? m : undefined;
}
