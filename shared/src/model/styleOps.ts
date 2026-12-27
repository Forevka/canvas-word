// The named styles as operations: one style at a time, so that two people who make or change
// different ones at once keep both, and undoing takes back only one's own.

import { BIBLIOGRAPHY_BLOCK, BIBLIOGRAPHY_STYLE_ID } from "../citations/derive";
import type { Document } from "./document";
import type { Op } from "./ops";
import { defaultStylesheet, styleById, type NamedStyle, type Stylesheet } from "./stylesheet";

export type StyleOp = Extract<Op, { type: "setStyle" | "setDefaultStyle" }>;

/** The styles after `op`, whether or not one that it takes away is in use. */
export function restyleSheet(sheet: Stylesheet, op: StyleOp): Stylesheet {
  if (op.type === "setDefaultStyle") return { ...sheet, defaultStyleId: op.id };
  const { id, style } = op;
  const styles = sheet.styles.filter((s) => s.id !== id || style);
  const i = styles.findIndex((s) => s.id === id);
  const before = op.before === undefined ? -1 : styles.findIndex((s) => s.id === op.before);
  if (style) styles.splice(i >= 0 ? i : before >= 0 ? before : styles.length, i >= 0 ? 1 : 0, style);
  return { ...sheet, styles };
}

/** Does any text have this style, or another style build on it? */
function isUsed(doc: Document, sheet: Stylesheet, id: string): boolean {
  const names = (v: unknown): boolean => {
    if (typeof v !== "object" || v === null) return false;
    if (Array.isArray(v)) return v.some(names);
    return Object.entries(v).some(([k, x]) =>
      ((k === "namedStyle" || k === "charStyleId") && x === id) || (id === BIBLIOGRAPHY_STYLE_ID && k === "customType" && x === BIBLIOGRAPHY_BLOCK) || names(x));
  };
  return sheet.defaultStyleId === id || sheet.styles.some((s) => s.basedOn === id && s.id !== id) || names([doc.blocks, doc.section, doc.footnotes, doc.endnotes]);
}

/** Carry out `op`. What it returns as its inverse takes away a style that `op` has added only
 *  if nobody else uses it by then. */
export function applyStyleOp(doc: Document, op: StyleOp): { doc: Document; inverse: Op } {
  const sheet = doc.stylesheet ?? defaultStylesheet();
  if (op.type === "setDefaultStyle") {
    return { doc: { ...doc, stylesheet: restyleSheet(sheet, op) }, inverse: { type: "setDefaultStyle", id: sheet.defaultStyleId } };
  }
  const i = sheet.styles.findIndex((s) => s.id === op.id);
  const was = sheet.styles[i];
  if (!was && !op.style) return { doc, inverse: op };
  if (was && op.unused && isUsed(doc, sheet, op.id)) return { doc, inverse: { type: "setStyle", id: op.id, style: was } };
  const next = op.style ? undefined : sheet.styles[i + 1];
  return {
    doc: { ...doc, stylesheet: restyleSheet(sheet, op) },
    inverse: { type: "setStyle", id: op.id, style: was ?? null, ...(was ? {} : { unused: true as const }), ...(next ? { before: next.id } : {}) },
  };
}

/** The same style, however its fields are ordered. Those that are `undefined` don't count. */
const same = (a: unknown, b: unknown): boolean => {
  if (a === b) return true;
  if (typeof a !== "object" || typeof b !== "object" || !a || !b || Array.isArray(a) !== Array.isArray(b)) return false;
  const [x, y] = [a, b] as [Record<string, unknown>, Record<string, unknown>];
  return [...new Set([...Object.keys(x), ...Object.keys(y)])].every((k) => same(x[k], y[k]));
};

/** What `setStylesheet` changes, one style at a time. Commands write all styles, which is how a
 *  server of protocol version 1 has to get them (`apart` false): then the reverse. */
export function shareStyles(doc: Document, op: Op, apart: boolean): Op[] {
  if (!apart) return op.type === "setStyle" || op.type === "setDefaultStyle" ? [{ type: "setStylesheet", stylesheet: applyStyleOp(doc, op).doc.stylesheet ?? defaultStylesheet() }] : [op];
  if (op.type !== "setStylesheet") return [op];
  const [was, now] = [doc.stylesheet ?? defaultStylesheet(), op.stylesheet];
  if (!same(was.carried, now.carried)) return [op];
  const gone = was.styles.filter((s) => !styleById(now, s.id));
  const set = now.styles.filter((s) => !same(styleById(was, s.id), s));
  return [
    ...set.map((style: NamedStyle): Op => ({ type: "setStyle", id: style.id, style })),
    ...(was.defaultStyleId === now.defaultStyleId ? [] : [{ type: "setDefaultStyle", id: now.defaultStyleId } as const]),
    ...gone.map((s): Op => ({ type: "setStyle", id: s.id, style: null })),
  ];
}
