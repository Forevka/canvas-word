// Presentation MathML string -> AST. The inverse of serialize.ts. Uses txml
// (worker-safe, ordered tree) like the docx importer. Namespace prefixes are
// matched by LOCAL name, so `<math>`, `<m:math>`, and `<mml:math>` all parse.

import { isElementNode, parse, type TNode } from "txml/txml";
import {
  emptyMathRow,
  type MathEquation,
  type MathMatrix,
  type MathNode,
  type MathRow,
  type MathVariant,
} from "@cw/shared";
import { MOST_CELLS } from "./marks";
import { attr, childEls, local, text } from "./xmlNode";

const KNOWN_VARIANTS = new Set<string>([
  "normal", "bold", "italic", "bold-italic", "double-struck", "fraktur",
  "bold-fraktur", "script", "bold-script", "sans-serif", "bold-sans-serif",
  "sans-serif-italic", "sans-serif-bold-italic", "monospace",
]);

/** Map a list of element children to nodes, collapsing to a single node or a row. */
const nodesOf = (els: TNode[]): MathNode[] => els.map(nodeFrom);
const rowOf = (els: TNode[]): MathRow => ({ type: "row", children: nodesOf(els) });
const slot = (els: TNode[], i: number): MathNode => (els[i] ? nodeFrom(els[i]!) : emptyMathRow());
/** A content slot holding ALL children: a lone child stays itself (no redundant
 *  mrow), several become a row, none becomes an empty placeholder. Keeping this
 *  collapsed is what makes parse∘serialize a fixed point. */
const collapse = (els: TNode[]): MathNode =>
  els.length === 0 ? emptyMathRow() : els.length === 1 ? nodeFrom(els[0]!) : rowOf(els);

/** Parse a standalone MathML string into an equation. Tolerant: a bare fragment
 *  (no `<math>` wrapper) is accepted and wrapped. */
export function parseMathml(xml: string): MathEquation {
  let roots: TNode[];
  try {
    roots = parse(xml, { keepWhitespace: true, decodeEntities: true }).filter(isElementNode);
  } catch {
    return { root: emptyMathRow(), display: false };
  }
  const mathEl = findMath(roots);
  if (!mathEl) {
    // No <math> wrapper — treat the top-level elements as the row contents.
    return { root: rowOf(roots), display: false };
  }
  return mathOf(mathEl);
}

/** The equation of a `<math>` element. */
export const mathOf = (mathEl: TNode): MathEquation => ({
  root: rowOf(childEls(mathEl)),
  display: (attr(mathEl, "display") ?? attr(mathEl, "mode")) === "block",
});

function findMath(roots: TNode[]): TNode | undefined {
  for (const r of roots) {
    if (local(r.tagName) === "math") return r;
    const deep = childEls(r).find((c) => local(c.tagName) === "math");
    if (deep) return deep;
  }
  return undefined;
}

function nodeFrom(n: TNode): MathNode {
  const els = childEls(n);
  switch (local(n.tagName)) {
    case "math":
    case "mrow":
    case "mstyle":
    case "mpadded":
      return rowOf(els);
    case "semantics":
      // The presentation node is the FIRST child; the rest are <annotation> /
      // <annotation-xml> metadata, not renderable content.
      return els[0] ? nodeFrom(els[0]!) : emptyMathRow();
    case "mi": {
      const v = attr(n, "mathvariant");
      return { type: "ident", text: text(n), ...(v && KNOWN_VARIANTS.has(v) ? { variant: v as MathVariant } : {}) };
    }
    case "mn": {
      const v = attr(n, "mathvariant");
      return { type: "number", text: text(n), ...(v && KNOWN_VARIANTS.has(v) ? { variant: v as MathVariant } : {}) };
    }
    case "mo": {
      const stretchy = attr(n, "stretchy");
      const form = attr(n, "form");
      const v = attr(n, "mathvariant");
      return {
        type: "op",
        text: text(n),
        ...(stretchy !== undefined ? { stretchy: stretchy !== "false" } : {}),
        ...(form === "prefix" || form === "infix" || form === "postfix" ? { form } : {}),
        ...(v === "bold" || v === "bold-italic" ? { variant: v } : {}),
      };
    }
    case "mtext":
      return { type: "text", text: text(n) };
    case "mspace": {
      const w = parseEm(attr(n, "width"));
      return { type: "space", ...(w !== undefined ? { widthEm: w } : {}) };
    }
    case "mfrac": {
      const bevelled = attr(n, "bevelled") === "true";
      const noBar = attr(n, "linethickness") === "0" || attr(n, "linethickness") === "0pt";
      return {
        type: "frac",
        num: slot(els, 0),
        den: slot(els, 1),
        ...(bevelled ? { bevelled: true } : {}),
        ...(noBar ? { thickness: "0" } : {}),
      };
    }
    case "msup":
      return { type: "script", base: slot(els, 0), sup: slot(els, 1) };
    case "msub":
      return { type: "script", base: slot(els, 0), sub: slot(els, 1) };
    case "msubsup":
      return { type: "script", base: slot(els, 0), sub: slot(els, 1), sup: slot(els, 2) };
    case "msqrt":
      return { type: "radical", radicand: collapse(els) };
    case "mroot":
      return { type: "radical", radicand: slot(els, 0), index: slot(els, 1) };
    case "mfenced":
      return {
        type: "fenced",
        open: attr(n, "open") ?? "(",
        close: attr(n, "close") ?? ")",
        ...(els.length > 1 ? { child: separated(els, attr(n, "separators")) } : { ...(attr(n, "separators") !== undefined ? { separators: attr(n, "separators")! } : {}), child: collapse(els) }),
      };
    case "mover":
      return { type: "limit", base: slot(els, 0), over: slot(els, 1), ...accentFlags(n, { over: true }) };
    case "munder":
      return { type: "limit", base: slot(els, 0), under: slot(els, 1), ...accentFlags(n, { under: true }) };
    case "munderover":
      return {
        type: "limit",
        base: slot(els, 0),
        under: slot(els, 1),
        over: slot(els, 2),
        ...accentFlags(n, { over: true, under: true }),
      };
    case "mtable":
      return matrixFrom(els);
    case "mphantom":
      return { type: "phantom", child: collapse(els) };
    default:
      // Unknown element: keep children editable rather than dropping anything.
      return els.length ? rowOf(els) : { type: "unknown" };
  }
}

/** What is in brackets, with the signs between: a comma if nothing is said, and the last one again if there are too few. */
function separated(els: TNode[], signs = ","): MathRow {
  const all = [...signs.replace(/\s+/g, "")];
  const between = (i: number): MathNode[] => (i > 0 && all.length > 0 ? [{ type: "op", text: all[Math.min(i, all.length) - 1]! }] : []);
  return { type: "row", children: els.flatMap((e, i) => [...between(i), nodeFrom(e)]) };
}

/** Read MathML's two independent accent hints: `accent` ties the OVER script to
 *  the base (hat/overbrace), `accentunder` ties the UNDER script (underbrace/
 *  underbar). Each is only meaningful for the script it governs, so a caller
 *  reads `accent` only when there's an over and `accentunder` only with an under
 *  — a stray opposite attribute on the wrong element is ignored. */
function accentFlags(n: TNode, slots: { over?: boolean; under?: boolean }): { accent?: true; accentUnder?: true } {
  return {
    ...(slots.over && attr(n, "accent") === "true" ? { accent: true } : {}),
    ...(slots.under && attr(n, "accentunder") === "true" ? { accentUnder: true } : {}),
  };
}

function matrixFrom(rowEls: TNode[]): MathMatrix {
  const rows: { cells: MathNode[]; number?: MathNode | undefined }[] = [];
  for (const tr of rowEls) {
    const tag = local(tr.tagName);
    if (tag !== "mtr" && tag !== "mlabeledtr") continue;
    const cells = childEls(tr).filter((td) => local(td.tagName) === "mtd").map((td) => collapse(childEls(td)));
    rows.push(tag === "mtr" ? { cells } : { number: cells[0], cells: cells.slice(1) }); // its number comes first
  }
  if (!rows.some((r) => r.number)) return { type: "matrix", rows: rows.map((r) => r.cells) };
  const columns = rows.reduce((most, r) => Math.max(most, r.cells.length), 0);
  if (rows.length * columns > MOST_CELLS) return { type: "matrix", rows: rows.map(({ cells, number }) => (number ? [...cells, number] : cells)) };
  return {
    type: "matrix",
    rows: rows.map(({ cells, number }) => [...cells, ...Array.from({ length: columns - cells.length }, emptyMathRow), number ?? emptyMathRow()]),
    colAlign: [...Array.from({ length: columns }, (_, i) => (columns === 1 ? "center" as const : i % 2 ? "left" as const : "right" as const)), "right"],
    equations: "numbered",
  };
}

function parseEm(w: string | undefined): number | undefined {
  if (!w) return undefined;
  const m = /^(-?(?:\d+(?:\.\d+)?|\.\d+))\s*em$/.exec(w.trim());
  if (!m) return undefined;
  const n = Number(m[1]);
  return Number.isFinite(n) ? n : undefined;
}
