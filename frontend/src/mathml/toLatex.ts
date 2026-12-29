// MathML AST -> LaTeX. The (approximate) inverse of latex.ts, so the equation
// editor can convert between its LaTeX and MathML views in BOTH directions
// without losing the equation. Reuses the parser's symbol tables (inverted) as
// the single source of truth; anything unmapped falls back to its literal char,
// which the LaTeX parser reads straight back.

import { isEmptyMathRow, type MathNode, type MathRow, type MathVariant } from "@cw/shared";
import { ACCENTS, BIG, FUNCS, GREEK, OPS } from "./latex";
import { BAR, drawnAccent, isLetter, sole } from "./marks";

/** Invert a name→glyph table to glyph→`\name`, keeping the FIRST name as canonical
 *  (table order puts the preferred spelling first, e.g. `leq` before `le`). */
function invert(table: Record<string, string>): Record<string, string> {
  const out: Record<string, string> = Object.create(null); // any text is looked up in it
  for (const [name, glyph] of Object.entries(table)) if (!(glyph in out)) out[glyph] = "\\" + name;
  return out;
}

const GREEK_R = invert(GREEK);
const OPS_R = invert(OPS);
const BIG_R = invert(BIG);
const ACCENT_R = invert(Object.fromEntries(Object.entries(ACCENTS).map(([name, sign]) => [name, drawnAccent(sign) ?? sign])));
/** What goes over or under a whole part of a formula, and has a command of its own. */
const WIDE: Record<string, [over: string, under: string]> = { "‾": ["\\overline", "\\underline"], "⏞": ["\\overbrace", ""], "⏟": ["", "\\underbrace"] };

const VARIANT_CMD: Partial<Record<MathVariant, string>> = {
  "double-struck": "mathbb",
  bold: "mathbf",
  "bold-italic": "boldsymbol",
  normal: "mathrm",
  "sans-serif": "mathsf",
  monospace: "mathtt",
  script: "mathcal",
  fraktur: "mathfrak",
  // Compound variants fromOmml can emit (m:scr + m:sty). LaTeX has no single
  // command for the bold/italic-qualified families, so we map to the family
  // command — the alphanumeric style survives; the bold/italic qualifier is the
  // documented lossy edge (better than dropping back to a plain identifier).
  "bold-fraktur": "mathfrak",
  "bold-script": "mathcal",
  "bold-sans-serif": "mathsf",
  "sans-serif-italic": "mathsf",
  "sans-serif-bold-italic": "mathsf",
};

const ENV_FOR_FENCE: Record<string, string> = {
  "(": "pmatrix", "[": "bmatrix", "{": "Bmatrix", "|": "vmatrix", "‖": "Vmatrix",
};

/** Parts beside each other. LaTeX makes nothing of a space, but a reader sees two numbers in "1 0". */
const beside = (parts: string[]): string =>
  parts.reduce((tex, part) => {
    const goesOn = /[0-9]$/.test(tex) ? /^[0-9]|^[.,]$/.test(part) : /[0-9][.,]$/.test(tex) && /^[0-9]/.test(part);
    return tex === "" || goesOn ? tex + part : `${tex} ${part}`;
  }, "");

/** Serialize a node; `tight` true means the result is a single atom (no braces
 *  needed when used as a script/argument). */
function node(n: MathNode): { tex: string; tight: boolean } {
  switch (n.type) {
    case "row": {
      const parts = n.children.map(node).filter((p) => p.tex !== "");
      return { tex: beside(parts.map((p) => p.tex)), tight: parts.length <= 1 };
    }
    case "ident": {
      if (n.variant === "normal" && FUNCS.has(n.text)) return { tex: `\\${n.text}`, tight: true };
      const base = GREEK_R[n.text] ?? n.text;
      if (n.variant && n.variant !== "italic" && VARIANT_CMD[n.variant]) {
        return { tex: `\\${VARIANT_CMD[n.variant]}{${base}}`, tight: true };
      }
      return { tex: base, tight: [...base].length === 1 };
    }
    case "number": {
      // Numbers are upright by default, so EVERY variant is meaningful — `italic`
      // included (`\mathit{1}`), unlike identifiers where italic is the default.
      const cmd = n.variant === "italic" ? "mathit" : n.variant ? VARIANT_CMD[n.variant] : undefined;
      if (cmd) return { tex: `\\${cmd}{${n.text}}`, tight: true };
      return { tex: n.text, tight: [...n.text].length === 1 };
    }
    case "op":
      if (n.text === "\u2061") return { tex: "", tight: true }; // \sin says it
      return { tex: OPS_R[n.text] ?? BIG_R[n.text] ?? n.text, tight: [...n.text].length === 1 };
    case "text":
      // Special LaTeX chars in ordinary text must be escaped or the output is
      // invalid LaTeX. The LaTeX parser's raw-text capture unescapes the inverse,
      // so `\text{…}` still round-trips internally (see latex.ts).
      return { tex: `\\text{${escapeTextLatex(n.text)}}`, tight: true };
    case "space":
      return { tex: spaceCmd(n.widthEm ?? 0), tight: true };
    case "frac":
      return {
        tex: (n.thickness === "0" ? "\\binom" : "\\frac") + `{${inner(n.num)}}{${inner(n.den)}}`,
        tight: true,
      };
    case "script": {
      const base = isEmptyMathRow(n.base) ? "{}" : arg(n.base); // or they would go to what is before them
      const sub = n.sub !== undefined ? `_{${inner(n.sub)}}` : "";
      const sup = n.sup !== undefined ? `^{${inner(n.sup)}}` : "";
      return { tex: `${base}${sub}${sup}`, tight: false };
    }
    case "radical":
      return {
        tex: n.index ? `\\sqrt[${inner(n.index)}]{${inner(n.radicand)}}` : `\\sqrt{${inner(n.radicand)}}`,
        tight: true,
      };
    case "fenced":
      return { tex: fenced(n), tight: true };
    case "limit": {
      // Accent (hat/bar/vec…) → the accent command.
      if (n.accent && n.over && (n.over.type === "op" || n.over.type === "ident")) {
        const bar = BAR.test(n.over.text);
        const cmd = bar && !isLetter(sole(n.base)) ? "\\overline" : ACCENT_R[bar ? "‾" : (drawnAccent(n.over.text) ?? n.over.text)];
        if (cmd) return { tex: `${cmd}{${inner(n.base)}}`, tight: true };
      }
      // Big operator with limits → the natural ∑_{}^{} form (round-trips, and
      // the layout puts the scripts under/over in display style).
      if (n.base.type === "op" && n.base.text in BIG_R) {
        const sub = n.under !== undefined ? `_{${inner(n.under)}}` : "";
        const sup = n.over !== undefined ? `^{${inner(n.over)}}` : "";
        return { tex: `${BIG_R[n.base.text]}${sub}${sup}`, tight: false };
      }
      let t = inner(n.base);
      const put = (what: MathNode | undefined, side: 0 | 1): void => {
        if (!what) return;
        const wide = what.type === "op" && WIDE[BAR.test(what.text) ? "‾" : what.text]?.[side];
        t = wide ? `${wide}{${t}}` : `\\${side ? "underset" : "overset"}{${inner(what)}}{${t}}`;
      };
      put(n.under, 1);
      put(n.over, 0);
      return { tex: t, tight: true };
    }
    case "nary": {
      const op = BIG_R[n.op] ?? OPS_R[n.op] ?? n.op;
      const sub = n.sub !== undefined ? `_{${inner(n.sub)}}` : "";
      const sup = n.sup !== undefined ? `^{${inner(n.sup)}}` : "";
      return { tex: `${op}${sub}${sup} ${inner(n.body)}`, tight: false };
    }
    case "matrix":
      return { tex: matrix(n.rows, "matrix"), tight: true };
    case "phantom":
      return { tex: `\\phantom{${inner(n.child)}}`, tight: true };
    case "unknown":
      // Don't silently erase — emit a visible placeholder so the equation isn't
      // quietly truncated when re-serialized to LaTeX.
      return { tex: "\\square", tight: true };
  }
}

/** Escape the LaTeX special characters inside a `\text{…}` body. Backslash,
 *  tilde and caret have no single-char escape in text mode, so they use the
 *  standard `\textbackslash`/`\textasciitilde`/`\textasciicircum{}` control words.
 *  Each mapping is invertible by latex.ts's raw-text unescape (round-trip safe). */
const TEXT_ESCAPES: Record<string, string> = {
  "\\": "\\textbackslash{}",
  "~": "\\textasciitilde{}",
  "^": "\\textasciicircum{}",
  "{": "\\{",
  "}": "\\}",
  $: "\\$",
  "&": "\\&",
  "#": "\\#",
  _: "\\_",
  "%": "\\%",
};

function escapeTextLatex(s: string): string {
  let out = "";
  for (const ch of s) out += TEXT_ESCAPES[ch] ?? ch;
  return out;
}

/** Bare (unbraced) serialization of a node's contents. */
function inner(n: MathNode): string {
  return node(n).tex;
}

/** A node usable as a script base / argument — braced when it isn't a single atom. */
function arg(n: MathNode): string {
  const { tex, tight } = node(n);
  return tight ? tex : `{${tex}}`;
}

function spaceCmd(em: number): string {
  if (em >= 2) return "\\qquad";
  if (em >= 1) return "\\quad";
  if (em >= 0.27) return "\\;";
  if (em >= 0.2) return "\\:";
  if (em > 0) return "\\,";
  if (em < 0) return "\\!";
  return "";
}

function fenced(n: Extract<MathNode, { type: "fenced" }>): string {
  // A delimited matrix becomes \begin{pmatrix} … (nicer than \left( … \right)).
  if (n.child.type === "matrix") {
    // `{` with no closing delimiter is the cases form; `{`+`}` is Bmatrix. Key on
    // BOTH delimiters so cases doesn't serialize back as \begin{Bmatrix}.
    const env = n.open === "{" && !n.close ? "cases" : ENV_FOR_FENCE[n.open];
    if (env) return matrix(n.child.rows, env);
  }
  const open = n.open || ".";
  const close = n.close || ".";
  return `\\left${delim(open)} ${inner(n.child)} \\right${delim(close)}`;
}

function delim(ch: string): string {
  if (ch === "{" || ch === "}") return "\\" + ch;
  if (ch === "‖") return "\\|";
  if (ch === "⟨") return "\\langle";
  if (ch === "⟩") return "\\rangle";
  if (ch === "⌊") return "\\lfloor";
  if (ch === "⌋") return "\\rfloor";
  if (ch === "⌈") return "\\lceil";
  if (ch === "⌉") return "\\rceil";
  return ch;
}

function matrix(rows: MathNode[][], env: string): string {
  const body = rows.map((r) => r.map(inner).join(" & ")).join(" \\\\ ");
  return `\\begin{${env}} ${body} \\end{${env}}`;
}

/** Serialize an equation root to a LaTeX string. NB: no global whitespace
 *  collapse — that would rewrite the spaces inside `\text{…}` (which the LaTeX
 *  parser now preserves), so `\text{a  b}` must round-trip verbatim. */
export function mathToLatex(root: MathRow): string {
  return beside(root.children.map(inner)).trim();
}
