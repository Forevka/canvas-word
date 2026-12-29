// AST -> OMML (Office Math Markup Language, the `m:` namespace) string. This is
// what `.docx` stores; emitted at the docx-export sites. Pure string building on
// the OOXML `el`/`escapeText` emitters. The inverse of fromOmml.ts.
//
// The `m:` namespace must be declared on the document root (see WML_NS in
// export/docx/xmlWrite.ts) for the produced markup to be valid.

import { emptyMathRow, isEmptyMathRow, type MathEquation, type MathNode, type MathScript, type MathVariant } from "@cw/shared";
import { el, escapeText } from "../export/docx/xmlWrite";
import { BAR, isLetter, isMark, isPrescript, sole, wordAccent } from "./marks";

/** Serialize an equation to OMML. Inline math -> `m:oMath`; display math ->
 *  `m:oMathPara` wrapping it (Word's block-equation container). `look`: the `w:rPr` of its
 *  letters. Word needs it on each of them, and for the bars, signs and distances on what holds them. */
export function mathmlToOmml(eq: MathEquation, look = ""): string {
  const oMath = el("m:oMath", undefined, nodesXml(eq.root.children, look));
  return eq.display ? el("m:oMathPara", undefined, oMath) : oMath;
}

type Sty = "i" | "b" | "bi" | "p";
type Scr = "double-struck" | "script" | "fraktur" | "sans-serif" | "monospace";

/** OMML run properties for a MathML variant: `m:sty` (bold/italic) plus an
 *  optional `m:scr` (the alphanumeric SCRIPT family — blackboard / script /
 *  fraktur / sans-serif / monospace). OMML's math-run default is italic;
 *  numbers/operators/text are plain ("p"). The inverse lives in fromOmml. */
function runPropsFor(variant: MathVariant | undefined): { sty: Sty; scr?: Scr } {
  switch (variant) {
    case undefined:
    case "italic":
      return { sty: "i" };
    case "bold":
      return { sty: "b" };
    case "bold-italic":
      return { sty: "bi" };
    case "normal":
      return { sty: "p" };
    case "double-struck":
      return { sty: "p", scr: "double-struck" };
    case "script":
      return { sty: "p", scr: "script" };
    case "bold-script":
      return { sty: "b", scr: "script" };
    case "fraktur":
      return { sty: "p", scr: "fraktur" };
    case "bold-fraktur":
      return { sty: "b", scr: "fraktur" };
    case "sans-serif":
      return { sty: "p", scr: "sans-serif" };
    case "bold-sans-serif":
      return { sty: "b", scr: "sans-serif" };
    case "sans-serif-italic":
      return { sty: "i", scr: "sans-serif" };
    case "sans-serif-bold-italic":
      return { sty: "bi", scr: "sans-serif" };
    case "monospace":
      return { sty: "p", scr: "monospace" };
  }
}

const needsPreserve = (s: string): boolean => /^\s|\s$|\s\s/.test(s) || s.includes("\t");

/** A math run: `m:r` with an optional `m:rPr` (`m:scr` then `m:sty`, schema
 *  order) and the `m:t` text. The math-run default is italic, so `m:sty="i"` is
 *  normally omitted; `forceSty` keeps it when italic is non-default (e.g. an
 *  upright-by-default number explicitly styled italic). */
function runXml(look: string, content: string, sty: Sty, scr?: Scr, forceSty = false): string {
  const scrEl = scr ? el("m:scr", { "m:val": scr }) : "";
  const styEl = sty === "i" && !forceSty ? "" : el("m:sty", { "m:val": sty });
  const inner = scrEl + styEl;
  const rPr = inner ? el("m:rPr", undefined, inner) : "";
  const t = el("m:t", needsPreserve(content) ? { "xml:space": "preserve" } : undefined, escapeText(content));
  return el("m:r", undefined, rPr + look + t);
}

/** Approximate an `mspace` width (ems) as a run of literal spaces — OMML has no
 *  `mspace`. 0.22em per space; negative/zero widths emit nothing. */
function spaceRunXml(look: string, widthEm: number | undefined): string {
  const em = widthEm ?? 0.25;
  if (em <= 0) return "";
  const n = Math.max(1, Math.round(em / 0.22));
  return runXml(look, " ".repeat(n), "p");
}

/** `m:e`/`m:num`/… operand wrapper holding a node's serialized content. */
const wrapIn = (look: string) => (tag: string, n: MathNode): string => el(tag, undefined, nodeXml(n, look));

/** The properties of a structure (`m:fPr`, …), with the look of its own signs at the end. */
const propsXml = (tag: string, look: string, inner = ""): string =>
  inner || look ? el(tag, undefined, inner + (look && el("m:ctrlPr", undefined, look))) : "";

/** First textual char of a node (for accent chars). */
function firstChar(n: MathNode): string {
  switch (n.type) {
    case "op":
    case "ident":
    case "text":
    case "number":
      return n.text;
    case "row":
      return n.children[0] ? firstChar(n.children[0]) : "";
    default:
      return "";
  }
}

/** A file has one character for a bracket or an accent. */
const oneSign = (s: string): string => (s === "||" ? "‖" : [...s][0] ?? "");

/** `e` with its scripts behind it. */
function scriptXml(e: string, { sub, sup }: MathScript, look: string): string {
  const wrap = wrapIn(look);
  if (sub && sup) return el("m:sSubSup", undefined, propsXml("m:sSubSupPr", look) + e + wrap("m:sub", sub) + wrap("m:sup", sup));
  if (sup) return el("m:sSup", undefined, propsXml("m:sSupPr", look) + e + wrap("m:sup", sup));
  return el("m:sSub", undefined, propsXml("m:sSubPr", look) + e + wrap("m:sub", sub ?? emptyMathRow()));
}

/** Nodes beside each other. The sign U+2061 makes a function of the two around it: Word spaces those. */
function nodesXml(nodes: MathNode[], look: string): string {
  const wrap = wrapIn(look);
  const out: string[] = [];
  for (let i = 0; i < nodes.length; i++) {
    const [n, sign, of] = [nodes[i]!, nodes[i + 1], nodes[i + 2]];
    if (sign?.type === "op" && sign.text === "\u2061" && of) {
      out.push(el("m:func", undefined, propsXml("m:funcPr", look) + wrap("m:fName", n) + wrap("m:e", of)));
      i += 2;
    } else if (isPrescript(n) && sign) {
      const before = out.at(-1);
      if (sign.type === "op" && before !== undefined) out.push(scriptXml(el("m:e", undefined, out.pop()), n, look)); // nothing for them to stand in front of
      else {
        const count = of?.type === "op" && of.text === "\u2061" && nodes[i + 3] ? 3 : 1; // a function with what it is of
        const e = el("m:e", undefined, nodesXml(nodes.slice(i + 1, i + 1 + count), look));
        out.push(el("m:sPre", undefined, propsXml("m:sPrePr", look) + wrap("m:sub", n.sub ?? emptyMathRow()) + wrap("m:sup", n.sup ?? emptyMathRow()) + e));
        i += count;
      }
    } else if (!(n.type === "op" && n.text === "\u2061")) out.push(nodeXml(n, look));
  }
  return out.join("");
}


/** `e` with something over or under it. In a limit, a bar or a brace would be small and in the middle. */
function limitXml(e: string, what: MathNode, over: boolean, look: string): string {
  const mark = sole(what);
  const pos = el("m:pos", { "m:val": over ? "top" : "bot" });
  if (isMark(mark)) {
    if (BAR.test(mark.text)) return el("m:bar", undefined, propsXml("m:barPr", look, pos) + e);
    return el("m:groupChr", undefined, propsXml("m:groupChrPr", look, el("m:chr", { "m:val": mark.text }) + pos + el("m:vertJc", { "m:val": over ? "bot" : "top" })) + e);
  }
  const tag = over ? "m:limUpp" : "m:limLow";
  return el(tag, undefined, propsXml(`${tag}Pr`, look) + e + wrapIn(look)("m:lim", what));
}

function nodeXml(n: MathNode, look: string): string {
  const wrap = wrapIn(look);
  switch (n.type) {
    case "row":
      return nodesXml(n.children, look);
    case "ident": {
      // A name ("sin", "H2O") stands upright, unless it says otherwise. What has signs in it is a whole
      // run of Word ("2x+y="), as documents stored by 0.13 have them.
      const { sty, scr } = runPropsFor(n.variant ?? (/^\p{L}\p{M}*[\p{L}\p{N}\s][\p{L}\p{M}\p{N}\s]*$/u.test(n.text) ? "normal" : undefined));
      return runXml(look, n.text, sty, scr);
    }
    case "number": {
      // Numbers are upright/plain by default; a `variant` selects an alphanumeric
      // style (blackboard-bold, monospace, …) — same run props as identifiers.
      // `forceSty` emits an explicit `m:sty="i"` so an italic digit isn't dropped
      // back to a plain one (italic is the run default, not the number default).
      if (!n.variant) return runXml(look, n.text, "p");
      const { sty, scr } = runPropsFor(n.variant);
      return runXml(look, n.text, sty, scr, true);
    }
    case "op":
      return runXml(look, n.text, n.variant ? runPropsFor(n.variant).sty : "p");
    case "text":
      return el("m:r", undefined, el("m:rPr", undefined, el("m:nor")) + look + el("m:t", { "xml:space": "preserve" }, escapeText(n.text)));
    case "space":
      return spaceRunXml(look, n.widthEm);
    case "frac": {
      const type = n.thickness === "0" ? "noBar" : n.bevelled ? "skw" : undefined;
      const fPr = propsXml("m:fPr", look, type ? el("m:type", { "m:val": type }) : "");
      return el("m:f", undefined, fPr + wrap("m:num", n.num) + wrap("m:den", n.den));
    }
    case "script":
      return scriptXml(wrap("m:e", n.base), n, look);
    case "radical": {
      const radPr = propsXml("m:radPr", look, n.index ? "" : el("m:degHide", { "m:val": "1" }));
      const deg = n.index ? wrap("m:deg", n.index) : el("m:deg");
      return el("m:rad", undefined, radPr + deg + wrap("m:e", n.radicand));
    }
    case "fenced": {
      const dPr = propsXml(
        "m:dPr",
        look,
        el("m:begChr", { "m:val": oneSign(n.open) }) +
          (n.separators !== undefined ? el("m:sepChr", { "m:val": oneSign(n.separators) }) : "") +
          el("m:endChr", { "m:val": oneSign(n.close) }),
      );
      return el("m:d", undefined, dPr + wrap("m:e", n.child));
    }
    case "limit": {
      // Over more than one letter a bar is a line and no accent, or it would be short and in the middle.
      if (n.over && n.accent && !n.under && (isLetter(sole(n.base)) || !BAR.test(firstChar(n.over)))) {
        const accPr = propsXml("m:accPr", look, el("m:chr", { "m:val": wordAccent(oneSign(firstChar(n.over))) || "\u0302" }));
        return el("m:acc", undefined, accPr + wrap("m:e", n.base));
      }
      // What is as wide as the base goes on it first, and the limit of both around that.
      const sides: [MathNode | undefined, boolean][] = [[n.under, false], [n.over, true]];
      if (isMark(sole(n.over)) && !isMark(sole(n.under))) sides.reverse();
      let out: string | undefined;
      for (const [what, over] of sides) if (what) out = limitXml(out === undefined ? wrap("m:e", n.base) : el("m:e", undefined, out), what, over, look);
      return out ?? wrap("m:e", n.base);
    }
    case "nary": {
      const naryPr = propsXml(
        "m:naryPr",
        look,
        el("m:chr", { "m:val": n.op }) +
          (n.around === undefined ? "" : el("m:limLoc", { "m:val": n.around ? "undOvr" : "subSup" })) +
          (n.sub ? "" : el("m:subHide", { "m:val": "1" })) +
          (n.sup ? "" : el("m:supHide", { "m:val": "1" })),
      );
      const sub = n.sub ? wrap("m:sub", n.sub) : el("m:sub");
      const sup = n.sup ? wrap("m:sup", n.sup) : el("m:sup");
      return el("m:nary", undefined, naryPr + sub + sup + wrap("m:e", n.body));
    }
    case "matrix":
      if (n.equations) {
        const numbered = n.equations === "numbered";
        const mark = (c: string): string => runXml(look, c, "p");
        return el("m:eqArr", undefined, propsXml("m:eqArrPr", look, numbered ? el("m:maxDist", { "m:val": "1" }) : "") + n.rows.map((row) => {
          const cells = numbered ? row.slice(0, -1) : [...row];
          while (cells.length > 1 && isEmptyMathRow(cells.at(-1)!)) cells.pop();
          const number = numbered && row.length > 0 ? nodeXml(row.at(-1)!, look) : "";
          return el("m:e", undefined, cells.map((c) => nodeXml(c, look)).join(mark("&")) + (number ? mark("#") + number : ""));
        }).join(""));
      }
      return el(
        "m:m",
        undefined,
        propsXml("m:mPr", look) + n.rows
          .map((row) => el("m:mr", undefined, row.map((c) => wrap("m:e", c)).join("")))
          .join(""),
      );
    case "phantom": {
      // Preserve the invisible-spacing wrapper: `m:phant` keeps the child's
      // dimensions while painting nothing (`m:show` off). Without this the
      // phantom flattens to its visible child on a docx round-trip.
      const phantPr = propsXml("m:phantPr", look, el("m:show", { "m:val": "0" }));
      return el("m:phant", undefined, phantPr + wrap("m:e", n.child));
    }
    case "unknown":
      // Not its `omml`: whoever can edit the document can have put anything there, also a field that acts.
      return runXml(look, "?", "p");
  }
}
