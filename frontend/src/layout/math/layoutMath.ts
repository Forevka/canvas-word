// The math typesetter: a MathML AST node -> a positioned MathBox. Pure (depends
// only on the injected MathFont provider), so it runs in the editor, the PDF
// exporter, and unit tests alike. Everything stands where Word puts it (wordMath.ts),
// so that a formula takes as much room there as here.

import type { MathMatrix, MathNode } from "@cw/shared";
import { boxHeight, emptyBox, hbox, type MathBox, overlayCentered, ruleBox, shiftBox, spaceBox } from "./mathBox";
import { BAR, BRACES, isPrescript } from "../../mathml/marks";
import type { MathFont } from "./mathFont";
import { styledMathText } from "./mathAlpha";
import { bracketSize, drawnSign, INTEGRALS, integralSlant, operatorSize, ROOTS, WORD_MATH as W } from "./wordMath";

export interface MathStyle {
  sizePx: number;
  /** Cramped style (denominators, under-radicals) suppresses superscript raise. */
  cramped: boolean;
  /** Display style (block equations): big operators enlarge and take over/under
   *  limits. Inline (text) style keeps them small with scripts. Default false. */
  display?: boolean;
  /** 0: as large as the formula; 1 and 2: the small sizes of scripts and of fractions in the line. */
  level?: number;
  /** The size of the formula, which that of the small ones goes by. Default `sizePx`. */
  basePx?: number;
  /** On a line of its own: its fractions stay as large as what is around them, at any depth. */
  apart?: boolean;
}

export interface MathLayoutCtx {
  font: MathFont;
  style: MathStyle;
  /** How wide the page is there, for an equation with a number: that stands at the margin. */
  room?: number | undefined;
}

/** Lay out an equation root's children as a single horizontal box. */
export function layoutMathRow(children: MathNode[], ctx: MathLayoutCtx): MathBox {
  return rowBox(children, ctx);
}

/** Lay out one node. */
export function layoutMathNode(n: MathNode, ctx: MathLayoutCtx): MathBox {
  switch (n.type) {
    case "row":
      return rowBox(n.children, ctx);
    case "ident":
      // Remap to the Mathematical Alphanumeric block so STIX renders true
      // italic/bold/blackboard glyphs (upright face — the codepoint carries style).
      return atom(styledMathText(n.text, n.variant), ctx);
    case "number":
      return atom(n.text, ctx);
    case "op":
      return opAtom(n.text, ctx);
    case "text":
      return atom(n.text, ctx);
    case "space":
      return spaceBox((n.widthEm ?? 0) * ctx.style.sizePx);
    case "frac":
      return fracBox(n.num, n.den, ctx, n.thickness === "0", n.bevelled === true);
    case "script":
      // Scripts on a limit-style operator in display style sit UNDER/OVER
      // (∑_{i=1}^{n}); integrals keep sub/superscripts (LIMITS_OPS, not BIG_OPS —
      // matching naryBox), everywhere else they're true sub/superscripts.
      if (ctx.style.display && n.base.type === "op" && LIMITS_OPS.has(n.base.text)) {
        return layoutMathNode(
          { type: "limit", base: n.base, ...(n.sub ? { under: n.sub } : {}), ...(n.sup ? { over: n.sup } : {}) },
          ctx,
        );
      }
      return scriptBox(n.base, n.sub, n.sup, ctx);
    case "radical":
      return radicalBox(n.radicand, n.index, ctx);
    case "fenced":
      return fencedBox(n.open, n.close, n.child, ctx);
    case "limit":
      return limitBox(n, ctx);
    case "nary":
      return naryBox(n, ctx);
    case "matrix":
      return matrixBox(n, ctx);
    case "phantom": {
      const b = layoutMathNode(n.child, ctx);
      return { ...emptyBox(), width: b.width, ascent: b.ascent, descent: b.descent };
    }
    case "unknown":
      return atom("▯", ctx); // ▯ placeholder
  }
}

// ── Atoms ────────────────────────────────────────────────────────────────────

/** A constant of the font, given for size 1, at the size of what is laid out. */
const em = (ctx: MathLayoutCtx, share: number): number => share * ctx.style.sizePx;
/** The one of a pair for this style: in the line, or on a line of its own. */
const ofStyle = (ctx: MathLayoutCtx, pair: readonly [number, number]): number => em(ctx, pair[ctx.style.display ? 1 : 0]);
const THIN = 3 / 18;
const MEDIUM = 4 / 18;
const THICK = 5 / 18;
/** Brackets higher than this aren't those of a line of text. */
const HIGH = 1.15;

function atom(text: string, ctx: MathLayoutCtx): MathBox {
  if (text === "") return emptyBox();
  const { sizePx, level = 0 } = ctx.style;
  const m = ctx.font.measure(text, sizePx, level);
  // A slanted letter leans out of its room; only another one may stand under it.
  const lean = /[\u{1d434}-\u{1d467}\u{1d6e2}-\u{1d71b}ℎ]$/u.test(text) ? em(ctx, W.lean) : 0;
  return {
    width: m.width + lean,
    ascent: m.ascent,
    descent: m.descent,
    italicCorrection: lean,
    glyphs: [{ x: (m.width - m.drawn) / 2, y: 0, text, sizePx, italic: false, bold: false }],
    rules: [],
  };
}

/** A sign that grows, as high and as wide as Word has it, with its middle on the axis. */
function sign(chr: string, [height, width]: readonly [number, number], ctx: MathLayoutCtx): MathBox {
  const { sizePx, level = 0 } = ctx.style;
  const own = drawnSign(chr);
  const scale = height / own.height;
  const drawn = ctx.font.measure(chr, sizePx * scale, level).drawn;
  const top = em(ctx, W.axis + height / 2);
  // A small one keeps its shape.
  const stretch = scale > 1.05 && drawn > 0 ? em(ctx, width) / drawn : 1;
  return {
    width: em(ctx, width),
    ascent: top,
    descent: em(ctx, height) - top,
    italicCorrection: 0,
    glyphs: [{ x: stretch === 1 ? (em(ctx, width) - drawn) / 2 : 0, y: own.top * sizePx * scale - top, text: chr, sizePx: sizePx * scale, italic: false, bold: false, ...(stretch === 1 ? {} : { stretch }) }],
    rules: [],
  };
}

// ── Rows + spacing ───────────────────────────────────────────────────────────

type AtomClass = "ord" | "op" | "bin" | "rel" | "punct" | "open" | "close" | "inner";

const SIGNS: [string, AtomClass][] = [["=≠<>≤≥≈≡∈∉⊂⊆⊃⊇→←↔⇒⇐⇔∼≅∝", "rel"], ["+−-±∓×÷·∗*⋅∪∩∨∧⊕⊗∖", "bin"], [",;:", "punct"], ["([{⟨", "open"], [")]}⟩", "close"], ["…⋯", "op"]];
/** Stands between a function's name and what it is of ("sin", "x"), and isn't seen. */
const APPLY = "\u2061";
const applies = (n: MathNode | undefined): boolean => n?.type === "op" && n.text === APPLY;

/** What a node is to its neighbours, at its start or at its end: how far it stands from them goes by that. */
function classOf(n: MathNode, end = false): AtomClass {
  switch (n.type) {
    case "row":
      if (applies(n.children.at(end ? -2 : 1))) return end ? "inner" : "op";
      return n.children.length > 0 ? classOf(n.children.at(end ? -1 : 0)!, end) : "ord";
    case "limit":
    case "script":
      return classOf(n.base, end);
    case "op":
      return BIG_OPS.has(n.text) ? "op" : (SIGNS.find(([signs]) => signs.includes(n.text))?.[1] ?? "ord");
    case "nary":
      return end ? "inner" : "op";
    case "fenced":
      return end ? "close" : "open";
    case "frac":
      return "inner";
    default:
      return "ord";
  }
}

/** The space between two neighbours, as a share of the size. */
function spaceBetween(a: AtomClass, b: AtomClass): number {
  if (a === "rel" || b === "rel") return a === b || a === "open" ? 0 : THICK;
  if (a === "bin" || b === "bin") return MEDIUM;
  if (a === "open" || b === "close") return 0;
  if (b === "punct") return a === "op" ? THIN : 0;
  if (a === "punct" || b === "op") return THIN;
  if (a === "op") return b === "open" ? 0 : THIN;
  return a === "inner" || b === "inner" ? THIN : 0;
}

/** Is this in brackets? High ones stand off like a fraction, those of a line's height don't. */
function isFenced(n: MathNode): boolean {
  const node = only(n);
  return node.type === "fenced" || (node.type === "script" && isFenced(node.base));
}

/** `after`: what stands before the row, if something does. */
function rowBox(children: MathNode[], ctx: MathLayoutCtx, after?: AtomClass): MathBox {
  if (children.length === 0) return placeholderSlot(ctx);
  const boxes = children.map((ch, i) => (isPrescript(ch) && children[i + 1] ? scriptBox(ch.base, ch.sub, ch.sup, ctx, true) : layoutMathNode(ch, ctx)));
  const gaps: number[] = [];
  let last = after;
  children.forEach((child, i) => {
    const [box, before] = [boxes[i]!, boxes[i - 1]];
    let gap = 0;
    if (child.type === "space") {
      // Word leaves out one behind a comma, which has its own.
      if (last === "punct") boxes[i] = spaceBox(0);
    } else if (applies(child)) last = "op";
    else {
      const tall = box.ascent + box.descent > em(ctx, HIGH) && isFenced(child);
      let start = tall ? "inner" : classOf(child);
      // A sign without anything before it to join, as in "= -b", is a part of what follows.
      const single = start === "bin" && (last === undefined || ["bin", "rel", "op", "open", "punct"].includes(last));
      if (single) start = "ord";
      // Small ones stand close.
      if (last && !ctx.style.level) gap = em(ctx, spaceBetween(last, start));
      last = tall || applies(children[i - 1]) ? "inner" : single && classOf(child, true) === "bin" ? "ord" : classOf(child, true);
    }
    if (before?.italicCorrection && box.italicCorrection) gap -= before.italicCorrection;
    gaps.push(gap);
  });
  return { ...hbox(boxes, gaps), italicCorrection: boxes.at(-1)!.italicCorrection };
}

/** An empty editable slot renders as a faint dotted box at x-height. */
function placeholderSlot(ctx: MathLayoutCtx): MathBox {
  const s = ctx.style.sizePx;
  // Reserve an em-ish empty box; the painter draws the dotted slot outline from
  // the (zero-child) row in the model, so no ink is emitted here.
  return { width: 0.5 * s, ascent: 0.7 * s, descent: 0, italicCorrection: 0, glyphs: [], rules: [] };
}

// ── Scripts (sub / sup / subsup) ─────────────────────────────────────────────

function scriptCtx(ctx: MathLayoutCtx, cramped?: boolean): MathLayoutCtx {
  const { sizePx, basePx = sizePx, level = 0, display = false, apart = display } = ctx.style;
  const next = Math.min(2, level + 1);
  // In Word small text has a size in half points, rounded down.
  const size = Math.floor(basePx * W.scriptSizes[next]! * 1.5 + 0.001) / 1.5;
  // scripts are never display style
  return { font: ctx.font, style: { sizePx: size || sizePx, basePx, level: next, cramped: cramped ?? ctx.style.cramped, display: false, apart } };
}

// Big operators: ∑ ∏ … take over/under limits in display; ∫ ∮ keep sub/sup bounds.
const LIMITS_OPS = new Set("∑∏∐⋀⋁⋂⋃⨀⨁⨂⨄⨆⨅".split(""));
const BIG_OPS = new Set([...LIMITS_OPS, ...INTEGRALS]);

/** Operator atom — a big operator is larger in display style. */
function opAtom(text: string, ctx: MathLayoutCtx): MathBox {
  if (BIG_OPS.has(text)) return sign(text, operatorSize(text, ctx.style.display === true), ctx);
  // As on a keyboard; shown as the signs that are meant.
  return atom(text === "-" ? "−" : text === "*" ? "∗" : text === APPLY ? "" : text, ctx);
}

/** What a row holds, if it is one thing. */
const only = (n: MathNode): MathNode => (n.type === "row" && n.children.length === 1 ? only(n.children[0]!) : n);

/** `inFront`: of what follows, so there is no place to fill in. */
function scriptBox(base: MathNode, sub: MathNode | undefined, sup: MathNode | undefined, ctx: MathLayoutCtx, inFront = false): MathBox {
  const baseBox = inFront ? emptyBox() : layoutMathNode(base, ctx);
  const supBox = sup ? layoutMathNode(sup, scriptCtx(ctx)) : undefined;
  const subBox = sub ? layoutMathNode(sub, scriptCtx(ctx, true)) : undefined;
  const node = only(base);
  const sign = node.type === "ident" || node.type === "number" || node.type === "op" || node.type === "text" ? node.text : undefined;
  const integral = sign !== undefined && INTEGRALS.includes(sign);
  // By a letter they stand where they always do, by anything larger at its ends.
  const small = node.type === "fenced" && baseBox.ascent + baseBox.descent < em(ctx, 0.95);
  const large = (sign === undefined && !small) || integral || (ctx.style.display === true && sign !== undefined && BIG_OPS.has(sign));

  let raise = supBox ? Math.max(em(ctx, ctx.style.cramped ? W.supUpCramped : W.supUp), large ? baseBox.ascent - em(ctx, W.supDrop) : 0, supBox.descent + em(ctx, W.supBottom)) : 0;
  let drop = subBox ? Math.max(em(ctx, W.subDown), large ? baseBox.descent + em(ctx, W.subDrop) : 0, subBox.ascent - em(ctx, W.subTop)) : 0;
  if (supBox && subBox) {
    // What they lack between them is shared by both.
    const lacking = em(ctx, W.scriptGap) - (raise - supBox.descent + drop - subBox.ascent);
    if (lacking > 0) {
      drop += lacking / 2;
      raise = Math.max(raise + lacking / 2, supBox.descent + em(ctx, W.supBottomWithSub));
    }
  }

  const parts: MathBox[] = [baseBox];
  let end = baseBox.width;
  const place = (box: MathBox, x: number, dy: number): void => {
    parts.push(shiftBox(slideX(box, x), 0, dy));
    end = Math.max(end, x + box.width);
  };
  if (supBox) place(supBox, baseBox.width + baseBox.italicCorrection, -raise);
  if (subBox) place(subBox, baseBox.width - (integral ? em(ctx, integralSlant(ctx.style.display === true)) : 1.4 * baseBox.italicCorrection), drop);
  return { ...overlayCentered(parts, "left"), width: end + em(ctx, W.afterScript), italicCorrection: 0 };
}

/** Translate a box right by dx without changing its metrics' baseline. */
function slideX(b: MathBox, dx: number): MathBox {
  return {
    ...b,
    glyphs: b.glyphs.map((g) => ({ ...g, x: g.x + dx })),
    rules: b.rules.map((r) => ({ ...r, x: r.x + dx })),
  };
}

// ── Fractions ────────────────────────────────────────────────────────────────

function fracBox(
  numN: MathNode,
  denN: MathNode,
  ctx: MathLayoutCtx,
  noBar: boolean,
  bevelled: boolean,
): MathBox {
  if (bevelled) {
    const [a, b] = [layoutMathNode(numN, ctx), layoutMathNode(denN, ctx)];
    const slash = em(ctx, W.slash);
    const parts = [shiftBox(a, 0, -em(ctx, W.beforeSlashUp)), shiftBox(slideX(atom("/", ctx), a.width - slash / 5), 0, em(ctx, W.slashDown)), shiftBox(slideX(b, a.width + (slash * 4) / 5), 0, em(ctx, W.afterSlashDown))];
    return { ...overlayCentered(parts, "left"), width: a.width + (slash * 4) / 5 + b.width, italicCorrection: 0 };
  }
  // In the line the parts are small; on a line of its own they are as large as the formula.
  const { display = false, apart = display } = ctx.style;
  const inner = (cramped: boolean): MathLayoutCtx => (apart ? { font: ctx.font, style: { ...ctx.style, cramped, display: false, apart } } : scriptCtx(ctx, cramped));
  const num = layoutMathNode(numN, inner(ctx.style.cramped));
  const den = layoutMathNode(denN, inner(true));
  // So that its stroke is longer than that of one in it.
  const pad = [numN, denN].some((n) => only(n).type === "frac") ? em(ctx, W.fractionPad) : 0;
  const width = Math.max(num.width, den.width) + 2 * pad;
  const t = em(ctx, W.rule);
  const axis = em(ctx, W.axis);
  let up = ofStyle(ctx, noBar ? W.stackUp : W.numeratorUp);
  let down = ofStyle(ctx, noBar ? W.stackDown : W.denominatorDown);
  if (noBar) {
    const lacking = ofStyle(ctx, W.stackGap) - (up - num.descent + down - den.ascent);
    if (lacking > 0) (up += lacking / 2), (down += lacking / 2);
  } else {
    const gap = ofStyle(ctx, W.fractionGap);
    up = Math.max(up, axis + t / 2 + gap + num.descent);
    down = Math.max(down, den.ascent + gap + t / 2 - axis);
  }
  const parts = [shiftBox(center(num, width), 0, -up), shiftBox(center(den, width), 0, down)];
  if (!noBar) parts.push(ruleBox(width, t, axis - t / 2));
  return { ...overlayCentered(parts, "left"), width, italicCorrection: 0 };
}

function center(b: MathBox, W: number): MathBox {
  return slideX(b, (W - b.width) / 2);
}

// ── Radicals ─────────────────────────────────────────────────────────────────

function radicalBox(radicandN: MathNode, indexN: MathNode | undefined, ctx: MathLayoutCtx): MathBox {
  const { sizePx } = ctx.style;
  const rad = layoutMathNode(radicandN, { font: ctx.font, style: { ...ctx.style, cramped: true } });
  const t = em(ctx, W.rule);
  const gap = ofStyle(ctx, W.rootGap);
  const top = Math.max(rad.ascent, em(ctx, W.rootLeast));
  const needed = (top + rad.descent + gap + t) / sizePx;
  const [height, wide] = ROOTS.find(([h]) => h >= needed) ?? [needed, ROOTS.at(-1)![1]];
  // Of the room that the sign leaves, a little more is above than below.
  const above = Math.max(gap, (height * sizePx - top - rad.descent) / 2);
  const line = top + above; // the lower edge of the stroke
  const own = drawnSign("√");
  const scale = height / own.height;
  const drawn = ctx.font.measure("√", sizePx * scale, ctx.style.level ?? 0).drawn;
  const surd: MathBox = {
    width: wide * sizePx,
    ascent: line + 2 * t,
    descent: Math.max(0, height * sizePx - line - t),
    italicCorrection: 0,
    glyphs: [{ x: 0, y: own.top * sizePx * scale - line - t, text: "√", sizePx: sizePx * scale, italic: false, bold: false, ...(drawn > 0 ? { stretch: (wide * sizePx) / drawn } : {}) }],
    rules: [],
  };
  const body: MathBox = { ...overlayCentered([surd, slideX(rad, surd.width), slideX(ruleBox(rad.width, t, line), surd.width)], "left"), width: surd.width + rad.width, italicCorrection: 0 };
  if (!indexN) return body;
  // Degree (nth root): a small index nestled into the surd's crook.
  const degree = layoutMathNode(indexN, scriptCtx(scriptCtx(ctx)));
  const raise = W.rootIndexRaise * height * sizePx - surd.descent;
  const before = em(ctx, W.rootBeforeIndex);
  const x = Math.max(0, before + degree.width + em(ctx, W.rootAfterIndex));
  return { ...overlayCentered([shiftBox(slideX(degree, before), 0, -raise), slideX(body, x)], "left"), width: x + body.width, italicCorrection: 0 };
}

// ── Fences ───────────────────────────────────────────────────────────────────

function fencedBox(open: string, close: string, childN: MathNode, ctx: MathLayoutCtx): MathBox {
  const child = layoutMathNode(childN, ctx);
  // As high as twice the longer way from the axis.
  const axis = em(ctx, W.axis);
  const content = (2 * Math.max(child.ascent - axis, child.descent + axis)) / ctx.style.sizePx;
  const bracket = (chr: string): MathBox[] => (chr ? [sign(chr, bracketSize(chr, content), ctx)] : []);
  return hbox([...bracket(open), child, ...bracket(close)]);
}

// ── Under / over limits ──────────────────────────────────────────────────────

/** Accents that stand right over an "x", and an arrow. */
const ACCENTS = "ˆ˜˙¨ˇ˘´`˚→";
/** How else they are written: as on a keyboard, or as Word does, to combine with a letter. */
const ACCENT_OF: Record<string, string> = {
  "^": "ˆ", "\u0302": "ˆ", "~": "˜", "\u0303": "˜", "\u0307": "˙", "\u0308": "¨", "\u030c": "ˇ", "\u0306": "˘",
  "\u0301": "´", "\u0300": "`", "\u030a": "˚", "\u20d7": "→",
};
/** The middle of what our font draws of one, above and below the baseline. */
const DRAWN_BRACE = { over: 0.707, under: 0.181 };

/** What stands right on its base or right under it: a bar as wide as it is, a brace, or an accent. */
function closeTo(base: MathBox, mark: MathNode | undefined, over: boolean, accent: boolean, ctx: MathLayoutCtx): MathBox | null {
  if (mark?.type !== "op") return null;
  const { sizePx } = ctx.style;
  const t = em(ctx, W.rule);
  const gap = em(ctx, W.barGap);
  if (BAR.test(mark.text)) {
    const bar = ruleBox(base.width, t, over ? base.ascent + gap : -(base.descent + gap + t));
    return over ? { ...bar, ascent: bar.ascent + t } : { ...bar, descent: bar.descent + t };
  }
  if (BRACES.includes(mark.text)) {
    const { drawn } = ctx.font.measure(mark.text, sizePx, 0);
    // In the middle of the room that Word gives it.
    const from = over ? base.ascent : Math.max(base.descent, em(ctx, W.braceLeast));
    const y = over ? -(from + em(ctx, W.braceOver - DRAWN_BRACE.over)) : from + em(ctx, W.braceUnder - DRAWN_BRACE.under);
    return {
      width: base.width, ascent: over ? from + em(ctx, W.braceOverRoom) : 0, descent: over ? 0 : from + em(ctx, W.braceUnderRoom), italicCorrection: 0,
      glyphs: [{ x: 0, y, text: mark.text, sizePx, italic: false, bold: false, stretch: drawn > 0 ? base.width / drawn : 1 }], rules: [],
    };
  }
  const glyph = ACCENT_OF[mark.text] ?? mark.text;
  if (!over || !accent || !ACCENTS.includes(glyph)) return null;
  const lift = Math.max(0, base.ascent - em(ctx, W.accentBase));
  // The arrow is made for a line of text: it is small here, and starts at the baseline.
  if (glyph === "→") {
    const small = scriptCtx(ctx);
    return shiftBox({ ...atom(glyph, small), ascent: em(ctx, 0.27), descent: 0 }, 0, -(base.ascent + t));
  }
  return shiftBox({ ...atom(glyph, ctx), ascent: 0.674 * sizePx, descent: 0 }, 0, -lift);
}

function limitBox(n: Extract<MathNode, { type: "limit" }>, ctx: MathLayoutCtx): MathBox {
  const base = layoutMathNode(n.base, ctx);
  const above = closeTo(base, n.over, true, n.accent === true, ctx);
  const below = closeTo(base, n.under, false, false, ctx);
  const width = Math.max(base.width, above?.width ?? 0);
  const near = above || below ? { ...overlayCentered([base, above, below].flatMap((b) => (b ? [center(b, width)] : [])), "left"), width } : base;
  return stackBox(near, below ? undefined : n.under, above ? undefined : n.over, ctx);
}

function stackBox(base: MathBox, underN: MathNode | undefined, overN: MathNode | undefined, ctx: MathLayoutCtx): MathBox {
  const over = overN && layoutMathNode(overN, scriptCtx(ctx));
  const under = underN && layoutMathNode(underN, scriptCtx(ctx, true));
  const width = Math.max(base.width, over?.width ?? 0, under?.width ?? 0);
  const parts: MathBox[] = [center(base, width)];
  const gap = em(ctx, W.limitGap);
  if (over) parts.push(shiftBox(center(over, width), 0, -(base.ascent + Math.max(em(ctx, W.overRise), gap + over.descent))));
  if (under) parts.push(shiftBox(center(under, width), 0, base.descent + Math.max(em(ctx, W.underDrop), gap + under.ascent)));
  return { ...overlayCentered(parts, "left"), width, italicCorrection: 0 };
}

// ── N-ary operators ──────────────────────────────────────────────────────────

function naryBox(n: Extract<MathNode, { type: "nary" }>, ctx: MathLayoutCtx): MathBox {
  // The operator (enlarged for big-ops in display by opAtom) takes over/under
  // limits in display style for ∑ ∏ …, else sub/superscripts (∫). The op node
  // routes through opAtom, so the bounds position around the enlarged glyph.
  const opNode: MathNode = { type: "op", text: n.hideOp ? "" : n.op };
  const limits = ctx.style.display === true && (n.around ?? LIMITS_OPS.has(n.op));
  const op = limits ? stackBox(layoutMathNode(opNode, ctx), n.sub, n.sup, ctx) : scriptBox(opNode, n.sub, n.sup, ctx);
  const body = layoutMathNode(n.body, ctx);
  const close = n.hideOp || (classOf(n.body) === "open" && body.ascent + body.descent < em(ctx, HIGH));
  return hbox([op, body], [0, em(ctx, (close ? 0 : THIN) - (limits ? 0 : W.afterScript))]);
}

// ── Matrices ─────────────────────────────────────────────────────────────────

function matrixBox({ rows, colAlign, equations }: MathMatrix, ctx: MathLayoutCtx): MathBox {
  const { room, ...inner } = ctx;
  if (rows.length === 0) return emptyBox();
  // The sign at which equations meet stands off what is before it.
  const cells = rows.map((r) => r.map((cell, j) => {
    const right = equations && colAlign?.[j - 1] === "right" && colAlign[j] === "left";
    return right && cell.type === "row" && cell.children.length > 0 ? rowBox(cell.children, inner, "ord") : layoutMathNode(cell, inner);
  }));
  const nCols = cells.reduce((most, r) => Math.max(most, r.length), 0);
  if (nCols === 0) return emptyBox(); // all-empty rows → no negative width
  // Only over the cells that there are: a file can have one row of thousands, and thousands of rows.
  const colW = new Array<number>(nCols).fill(0);
  for (const r of cells) r.forEach((b, j) => (colW[j] = Math.max(colW[j]!, b.width)));
  // Two columns of an equation meet at its sign; the next two, and its number, stand off.
  const apart = 2 * ctx.style.sizePx;
  const gaps = colW.slice(1).map((_, j) => (!equations ? ctx.style.sizePx : colAlign?.[j] === "right" && colAlign[j + 1] === "left" ? 0 : apart));
  let start = 0;
  if (room !== undefined && equations === "numbered" && nCols > 1) {
    const number = colW.at(-1)!;
    const own = colW.reduce((s, w, j) => s + w + (gaps[j] ?? 0), 0) - number - gaps.at(-1)!;
    start = Math.max(0, Math.min((room - own) / 2, room - number - own - apart));
    gaps[gaps.length - 1] = Math.max(apart, room - number - own - start);
  }
  // From one row to the next as from line to line, or further if they are high.
  const baselines: number[] = [];
  const [above, below] = (["ascent", "descent"] as const).map((k) => cells.map((r) => r.reduce((most, b) => Math.max(most, b[k]), 0))) as [number[], number[]];
  for (let i = 0; i < cells.length; i++) baselines.push(i === 0 ? 0 : baselines[i - 1]! + Math.max(em(ctx, W.rowPitch), below[i - 1]! + above[i]! + em(ctx, W.rowGap)));
  // What is drawn has its middle on the axis.
  const middle = (baselines.at(-1)! + below.at(-1)! - above[0]!) / 2 + em(ctx, W.axis);
  const parts: MathBox[] = [];
  for (let i = 0; i < cells.length; i++) {
    let x = start;
    for (let j = 0; j < cells[i]!.length; j++) {
      const b = cells[i]![j]!;
      const align = equations === "numbered" && j === nCols - 1 ? "left" : colAlign?.[j];
      parts.push(shiftBox(slideX(align === "left" ? b : align === "right" ? slideX(b, colW[j]! - b.width) : center(b, colW[j]!), x), 0, baselines[i]! - middle));
      x += colW[j]! + (gaps[j] ?? 0);
    }
  }
  const width = colW.reduce((s, w, j) => s + w + (gaps[j] ?? 0), start);
  const merged = overlayCentered(parts, "left");
  return { ...merged, width };
}

export { boxHeight };
