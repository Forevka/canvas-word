// Partial rPr/pPr emitters for style-gallery patches (NamedStyle.char/.para) and
// list-marker run props. Only DEFINED fields are written — the importer reads
// each w:* element into a patch field, so absent elements stay absent.

import { carriedXml } from "./carry";
import { AUTO_PARA_SPACING_PX, fontNames, paraBorderSpacePx, type CellBorders, type CharStyle, type ObjectSpacing, type ParaStyle, type TableCond, type TableCondProps, type TableStyle, type TabStop } from "@cw/shared";
import { multiplierToLine, pxToHalfPoints, pxToTwips } from "../units";
import { borderEdgeXml, HIGHLIGHT_NAME, hexColor as hex, JC, TAB_LEADER, TAB_VAL } from "./mappings";
import { orderChildren, PPR_ORDER, RPR_ORDER, STYLE_ORDER, TBLPR_ORDER } from "./schemaOrder";
import { el } from "./xmlWrite";

/** w:u attributes for a run: the line style (w:val) + optional color. underline
 *  off ⇒ w:val="none". Mirrors the importer (props.ts) and painter (paintStyle). */
function underlineAttrs(c: Pick<CharStyle, "underline" | "underlineStyle" | "underlineColor">): Record<string, string> {
  if (!c.underline) return { "w:val": "none" };
  const attrs: Record<string, string> = { "w:val": c.underlineStyle ?? "single" };
  if (c.underlineColor) attrs["w:color"] = hex(c.underlineColor);
  return attrs;
}

/** w:bdr element for a run border (the shared border-edge encoding). */
const runBorderXml = (b: NonNullable<CharStyle["runBorder"]>): string => borderEdgeXml("bdr", b);

/** Minor run typography & effects (OOXML w:rPr extras) common to the full and
 *  partial rPr serializers: double strike, the boolean text effects, character
 *  width scaling, kerning, baseline position, run border, fitText, and emphasis
 *  marks. Only DEFINED/truthy fields are emitted, so a run without them serializes
 *  exactly as before (no drift). */
function runEffectsXml(s: Partial<CharStyle>): string[] {
  const out: string[] = [];
  // Emit explicit on/off (w:val="1"/"0") whenever DEFINED — so a style patch's
  // `false` can clear an inherited w:rStyle value, mirroring w:b/w:i/w:strike.
  // Concrete runs leave these undefined unless set, so output stays drift-free.
  if (s.doubleStrikethrough !== undefined) out.push(el("w:dstrike", { "w:val": s.doubleStrikethrough ? "1" : "0" }));
  if (s.outline !== undefined) out.push(el("w:outline", { "w:val": s.outline ? "1" : "0" }));
  if (s.shadow !== undefined) out.push(el("w:shadow", { "w:val": s.shadow ? "1" : "0" }));
  if (s.emboss !== undefined) out.push(el("w:emboss", { "w:val": s.emboss ? "1" : "0" }));
  if (s.imprint !== undefined) out.push(el("w:imprint", { "w:val": s.imprint ? "1" : "0" }));
  if (s.noProof !== undefined) out.push(el("w:noProof", { "w:val": s.noProof ? "1" : "0" }));
  if (s.snapToGrid !== undefined) out.push(el("w:snapToGrid", { "w:val": s.snapToGrid ? "1" : "0" }));
  // w:lang (issue #168) — emit whichever proofing-language attrs are set. Shared by
  // concrete runs and style/docDefaults rPr patches, so a run's/style's language
  // round-trips. Absent when the lang object has no attributes.
  if (s.lang) {
    const langAttrs: Record<string, string> = {};
    if (s.lang.val) langAttrs["w:val"] = s.lang.val;
    if (s.lang.eastAsia) langAttrs["w:eastAsia"] = s.lang.eastAsia;
    if (s.lang.bidi) langAttrs["w:bidi"] = s.lang.bidi;
    if (Object.keys(langAttrs).length > 0) out.push(el("w:lang", langAttrs));
  }
  if (s.widthScalePct !== undefined) out.push(el("w:w", { "w:val": s.widthScalePct }));
  if (s.kerningMinPx !== undefined) out.push(el("w:kern", { "w:val": pxToHalfPoints(s.kerningMinPx) }));
  if (s.positionPx !== undefined) out.push(el("w:position", { "w:val": pxToHalfPoints(s.positionPx) }));
  if (s.runBorder) out.push(runBorderXml(s.runBorder));
  if (s.fitTextPx !== undefined) out.push(el("w:fitText", { "w:val": pxToTwips(s.fitTextPx) }));
  if (s.emphasisMark) out.push(el("w:em", { "w:val": s.emphasisMark }));
  return out;
}

// Full rPr serializer: every toggle written explicitly (on/off) so a run's
// direct formatting fully overrides any inherited paragraph/named style on
// re-import. Shared by the main exporter (documentXml) and the headless TOC
// generator (recalc/generateTocDocx) so they can't drift.
// First family of a CSS font stack ("Georgia, serif" → "Georgia"); "" if absent.
const firstFamily = (stack: string | undefined): string => (stack ? (stack.split(",")[0] ?? "").trim() : "");

/** A w:rFonts element covering the Latin (ascii/hAnsi), complex-script (cs) and
 *  East-Asian (eastAsia) slots, or "" when no slot is set. cs defaults to the
 *  Latin family (Word's convention) so a plain run keeps round-tripping its w:cs. */
function rFontsXml(fontFamily: string | undefined, complexScript?: string, eastAsia?: string): string {
  const latin = firstFamily(fontFamily);
  const cs = firstFamily(complexScript) || latin;
  const ea = firstFamily(eastAsia);
  if (!latin && !cs && !ea) return "";
  const attrs: Record<string, string> = {};
  if (latin) {
    attrs["w:ascii"] = latin;
    attrs["w:hAnsi"] = latin;
  }
  if (cs) attrs["w:cs"] = cs;
  if (ea) attrs["w:eastAsia"] = ea;
  return el("w:rFonts", attrs);
}

/** A reference may be for some of the text only (w:cstheme alone is common): the fonts of the rest
 *  are named, or a document with the same theme and other styles would give them its own. */
function withNames(reference: string, s: CharStyle): string {
  const latin = firstFamily(s.fontFamily);
  const names = { ascii: latin, hAnsi: latin, cs: firstFamily(s.fontFamilyComplexScript), eastAsia: firstFamily(s.fontFamilyEastAsia) };
  const missing: Record<string, string> = {};
  for (const [slot, name] of Object.entries(names)) {
    const theme = slot === "cs" ? "cstheme" : `${slot}Theme`;
    if (name && !reference.includes(` w:${slot}=`) && !reference.includes(` w:${theme}=`)) missing[`w:${slot}`] = name;
  }
  return reference.slice(0, -"/>".length) + el("w:rFonts", missing).slice("<w:rFonts".length);
}

export function runPropsXml(s: CharStyle): string {
  const children: string[] = [];
  // w:rStyle (character-style reference) must be the first child of w:rPr; the
  // concrete props below still override it on re-import (Word semantics).
  if (s.charStyleId) children.push(el("w:rStyle", { "w:val": s.charStyleId }));
  // The file's reference to the theme's fonts, until somebody chooses another font.
  // It is read and written anew, and has no content: anybody who can edit the document can set it.
  const kept = s.carried?.["fonts"] === fontNames(s) ? carriedXml(s.carried, "themedRun")[0] : undefined;
  const themed = kept?.endsWith("/>") && !kept.includes("</") ? kept : undefined;
  const rFonts = themed ? withNames(themed, s) : rFontsXml(s.fontFamily, s.fontFamilyComplexScript, s.fontFamilyEastAsia);
  if (rFonts) children.push(rFonts);
  // Word formats Arabic and Hebrew by properties of their own.
  for (const tag of ["w:b", "w:bCs"]) children.push(el(tag, { "w:val": s.bold ? "1" : "0" }));
  for (const tag of ["w:i", "w:iCs"]) children.push(el(tag, { "w:val": s.italic ? "1" : "0" }));
  // w:caps / w:smallCaps precede w:strike in the CT_RPr schema sequence. Emit an
  // explicit OFF (w:val="0") for a false value so it clears an inherited (rStyle/
  // style-cascade) all-caps/small-caps on re-import; undefined stays absent.
  if (s.caps !== undefined) children.push(el("w:caps", { "w:val": s.caps ? "1" : "0" }));
  if (s.smallCaps !== undefined) children.push(el("w:smallCaps", { "w:val": s.smallCaps ? "1" : "0" }));
  // Always emit an explicit on/off (like w:b/w:i above) so a strike CLEARED against a
  // striking character style survives re-import instead of the style's strike returning
  // via toggle XOR (issue #155); undefined stays absent.
  children.push(el("w:strike", { "w:val": s.strikethrough ? "1" : "0" }));
  if (s.hidden !== undefined) children.push(el("w:vanish", { "w:val": s.hidden ? "1" : "0" })); // preserved hidden text

  children.push(el("w:color", { "w:val": hex(s.color) }));
  children.push(el("w:sz", { "w:val": pxToHalfPoints(s.fontSizePx) }));
  children.push(el("w:szCs", { "w:val": pxToHalfPoints(s.fontSizePx) }));
  children.push(el("w:u", underlineAttrs(s)));
  if (s.letterSpacingPx !== undefined) children.push(el("w:spacing", { "w:val": pxToTwips(s.letterSpacingPx) }));
  if (s.highlightColor) {
    const name = HIGHLIGHT_NAME[s.highlightColor.toLowerCase()];
    // Word's highlighter has a few colours only; any other is shading there.
    children.push(name ? el("w:highlight", { "w:val": name }) : shdFillXml(s.highlightColor));
  } else if (s.highlightCleared) {
    // Explicit clear (issue #155) — beats a highlight the run's w:rStyle carries.
    // The style may have it as shading, which that doesn't clear.
    children.push(el("w:highlight", { "w:val": "none" }), shdClearXml());
  }
  if (s.verticalAlign) children.push(el("w:vertAlign", { "w:val": s.verticalAlign === "super" ? "superscript" : "subscript" }));
  else if (s.footnoteRef || s.endnoteRef || s.charStyleId) children.push(el("w:vertAlign", { "w:val": "baseline" })); // else it is read as raised
  children.push(...runEffectsXml(s));
  // Emit an explicit OFF (w:val="0") so an imported w:rtl="0" round-trips and can
  // still clear an inherited RTL run style; undefined stays absent.
  if (s.rtl === true) children.push(el("w:rtl"));
  else if (s.rtl === false) children.push(el("w:rtl", { "w:val": "0" }));
  // Word enforces CT_RPr's xsd:sequence — sort to schema order (issue #180).
  return el("w:rPr", undefined, orderChildren(children, RPR_ORDER).join(""));
}

/** Whether automatic spacing counts for nothing in the document that is written, so that a space beside
 *  it is no sign that somebody changed it. */
let autoIgnored = false;
export const setAutoIgnored = (on: boolean): void => {
  autoIgnored = on;
};
/** As in the layout, a space that was changed since is no longer automatic. */
const isAuto = (on: boolean, px: number | undefined): string => (on && (autoIgnored || px === undefined || px === AUTO_PARA_SPACING_PX) ? "1" : "0");

/** w:spacing of a paragraph. */
function spacingXml(style: ParaStyle | (ObjectSpacing & { lineHeight: number })): string {
  // Fixed (exact/atLeast) spacing emits w:line in twips, but only with a height —
  // a rule without lineHeightPx would serialize w:line="0"; fall back to the
  // multiplier (240ths, lineRule="auto") instead.
  const fixed = style.lineRule !== undefined && style.lineHeightPx !== undefined;
  const attrs: Record<string, string | number> = {
    "w:before": pxToTwips(style.spaceBeforePx),
    "w:after": pxToTwips(style.spaceAfterPx),
    "w:line": fixed ? pxToTwips(style.lineHeightPx!) : multiplierToLine(style.lineHeight),
    "w:lineRule": fixed ? style.lineRule! : "auto",
  };
  // Auto-spacing (issue #160): re-emit the autospacing attributes; Word ignores the
  // explicit before/after when these are on, but we emit both (as Word does). Off is said
  // too, or the paragraph has it from its style.
  if (style.spaceBeforeAuto !== undefined) attrs["w:beforeAutospacing"] = isAuto(style.spaceBeforeAuto, style.spaceBeforePx);
  if (style.spaceAfterAuto !== undefined) attrs["w:afterAutospacing"] = isAuto(style.spaceAfterAuto, style.spaceAfterPx);
  return el("w:spacing", attrs);
}

/** w:spacing of the paragraph that holds an object. It is always written, or Word would take
 *  the spacing of its default style, which we don't show (#198). */
export const objectSpacingXml = (spacing: ObjectSpacing | undefined): string =>
  spacingXml({ spaceBeforePx: 0, spaceAfterPx: 0, ...spacing, lineHeight: spacing?.lineHeight ?? 1 });

/** Said outright: without it, a picture had the indent that the style of the text has, half a first line beside the middle. */
export const NO_INDENT = el("w:ind", { "w:left": 0, "w:right": 0, "w:firstLine": 0 });

/** A paragraph that holds a w:drawing and nothing else. */
export function objectParagraphXml(spacing: ObjectSpacing | undefined, align: "left" | "center" | "right", drawing: string, indent = NO_INDENT): string {
  // Word takes the height of the line from the run, or in old files from the paragraph's mark.
  const font =
    spacing?.fontFamily !== undefined && spacing.fontSizePx !== undefined
      ? partialRPrXml({ fontFamily: spacing.fontFamily, fontSizePx: spacing.fontSizePx })
      : "";
  // w:spacing, w:ind, w:jc, w:rPr is their order in CT_PPr.
  return el("w:p", undefined, el("w:pPr", undefined, objectSpacingXml(spacing) + indent + el("w:jc", { "w:val": align }) + font) + el("w:r", undefined, font + drawing));
}

// The spacing/indent/jc/tabs core shared by every full pPr: returned as a LIST of
// child elements (NOT wrapped in w:pPr) so the main exporter can interleave them with
// pStyle/numPr/breaks/section props and sort the merged list to schema order, while
// the TOC generator wraps them directly (also via orderChildren). The elements are
// pushed in a convenient order; `orderChildren`/PPR_ORDER give them their final,
// Word-valid CT_PPr sequence (issue #180).
export function paraCoreXml(style: ParaStyle): string[] {
  const c: string[] = [];
  // w:bidi precedes w:spacing/w:ind/w:jc in the CT_PPr schema sequence. An explicit
  // "ltr" emits w:bidi="0" so an imported w:bidi="0" round-trips (clears inherited
  // RTL); undefined stays absent.
  if (style.direction === "rtl") c.push(el("w:bidi"));
  else if (style.direction === "ltr") c.push(el("w:bidi", { "w:val": "0" }));
  c.push(spacingXml(style));
  const ind: Record<string, number> = {};
  if (style.indentLeftPx) ind["w:left"] = pxToTwips(style.indentLeftPx);
  if (style.indentRightPx) ind["w:right"] = pxToTwips(style.indentRightPx);
  if (style.indentFirstLinePx > 0) ind["w:firstLine"] = pxToTwips(style.indentFirstLinePx);
  else if (style.indentFirstLinePx < 0) ind["w:hanging"] = pxToTwips(-style.indentFirstLinePx);
  if (Object.keys(ind).length > 0) c.push(el("w:ind", ind));
  // w:contextualSpacing follows w:ind in the CT_PPr schema sequence. Emit an
  // explicit OFF (w:val="0") for `false` so it can clear an inherited style's
  // suppression on re-import; undefined stays absent.
  if (style.contextualSpacing === true) c.push(el("w:contextualSpacing"));
  else if (style.contextualSpacing === false) c.push(el("w:contextualSpacing", { "w:val": "0" }));
  c.push(el("w:jc", { "w:val": JC[style.align] }));
  if (style.tabStops && style.tabStops.length > 0) {
    c.push(el("w:tabs", undefined, style.tabStops.map(tabXml).join("")));
  }
  return c;
}

/** One w:tab element — a real stop, or an explicit clear (issue #154) that re-emits
 *  `w:val="clear"` (position only) so a removed style tab stays removed on re-import. */
function tabXml(t: TabStop): string {
  if (t.cleared) return el("w:tab", { "w:val": "clear", "w:pos": pxToTwips(t.posPx) });
  return el("w:tab", {
    "w:val": t.align ? (TAB_VAL[t.align] ?? "left") : "left",
    "w:pos": pxToTwips(t.posPx),
    "w:leader": t.leader && t.leader !== "none" ? TAB_LEADER[t.leader] : undefined,
  });
}

/** `kept`: the style's own w:rFonts, where the file names no font for its Latin text. */
export function partialRPrXml(c: Partial<CharStyle>, kept: string[] = []): string {
  const out: string[] = [];
  const rFonts = rFontsXml(c.fontFamily, c.fontFamilyComplexScript, c.fontFamilyEastAsia);
  // There may only be one.
  if (rFonts && kept.length > 0) {
    const own = rFonts.slice("<w:rFonts".length, -"/>".length);
    const said = [...own.matchAll(/ (w:\w+)=/g)].flatMap(([, name]) => [name, name === "w:cs" ? "w:cstheme" : `${name}Theme`]);
    out.push(...kept.map((x) => (x.startsWith("<w:rFonts") ? x.replace(/ (w:\w+)="[^"]*"/g, (at, name: string) => (said.includes(name) ? "" : at)).replace(/\s*\/>$/, () => `${own}/>`) : x)));
  } else out.push(...kept, ...(rFonts ? [rFonts] : []));
  if (c.bold !== undefined) for (const tag of ["w:b", "w:bCs"]) out.push(el(tag, { "w:val": c.bold ? "1" : "0" }));
  if (c.italic !== undefined) for (const tag of ["w:i", "w:iCs"]) out.push(el(tag, { "w:val": c.italic ? "1" : "0" }));
  if (c.caps !== undefined) out.push(el("w:caps", { "w:val": c.caps ? "1" : "0" }));
  if (c.smallCaps !== undefined) out.push(el("w:smallCaps", { "w:val": c.smallCaps ? "1" : "0" }));
  if (c.strikethrough !== undefined) out.push(el("w:strike", { "w:val": c.strikethrough ? "1" : "0" }));
  if (c.color) out.push(el("w:color", { "w:val": hex(c.color) }));
  if (c.fontSizePx !== undefined) {
    const sz = Math.round(c.fontSizePx * 1.5);
    out.push(el("w:sz", { "w:val": sz }));
    out.push(el("w:szCs", { "w:val": sz }));
  }
  if (c.underline !== undefined) out.push(el("w:u", underlineAttrs(c as Pick<CharStyle, "underline" | "underlineStyle" | "underlineColor">)));
  if (c.highlightColor) out.push(shdFillXml(c.highlightColor)); // w:highlight is only for runs
  if (c.verticalAlign) out.push(el("w:vertAlign", { "w:val": c.verticalAlign === "super" ? "superscript" : "subscript" }));
  out.push(...runEffectsXml(c));
  return out.length > 0 ? el("w:rPr", undefined, orderChildren(out, RPR_ORDER).join("")) : "";
}

// w:pBdr — paragraph borders. Only edges that are set are written (no "explicit
// empty" semantics — a paragraph with no borders omits w:pBdr). Shared by the
// full pPr emitter (documentXml) and the style-patch emitter below.
export function paraBordersXml(b: NonNullable<ParaStyle["borders"]>): string {
  const inner = (["top", "left", "bottom", "right", "between"] as const)
    .map((edge) => borderEdgeXml(edge, b[edge], b[edge] && Math.round(paraBorderSpacePx(edge, b[edge]) * 0.75)))
    .join("");
  return inner ? el("w:pBdr", undefined, inner) : "";
}

/** The list that a style numbers its paragraphs by, and the indent they have from it. */
export interface StyleList { numId: number; level: number; indentPx: number }

export function partialPPrXml(p: Partial<ParaStyle>, list?: StyleList): string {
  const out: string[] = [];
  if (list) out.push(el("w:numPr", undefined, el("w:ilvl", { "w:val": list.level }) + el("w:numId", { "w:val": list.numId })));
  if (p.direction === "rtl") out.push(el("w:bidi"));
  else if (p.direction === "ltr") out.push(el("w:bidi", { "w:val": "0" }));
  if (p.align) out.push(el("w:jc", { "w:val": JC[p.align] ?? "left" }));
  const sp: Record<string, number | string> = {};
  if (p.spaceBeforePx !== undefined) sp["w:before"] = pxToTwips(p.spaceBeforePx);
  if (p.spaceAfterPx !== undefined) sp["w:after"] = pxToTwips(p.spaceAfterPx);
  if (p.spaceBeforeAuto !== undefined) sp["w:beforeAutospacing"] = isAuto(p.spaceBeforeAuto, p.spaceBeforePx); // issue #160
  if (p.spaceAfterAuto !== undefined) sp["w:afterAutospacing"] = isAuto(p.spaceAfterAuto, p.spaceAfterPx);
  if (p.lineRule !== undefined && p.lineHeightPx !== undefined) {
    sp["w:line"] = pxToTwips(p.lineHeightPx);
    sp["w:lineRule"] = p.lineRule;
  } else if (p.lineHeight !== undefined) {
    sp["w:line"] = multiplierToLine(p.lineHeight);
    sp["w:lineRule"] = "auto";
  }
  if (Object.keys(sp).length > 0) out.push(el("w:spacing", sp));
  const ind: Record<string, number> = {};
  // In the model a list's indent comes on top of the style's; in Word the style's replaces it.
  if (p.indentLeftPx !== undefined && (!list || p.indentLeftPx !== 0)) ind["w:left"] = pxToTwips(p.indentLeftPx + (list?.indentPx ?? 0));
  if (p.indentRightPx !== undefined) ind["w:right"] = pxToTwips(p.indentRightPx);
  if (p.indentFirstLinePx !== undefined && !(list && p.indentFirstLinePx === 0)) {
    if (p.indentFirstLinePx >= 0) ind["w:firstLine"] = pxToTwips(p.indentFirstLinePx);
    else ind["w:hanging"] = pxToTwips(-p.indentFirstLinePx);
  }
  if (Object.keys(ind).length > 0) out.push(el("w:ind", ind));
  if (p.contextualSpacing === true) out.push(el("w:contextualSpacing"));
  else if (p.contextualSpacing === false) out.push(el("w:contextualSpacing", { "w:val": "0" }));
  if (p.pageBreakBefore !== undefined) out.push(el("w:pageBreakBefore", p.pageBreakBefore ? undefined : { "w:val": "0" }));
  if (p.keepWithNext !== undefined) out.push(el("w:keepNext", p.keepWithNext ? undefined : { "w:val": "0" }));
  if (p.keepLinesTogether !== undefined) out.push(el("w:keepLines", p.keepLinesTogether ? undefined : { "w:val": "0" }));
  // Minor paragraph props (issue #62) — see documentXml.pPrXml. In a style patch
  // `false` is a real override, so emit each on/off element whenever it is DEFINED
  // (false → w:val="0") to keep the style contract lossless.
  if (p.widowControl !== undefined) out.push(el("w:widowControl", p.widowControl ? undefined : { "w:val": "0" }));
  if (p.suppressLineNumbers !== undefined) out.push(el("w:suppressLineNumbers", p.suppressLineNumbers ? undefined : { "w:val": "0" }));
  if (p.mirrorIndents !== undefined) out.push(el("w:mirrorIndents", p.mirrorIndents ? undefined : { "w:val": "0" }));
  if (p.adjustRightInd !== undefined) out.push(el("w:adjustRightInd", p.adjustRightInd ? undefined : { "w:val": "0" }));
  // Unmodeled CJK / hyphenation toggles (issue #161) — round-trip-only, same on/off encoding.
  if (p.snapToGrid !== undefined) out.push(el("w:snapToGrid", p.snapToGrid ? undefined : { "w:val": "0" }));
  if (p.suppressAutoHyphens !== undefined) out.push(el("w:suppressAutoHyphens", p.suppressAutoHyphens ? undefined : { "w:val": "0" }));
  if (p.kinsoku !== undefined) out.push(el("w:kinsoku", p.kinsoku ? undefined : { "w:val": "0" }));
  if (p.overflowPunct !== undefined) out.push(el("w:overflowPunct", p.overflowPunct ? undefined : { "w:val": "0" }));
  if (p.wordWrap !== undefined) out.push(el("w:wordWrap", p.wordWrap ? undefined : { "w:val": "0" }));
  if (p.topLinePunct !== undefined) out.push(el("w:topLinePunct", p.topLinePunct ? undefined : { "w:val": "0" }));
  if (p.autoSpaceDE !== undefined) out.push(el("w:autoSpaceDE", p.autoSpaceDE ? undefined : { "w:val": "0" }));
  if (p.autoSpaceDN !== undefined) out.push(el("w:autoSpaceDN", p.autoSpaceDN ? undefined : { "w:val": "0" }));
  if (p.textAlignment) out.push(el("w:textAlignment", { "w:val": p.textAlignment }));
  if (p.outlineLevel !== undefined) out.push(el("w:outlineLvl", { "w:val": p.outlineLevel }));
  if (p.borders) out.push(paraBordersXml(p.borders));
  else if (p.bordersCleared) out.push(el("w:pBdr")); // issue #153: explicit "no box" delta
  if (p.shading) out.push(shdFillXml(p.shading));
  else if (p.shadingCleared) out.push(shdClearXml()); // issue #147: explicit "No Color" delta
  if (p.tabStops && p.tabStops.length > 0) {
    out.push(el("w:tabs", undefined, p.tabStops.map(tabXml).join("")));
  }
  // Word enforces CT_PPr's xsd:sequence — sort to schema order (issue #180).
  return out.length > 0 ? el("w:pPr", undefined, orderChildren(out, PPR_ORDER).join("")) : "";
}

// ---------------------------------------------------------------------------
// Table styles → w:style[@w:type="table"] with conditional formatting.

function condBordersXml(tag: string, b: CellBorders, inside = ""): string {
  return el(
    tag,
    undefined,
    borderEdgeXml("top", b.top) + borderEdgeXml("left", b.left) + borderEdgeXml("bottom", b.bottom) + borderEdgeXml("right", b.right) + inside,
  );
}

/** The w:shd fill element (clear pattern + explicit fill) — the one encoding of a
 *  model shading color, shared with documentXml's paragraph/cell/table emitters. */
export const shdFillXml = (fill: string): string => el("w:shd", { "w:val": "clear", "w:color": "auto", "w:fill": hex(fill) });

/** The empty w:shd element (issue #147) — Word's "Shading → No Color". Emitted for
 *  a `shadingCleared` paragraph/style so an explicit clear survives re-import
 *  instead of the named style's inherited fill silently returning. */
export const shdClearXml = (): string => el("w:shd", { "w:val": "clear", "w:color": "auto", "w:fill": "auto" });

function tblStylePrXml(cond: TableCond, props: TableCondProps): string {
  const tc: string[] = [];
  if (props.borders) tc.push(condBordersXml("w:tcBorders", props.borders));
  if (props.shading) tc.push(shdFillXml(props.shading));
  const tcPr = tc.length > 0 ? el("w:tcPr", undefined, tc.join("")) : "";
  return el("w:tblStylePr", { "w:type": cond }, partialPPrXml(props.para ?? {}) + partialRPrXml(props.char ?? {}) + tcPr);
}

/** One table style. Base (wholeTable) → rPr/pPr + tblPr(borders/shd/band sizes);
 *  each other condition → a w:tblStylePr. */
export function tableStyleXml(style: TableStyle, isDefault = false): string {
  const base = style.conds.wholeTable ?? {};
  const tblPrKids: string[] = [];
  if (style.rowBandSize !== undefined) tblPrKids.push(el("w:tblStyleRowBandSize", { "w:val": style.rowBandSize }));
  if (style.colBandSize !== undefined) tblPrKids.push(el("w:tblStyleColBandSize", { "w:val": style.colBandSize }));
  tblPrKids.push(...carriedXml(style.carried, "tableStyle"));
  const inside = carriedXml(style.carried, "tableStyleBorders").join("");
  if (base.borders || inside) tblPrKids.push(condBordersXml("w:tblBorders", base.borders ?? {}, inside));
  if (base.shading) tblPrKids.push(shdFillXml(base.shading));
  const tblPr = tblPrKids.length > 0 ? el("w:tblPr", undefined, orderChildren(tblPrKids, TBLPR_ORDER).join("")) : "";
  const conds = (Object.entries(style.conds) as [TableCond, TableCondProps][])
    .filter(([c]) => c !== "wholeTable")
    .map(([c, p]) => tblStylePrXml(c, p));
  const body = [
    el("w:name", { "w:val": style.name }),
    style.basedOn ? el("w:basedOn", { "w:val": style.basedOn }) : "",
    ...carriedXml(style.carried, "style"),
    partialPPrXml(base.para ?? {}),
    partialRPrXml(base.char ?? {}),
    tblPr,
    ...conds,
  ].filter((x) => x !== "");
  return el("w:style", { "w:type": "table", "w:styleId": style.id, ...(isDefault ? { "w:default": "1" } : {}) }, orderChildren(body, STYLE_ORDER).join(""));
}
