// What about the formatting of two pieces of text or two paragraphs differs, as far as anyone
// would call it a change: not the same thing in other words ("#000" and "#000000", absent and
// off), and not what isn't formatting at all.

import type { CharStyle, ParaStyle } from "../model/document";

export interface StyleChange<S> {
  patch: Partial<S>;
  /** What was there before. `undefined` for what wasn't. */
  inverse: Partial<S>;
}

/** What the text is or what it belongs to, and what can't be seen. */
const NOT_LOOKS: ReadonlySet<string> = new Set<keyof CharStyle | keyof ParaStyle>([
  "fieldId", "footnoteRef", "endnoteRef", "noteMark", "sdtPath", "equation", "symbol", "lang", "noProof", "snapToGrid", "charStyleId", "kerningMinPx",
  "fontFamilyComplexScript", "fontFamilyEastAsia",
  "rtl", // saving adds it to Hebrew and Arabic typed here, which then looks the same
  "carried", "tocEntry", "sectionBreak", "outlineLevel", "listCleared", "bordersCleared", "shadingCleared", "highlightCleared",
  "suppressLineNumbers", "mirrorIndents", "adjustRightInd", "suppressAutoHyphens", "kinsoku", "overflowPunct", "wordWrap", "topLinePunct",
  "autoSpaceDE", "autoSpaceDN", "spaceBeforeAuto", "spaceAfterAuto", "widowControl", "keepWithNext", "keepLinesTogether", "pageBreakOnly", "markShown",
]);
/** The same for what is inside of those and of other things. */
const ASIDE: ReadonlySet<string> = new Set(["carried", "z", "decorative"]);

/** Fields that mean something other than "none" when absent. */
const ABSENT: Record<string, unknown> = {
  widthScalePct: 100, underlineStyle: "single", textAlignment: "baseline", direction: "ltr",
  headerDistancePx: 48, footerDistancePx: 48, breakType: "nextPage", vAlign: "top", overlap: "overlap", widthMode: "fixed", wrap: "block",
};

function plain(key: string, v: unknown): unknown {
  if (v === undefined || v === null || v === false || v === "" || v === 0) return ABSENT[key];
  if (key === "rotation") return ((v as number) + 360) % 360;
  if (typeof v !== "string") return v;
  if (key === "link" && v.startsWith("#")) return undefined; // to somewhere in the document
  if (key === "fontFamily") return v.split(",")[0]!.trim().replace(/^["']|["']$/g, "").toLowerCase();
  const hex = /^#([0-9a-f])([0-9a-f])([0-9a-f])$/i.exec(v);
  return hex ? `#${hex.slice(1).map((c) => c + c).join("")}`.toLowerCase() : v.startsWith("#") ? v.toLowerCase() : v;
}

function same(key: string, a: unknown, b: unknown): boolean {
  if (Object.is(a, b)) return true;
  const [x, y] = [plain(key, a), plain(key, b)];
  // A file has its sizes in other units, and rounded: half points for text.
  if (typeof x === "number" || typeof y === "number") return Math.abs(Number(x ?? 0) - Number(y ?? 0)) < (key === "lineHeight" ? 0.02 : 0.35);
  if (Object.is(x, y)) return true;
  if (typeof x !== "object" || typeof y !== "object" || !x || !y) return false;
  const [left, right] = [x as Record<string, unknown>, y as Record<string, unknown>];
  return [...new Set([...Object.keys(left), ...Object.keys(right)])].every((k) => ASIDE.has(k) || same(k, left[k], right[k]));
}

/** Undefined if there is no difference. */
export function styleChange<S extends CharStyle | ParaStyle>(before: S, after: S): StyleChange<S> | undefined {
  if (before === after) return undefined;
  const [patch, inverse]: [Partial<S>, Partial<S>] = [{}, {}];
  let any = false;
  for (const k of new Set([...Object.keys(before), ...Object.keys(after)] as (keyof S & string)[])) {
    if (NOT_LOOKS.has(k) || same(k, before[k], after[k])) continue;
    // Only what is seen: the color of an underline that isn't there is not.
    if ((k === "underlineStyle" || k === "underlineColor") && !(before as CharStyle).underline && !(after as CharStyle).underline) continue;
    patch[k] = after[k];
    inverse[k] = before[k];
    any = true;
  }
  return any ? { patch, inverse } : undefined;
}

/** Whether two things look the same apart from what they contain. */
export function sameProps(a: object, b: object, without: readonly string[]): boolean {
  const [left, right] = [a as Record<string, unknown>, b as Record<string, unknown>];
  return [...new Set([...Object.keys(left), ...Object.keys(right)])].every((k) => without.includes(k) || same(k, left[k], right[k]));
}
