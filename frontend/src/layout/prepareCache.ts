// The pretext prepare-cache: prepareRichInline does the expensive measurement
// once per paragraph; invalidated only when the paragraph's revision changes
// (text/style edits). Width changes do NOT invalidate — re-breaking lines is
// cheap arithmetic.
//
// Soft line breaks: a "\v" in run text is a hard break WITHIN the paragraph
// (Shift+Enter). The paragraph splits into segments at every \v; each segment
// gets its own prepare. The \v itself is one UTF-16 unit in the offset space —
// segment k starts at (end of segment k-1) + 1 — so caret math and backspace
// need zero special-casing.

import {
  prepareRichInline,
  type PreparedRichInline,
  type RichInlineCursor,
  type RichInlineItem,
} from "@chenglou/pretext/rich-inline";
import { clearCache, prepareWithSegments } from "@chenglou/pretext";
import { clearAnalysisCaches, isCJK, setAnalysisLocale } from "@chenglou/pretext/analysis";
import type { CharStyle, Paragraph, Run } from "@cw/shared";
import { charStyleToFont, measureTextWidth } from "./metrics";
import { firstFamilyToken, KERNED, MATH_FONT_FAMILY, CJK_FONT_FAMILY } from "../fonts/clones";
import { EAST_ASIAN_FAMILY, isEastAsianFamily } from "../fonts/naturalHeights";
import { clearEquationBoxes, equationBox } from "./math/equationLayout";
import { innerSpacingPx, SMALL_CAPS_SCALE, widthScale } from "../paint/paintStyle";

// ---------------------------------------------------------------------------
// Script-fallback tuning (CJK + Arabic). The fallback families are RE-ASSERTED by
// the engine at the top of each layout() pass (a synchronous, await-free span) from
// its per-instance config — exactly like setActiveFontRegistry. So concurrent
// editors / export jobs each see their own config with no shared-mutable-state race
// and no lock: the values are set and read within the same atomic layout span, never
// across an `await`.

// The CJK fallback family active for the CURRENT layout pass (null = leave CJK runs
// untouched, so the browser's system fallback renders them on screen).
let activeCjkFallback: string | null = null;

/** Told of the text that the bundled CJK fallback may be asked to draw: the editor fetches more of
 *  that font when it has to. */
export const cjkText: { seen?: (text: string) => void } = {};

/** Set the CJK fallback family for the upcoming layout pass. The engine calls this
 *  synchronously at layout() top; `""`/whitespace is treated as "no fallback". */
export function setActiveCjkFallback(family: string | null | undefined): void {
  activeCjkFallback = family && family.trim().length > 0 ? family.trim() : null;
}

// The Arabic fallback family active for the CURRENT layout pass (null = leave Arabic
// runs untouched, so the browser's system fallback renders them on screen).
let activeArabicFallback: string | null = null;

/** Set the Arabic fallback family for the upcoming layout pass. The engine calls
 *  this synchronously at layout() top; `""`/whitespace is treated as "no fallback". */
export function setActiveArabicFallback(family: string | null | undefined): void {
  activeArabicFallback = family && family.trim().length > 0 ? family.trim() : null;
}

// The Hebrew fallback family active for the CURRENT layout pass (null = leave Hebrew
// runs untouched, so the browser's system fallback renders them on screen).
let activeHebrewFallback: string | null = null;

/** Set the Hebrew fallback family for the upcoming layout pass. The engine calls
 *  this synchronously at layout() top; `""`/whitespace is treated as "no fallback". */
export function setActiveHebrewFallback(family: string | null | undefined): void {
  activeHebrewFallback = family && family.trim().length > 0 ? family.trim() : null;
}

// pretext's analyzer locale is PROCESS-GLOBAL inside the library (it can't be made
// per-call), so the engine applies it synchronously at layout() top too — within the
// same await-free span, so concurrent layouts each assert their own. Idempotent per
// value so the editor's per-keystroke relayouts don't thrash the analyzer cache.
let lastLocale: string | undefined;
let lastLocaleApplied = false;
export function applyCjkLocale(locale: string | undefined): void {
  if (lastLocaleApplied && lastLocale === locale) return;
  setAnalysisLocale(locale);
  clearAnalysisCaches();
  lastLocale = locale;
  lastLocaleApplied = true;
}

/** Measure everything anew, for when a font has arrived: until then the browser used another
 *  in its place, and pretext keeps the width of each word by the font's name. It can't forget
 *  those of one font only. An engine's own caches are dropped with its reset(). */
export function forgetWidths(): void {
  clearCache();
  clearEquationBoxes();
  closer.clear();
}

const hasCjk = (text: string): boolean => {
  for (const ch of text) if (isCJK(ch)) return true;
  return false;
};

/** Whether the CJK fallback draws it. More than pretext takes for CJK, which is about where lines
 *  may end: also upright brackets, small signs, squared units and the like (as in cjkMore.ts). */
const isDrawnAsCjk = (ch: string): boolean => isCJK(ch) || /[\u2e80-\u33ff\ufe30-\ufe6f]/.test(ch);

/** True when the code point is in any Arabic Unicode block.
 *  Covers Basic Arabic (0600–06FF), Arabic Supplement (0750–077F),
 *  Arabic Extended-B (0870–089F), Arabic Extended-A (08A0–08FF),
 *  Arabic Presentation Forms-A (FB50–FDFF), and
 *  Arabic Presentation Forms-B (FE70–FEFF). */
function isArabic(ch: string): boolean {
  const cp = ch.codePointAt(0);
  if (cp === undefined) return false;
  return (
    (cp >= 0x0600 && cp <= 0x06ff) ||
    (cp >= 0x0750 && cp <= 0x077f) ||
    (cp >= 0x0870 && cp <= 0x089f) ||
    (cp >= 0x08a0 && cp <= 0x08ff) ||
    (cp >= 0xfb50 && cp <= 0xfdff) ||
    (cp >= 0xfe70 && cp <= 0xfeff)
  );
}

const hasArabic = (text: string): boolean => {
  for (const ch of text) if (isArabic(ch)) return true;
  return false;
};

/** True when the code point is in a Hebrew Unicode block.
 *  Covers the Hebrew block (0590–05FF) and the Hebrew letters/ligatures in
 *  Alphabetic Presentation Forms (FB1D–FB4F). */
function isHebrew(ch: string): boolean {
  const cp = ch.codePointAt(0);
  if (cp === undefined) return false;
  return (cp >= 0x0590 && cp <= 0x05ff) || (cp >= 0xfb1d && cp <= 0xfb4f);
}

const hasHebrew = (text: string): boolean => {
  for (const ch of text) if (isHebrew(ch)) return true;
  return false;
};

/** Script tag for a character: "arabic" | "hebrew" | "cjk" | "other". Used to split
 *  runs at script boundaries when CJK, Arabic, and/or Hebrew fallbacks are configured. */
type ScriptTag = "arabic" | "hebrew" | "cjk" | "other";

function scriptOf(ch: string, cjkFam: string | null, arabicFam: string | null, hebrewFam: string | null): ScriptTag {
  if (arabicFam && isArabic(ch)) return "arabic";
  if (hebrewFam && isHebrew(ch)) return "hebrew";
  if (cjkFam && isDrawnAsCjk(ch)) return "cjk";
  return "other";
}

/** A run as it is laid out. */
export interface DisplayRun extends Run {
  /** The look that its line is as high as, where that isn't the one it is drawn with: the font
   *  the document names for a script that is drawn with another, the full size of small caps. */
  tall?: CharStyle;
}

/** Split runs at CJK ↔ Arabic ↔ other script boundaries, retargeting each script
 *  piece to its configured fallback family. Offset-transparent: the concatenated text
 *  and its length are unchanged, so every downstream offset/itemIndex mapping still
 *  holds. No-op when no fallback fonts are configured or a run carries no CJK/Arabic. */
export function scriptSplitRuns(runs: DisplayRun[]): DisplayRun[] {
  const cjkFam = activeCjkFallback;
  const arabicFam = activeArabicFallback;
  const hebrewFam = activeHebrewFallback;
  if (!cjkFam && !arabicFam && !hebrewFam) return runs;

  const out: DisplayRun[] = [];
  let changed = false;
  for (const run of runs) {
    const runFamily = firstFamilyToken(run.style.fontFamily);
    if (cjkFam === CJK_FONT_FAMILY) cjkText.seen?.(run.text);
    const needsCjk = cjkFam && runFamily !== cjkFam && isDrawnAsCjk(run.text);
    const needsArabic = arabicFam && runFamily !== arabicFam && hasArabic(run.text);
    const needsHebrew = hebrewFam && runFamily !== hebrewFam && hasHebrew(run.text);
    if (run.text.length === 0 || (!needsCjk && !needsArabic && !needsHebrew)) {
      out.push(run);
      continue;
    }
    changed = true;
    let buf = "";
    let bufScript: ScriptTag | null = null;
    const flush = (): void => {
      if (buf.length === 0) return;
      let fontFamily = run.style.fontFamily;
      if (bufScript === "arabic" && arabicFam) fontFamily = arabicFam;
      else if (bufScript === "hebrew" && hebrewFam) fontFamily = hebrewFam;
      else if (bufScript === "cjk" && cjkFam) fontFamily = cjkFam;
      if (fontFamily === run.style.fontFamily) out.push({ ...run, text: buf });
      else {
        const tall = run.tall ?? run.style;
        const eastAsian = run.style.fontFamilyEastAsia ?? run.style.fontFamily;
        const named =
          bufScript !== "cjk" ? tall.fontFamily : isEastAsianFamily(firstFamilyToken(eastAsian)) ? eastAsian : EAST_ASIAN_FAMILY;
        out.push({ text: buf, style: { ...run.style, fontFamily }, tall: { ...tall, fontFamily: named } });
      }
      buf = "";
    };
    for (const ch of run.text) {
      const s = scriptOf(ch, cjkFam, arabicFam, hebrewFam);
      if (bufScript !== null && s !== bufScript) flush();
      bufScript = s;
      buf += ch;
    }
    flush();
  }
  return changed ? out : runs;
}

export interface PreparedSegment {
  prepared: PreparedRichInline;
  /** The segment's runs (\v stripped) — itemIndex in pretext fragments maps here. */
  runs: DisplayRun[];
  /** Global UTF-16 offset of the segment start within the paragraph text. */
  startOffset: number;
  /** The look of the line break that ends the segment, or of the last text: how high the line
   *  is when it is empty. */
  endStyle?: CharStyle | undefined;
  /** By run: whether it goes on in the word before it, so that no line may end between the two.
   *  Absent when no word is made of several runs. */
  joined?: boolean[];
  /** Spaces that have a room of their own (see keepSpaces): those before the text, those between
   *  two runs, by the second, and those after the text. */
  lead?: Spaces[];
  spaces?: Map<number, Spaces[]>;
  trail?: Spaces[];
  /** Nothing but formulas: as in Word they are as large as in a paragraph of their own, and
   *  stand in the middle. */
  apart?: true;
}

/** Spaces of a run, by their place in it. */
export interface Spaces { run: number; start: number; end: number; width: number }

interface Entry {
  revision: number;
  segments: PreparedSegment[];
}

/** Split runs at "\v" into per-segment run lists with global start offsets. */
export function segmentRuns(runs: Run[]): Pick<PreparedSegment, "runs" | "startOffset" | "endStyle">[] {
  const segs: ReturnType<typeof segmentRuns> = [];
  let cur: Run[] = [];
  let segStart = 0;
  let pos = 0;
  for (const r of runs) {
    let local = 0;
    for (;;) {
      const idx = r.text.indexOf("\v", local);
      if (idx < 0) break;
      const piece = r.text.slice(local, idx);
      if (piece.length > 0) cur.push({ text: piece, style: r.style });
      pos += idx - local;
      segs.push({ runs: cur, startOffset: segStart, endStyle: r.style });
      pos += 1; // the \v itself occupies one offset
      segStart = pos;
      cur = [];
      local = idx + 1;
    }
    const rest = r.text.slice(local);
    if (rest.length > 0) cur.push({ text: rest, style: r.style });
    pos += rest.length;
  }
  segs.push({ runs: cur, startOffset: segStart, endStyle: runs.at(-1)?.style });
  return segs;
}

function toItems(runs: Run[]): RichInlineItem[] {
  // Hidden runs stay in the list (so item indices line up with seg.runs and the
  // run-offset accounting is unchanged) but contribute EMPTY text to pretext — no
  // fragment, zero width, never painted. Offsets still span the full text.
  return runs.map((run) => {
    // Inline equation: the run is a single U+FFFC reserving the math box width. We
    // keep the sentinel as the item text (pretext drops empty-text items, so a
    // true zero-width placeholder would erase the fragment entirely). pretext's
    // occupied width for a `break:'never'` item is `naturalWidth + extraWidth`, so
    // we set extraWidth to the SIGNED delta `box.width - sentinelW`: occupied then
    // collapses to exactly `box.width` for narrow AND wide equations (the old
    // `max(0, …)` clamp over-reserved whenever the box was narrower than the U+FFFC
    // glyph — see #16). `naturalWidth === sentinelW` since both measure the sentinel
    // through the same context. `break:'never'` keeps it atomic; breakNextLine then
    // swaps the box's metrics in for the line.
    if (run.style.equation && !run.style.hidden) {
      const font = charStyleToFont(run.style);
      const box = equationBox(run.style.equation, MATH_FONT_FAMILY, run.style.fontSizePx);
      const sentinelW = measureTextWidth(run.text, font);
      return { text: run.text, font, break: "never", extraWidth: box.width - sentinelW };
    }
    const item: RichInlineItem = { text: run.style.hidden ? "" : run.text, font: charStyleToFont(run.style) };
    if (!run.style.hidden && run.style.letterSpacingPx !== undefined) item.letterSpacing = innerSpacingPx(run.style);
    return item;
  });
}

const SPACE = /[ \t\n\f\r]/;
/** Whether the space between these two is beside a non-breaking one: Word doesn't end a line there either. */
const tied = (before: string | undefined, after: string | undefined): boolean => before === "\u00a0" || after === "\u00a0";
const DASH = /[-\u2010\u2012-\u2014\u200b]$/;
const NO_SPACES = /[\u0e00-\u0eff\u1000-\u109f\u1780-\u17ff]|\p{Extended_Pictographic}/u; // Thai, Lao, Burmese and Khmer, and emoji

/** Whether a line may end within a word, at a place where pretext allows it: as in Word only
 *  after a dash, and in scripts without spaces between words. */
function mayDivide(before: string, after: string): boolean {
  if (before.endsWith("\u2011") || after.startsWith("\u2011")) return false; // a non-breaking hyphen
  const near = before.slice(-2) + after.slice(0, 2);
  return DASH.test(before) || hasCjk(near) || NO_SPACES.test(near);
}

/** pretext takes every run for a text of its own, and may end a line after each: tell which
 *  of them go on in the word before. */
function joinedRuns(runs: Run[], items: RichInlineItem[]): boolean[] | undefined {
  const joined = items.map(() => false);
  let word = ""; // since the last space
  let last = ""; // the last character that isn't a space
  let spaced = false; // whether a space follows it
  let borders: { item: number; at: number }[] = [];
  const settle = (): void => {
    let ends: Set<number> | undefined; // where pretext would divide the word
    const divides = (at: number): boolean => {
      if (!mayDivide(word.slice(0, at), word.slice(at))) return false;
      let end = 0;
      ends ??= new Set(prepareWithSegments(word, items[0]!.font).segments.map((s) => (end += s.length)));
      return ends.has(at);
    };
    for (const { item, at } of borders) joined[item] = runs[item]!.style.footnoteRef !== undefined || !divides(at);
    borders = [];
  };
  items.forEach((it, item) => {
    const text = it.break === "never" ? "x" : it.text; // an equation is like a word
    if (text.length === 0) return;
    const first = text.search(/[^ ]/);
    joined[item] = (spaced || first > 0) && tied(last, text[first]);
    let end = text.length;
    while (end > 0 && text[end - 1] === " ") end--;
    if (end > 0) last = text[end - 1]!;
    spaced = end < text.length || (spaced && end === 0);
    if (word.length > 0 && !SPACE.test(text[0]!)) borders.push({ item, at: word.length });
    const parts = text.split(SPACE);
    word += parts[0]!;
    if (parts.length === 1) return;
    settle();
    word = parts.at(-1)!;
  });
  settle();
  return joined.includes(true) ? joined : undefined;
}

/** By font and pair of letters: how much closer kerning brings them with a space between them. */
const closer = new Map<string, Map<string, number>>();

/** pretext measures word by word, but Word kerns across the spaces as well, as the browser does when
 *  it draws a line: "never. All" is narrower than its words and its space. Not at the end of a line, where the space goes. */
function kernSpaces(items: RichInlineItem[], prepared: PreparedRichInline): void {
  for (const item of (prepared as unknown as Flow).items) {
    const { font } = items[item.sourceItemIndex]!;
    if (!font.includes(KERNED) || item.break === "never") continue;
    const { segments, kinds, widths } = item.prepared;
    let pairs = closer.get(font);
    if (!pairs) closer.set(font, (pairs = new Map()));
    for (let i = 1; i < kinds.length - 1; i++) {
      if (kinds[i] !== "space") continue;
      const pair = segments[i - 1]!.at(-1)! + " " + segments[i + 1]![0]!;
      let kern = pairs.get(pair);
      if (kern === undefined) {
        kern = measureTextWidth(pair, font) - [...pair].reduce((sum, c) => sum + measureTextWidth(c, font), 0);
        pairs.set(pair, (kern = Math.abs(kern) < 0.001 ? 0 : kern));
      }
      widths[i]! += kern;
      item.naturalWidth += kern;
    }
  }
}

/** What pretext has of the runs. Its types don't tell; the version is pinned (see /pretext-patch). */
interface Flow { items: { sourceItemIndex: number; gapBefore: number; break: string; naturalWidth: number; extraWidth: number; prepared: Measured }[] }
interface Measured {
  segments: string[];
  kinds: string[];
  widths: number[];
  lineEndFitAdvances: number[];
  lineEndPaintAdvances: number[];
  breakableFitAdvances: (number[] | null)[];
  letterSpacing: number;
  discretionaryHyphenWidth: number;
  tabStopAdvance: number;
}

/** Character scaling (w:w): make what pretext measured as wide as it is drawn, before it breaks
 *  lines. Letter spacing went in divided by the scale (innerSpacingPx), so it comes out as it was. */
function scaleWidths(runs: Run[], items: RichInlineItem[], prepared: PreparedRichInline): void {
  if (runs.every((r) => widthScale(r.style) === 1)) return;
  const scaleOf = (run: number): number => widthScale(runs[run]!.style);
  let previous = -1;
  for (const item of (prepared as unknown as Flow).items) {
    const own = item.sourceItemIndex;
    if (item.gapBefore > 0) {
      // The space before an item is the one of the run that it was typed in.
      let from = previous >= 0 && /[ \t\n\f\r]$/.test(items[previous]!.text) ? previous : own;
      if (from === own) {
        const blank = items.findIndex((it, i) => i > previous && i < own && SPACE.test(it.text));
        if (blank >= 0) from = blank;
      }
      item.gapBefore *= scaleOf(from);
    }
    previous = own;
    const scale = scaleOf(own);
    if (scale === 1 || item.break === "never") continue;
    const scaled = (w: number): number => w * scale;
    const m = item.prepared;
    item.naturalWidth *= scale;
    m.widths = m.widths.map(scaled);
    m.lineEndFitAdvances = m.lineEndFitAdvances.map(scaled);
    m.lineEndPaintAdvances = m.lineEndPaintAdvances.map(scaled);
    // pretext keeps these for the next text in the same font: don't change them in place.
    m.breakableFitAdvances = m.breakableFitAdvances.map((a) => a && a.map(scaled));
    m.letterSpacing *= scale;
    m.discretionaryHyphenWidth *= scale;
    m.tabStopAdvance *= scale;
  }
}

/** Whether a line that ends at `end` would divide a word that Word doesn't. */
export function dividesWord({ prepared, joined }: PreparedSegment, end: RichInlineCursor): boolean {
  const item = (prepared as unknown as Flow).items[end.itemIndex];
  if (!item) return false;
  const i = end.segmentIndex;
  if (i === 0) return joined?.[item.sourceItemIndex] ?? false;
  const { segments, kinds } = item.prepared;
  if (kinds[i - 1] === "space") return tied(segments[i - 2]?.at(-1), segments[i]?.[0]);
  return kinds[i - 1] === "text" && kinds[i] === "text" && !mayDivide(segments[i - 1]!, segments[i]!);
}

/** How wide the widest part is that no line may end in. */
export function longestWord(seg: PreparedSegment): number {
  let longest = 0;
  let word = 0;
  (seg.prepared as unknown as Flow).items.forEach(({ gapBefore, prepared, ...item }, itemIndex) => {
    const goesOn = (segmentIndex: number): boolean => dividesWord(seg, { itemIndex, segmentIndex, graphemeIndex: 0 });
    word = goesOn(0) ? word + gapBefore : 0;
    if (item.break === "never") word += item.naturalWidth + item.extraWidth;
    else {
      const { kinds, lineEndFitAdvances } = prepared;
      kinds.forEach((kind, i) => {
        if (i > 0 && kind !== "glue" && kinds[i - 1] !== "glue" && !goesOn(i)) word = 0;
        word += lineEndFitAdvances[i]!;
        longest = Math.max(longest, word);
      });
    }
    longest = Math.max(longest, word);
  });
  return longest;
}

/** End a run after two spaces and more, so that they are between two items of pretext. */
const splitAtSpaces = (runs: DisplayRun[]): DisplayRun[] =>
  runs.some((r) => /  (?=[^ ])/.test(r.text)) ? runs.flatMap((r) => r.text.split(/(?<=  )(?=[^ ])/).map((text) => ({ ...r, text }))) : runs;

/** pretext makes one space of several, and none at the start. In Word each has its room, but for
 *  those at the end of a line: widen the gaps between its items, and tell what is in them. */
function keepSpaces(runs: DisplayRun[], items: RichInlineItem[], prepared: PreparedRichInline): Pick<PreparedSegment, "lead" | "spaces" | "trail"> {
  const flow = new Map((prepared as unknown as Flow).items.map((it) => [it.sourceItemIndex, it]));
  const out: ReturnType<typeof keepSpaces> = {};
  let first = true;
  let before: Omit<Spaces, "width">[] = [];
  const add = (run: number, start: number, end: number): void => {
    if (end > start) before.push({ run, start, end });
  };
  const measured = (): Spaces[] => before.map((s) => {
    const { style } = runs[s.run]!;
    const width = measureTextWidth(" ", items[s.run]!.font) * widthScale(style) + (style.letterSpacingPx ?? 0);
    return { ...s, width: width * (s.end - s.start) };
  });
  items.forEach(({ text }, run) => {
    const start = text.search(/[^ ]/);
    if (start < 0) return add(run, 0, text.length);
    add(run, 0, start);
    const item = flow.get(run);
    if (item && first && before.length > 0) out.lead = measured();
    else if (item && before.reduce((n, s) => n + s.end - s.start, 0) > 1) {
      const spaces = measured();
      (out.spaces ??= new Map()).set(run, spaces);
      item.gapBefore = spaces.reduce((sum, s) => sum + s.width, 0);
    }
    if (item) first = false;
    before = [];
    let end = text.length;
    while (text[end - 1] === " ") end--;
    add(run, end, text.length);
  });
  if (before.length > 0) out.trail = measured();
  return out;
}

// ---------------------------------------------------------------------------
// Case transforms (w:caps / w:smallCaps). Both render letters UPPERCASED; the
// transform is applied to throwaway DISPLAY runs the layout measures and paints,
// never to the model. It is offset-transparent: the per-code-point uppercase only
// substitutes forms whose UTF-16 length is unchanged, so the concatenated text
// length — and therefore every downstream offset/itemIndex/cluster mapping — is
// preserved (mirrors scriptSplitRuns). The baked runs drop the caps/smallCaps
// flags so a second pass (e.g. tab pieces) is a clean no-op.

const r2 = (n: number): number => Math.round(n * 100) / 100;

// Small caps splits a run by reduced/full size; segment by GRAPHEME CLUSTER (not
// code point) so a combining mark stays attached to its base letter — otherwise a
// decomposed "ä" would split into a reduced "A" plus a full-size mark and the
// accent would mis-shape. Matches geometry.ts's cluster granularity.
const capsSegmenter = new Intl.Segmenter(undefined, { granularity: "grapheme" });

/** Length-preserving uppercase of ONE code point: the uppercased form only when it
 *  occupies the same number of UTF-16 units (keeps offsets 1:1); else the original
 *  (rare expanding cases like ß→SS, ﬀ ligatures stay as authored). */
function upperCp(cp: string): string {
  const up = cp.toUpperCase();
  return up.length === cp.length ? up : cp;
}

/** A lowercase letter small-caps should shrink — uppercasing changes it without
 *  changing its UTF-16 length. */
function isSmallCapped(cp: string): boolean {
  const up = cp.toUpperCase();
  return up.length === cp.length && up !== cp;
}

/** Bake w:caps / w:smallCaps into display runs. caps: uppercase every letter at full
 *  size. smallCaps (takes precedence): uppercase every letter, but split the
 *  originally-lowercase letters into reduced-size sub-runs so the painters draw them
 *  smaller with no small-caps-specific code. No-op when no run carries either flag. */
export function applyCaseTransforms(runs: Run[]): DisplayRun[] {
  let any = false;
  for (const r of runs) {
    if ((r.style.caps || r.style.smallCaps) && !r.style.equation) {
      any = true;
      break;
    }
  }
  if (!any) return runs;

  const out: DisplayRun[] = [];
  for (const run of runs) {
    const { caps, smallCaps } = run.style;
    if ((!caps && !smallCaps) || run.style.equation || run.text.length === 0) {
      out.push(run);
      continue;
    }
    const baseStyle: CharStyle = { ...run.style, caps: undefined, smallCaps: undefined };
    if (!smallCaps) {
      out.push({ text: [...run.text].map(upperCp).join(""), style: baseStyle });
      continue;
    }
    const reducedStyle: CharStyle = { ...baseStyle, fontSizePx: r2(run.style.fontSizePx * SMALL_CAPS_SCALE) };
    let buf = "";
    let bufReduced: boolean | null = null;
    const flush = (): void => {
      if (buf.length === 0) return;
      out.push(bufReduced ? { text: buf, style: reducedStyle, tall: baseStyle } : { text: buf, style: baseStyle });
      buf = "";
    };
    for (const { segment } of capsSegmenter.segment(run.text)) {
      // The cluster's BASE code point decides reduction (combining marks ride along).
      const base = String.fromCodePoint(segment.codePointAt(0)!);
      const reduced = isSmallCapped(base);
      if (bufReduced !== null && reduced !== bufReduced) flush();
      bufReduced = reduced;
      buf += reduced ? [...segment].map(upperCp).join("") : segment;
    }
    flush();
  }
  return out;
}

/** Prepare an arbitrary run list AND return the (case- + CJK-split) run list it was
 *  prepared from. Callers that map pretext itemIndex/offsets back to runs MUST use
 *  the returned `runs` (not the originals) — splitting changes the item count. */
export function prepareRunSegment(runs: Run[]): Omit<PreparedSegment, "startOffset"> {
  const split = splitAtSpaces(scriptSplitRuns(applyCaseTransforms(runs)));
  const items = toItems(split);
  const joined = joinedRuns(split, items);
  // A soft hyphen between two runs of a word doesn't divide it in Word, and isn't shown.
  items.forEach((it, i) => {
    if (joined?.[i + 1] && it.text.endsWith("\u00ad")) it.text = it.text.slice(0, -1);
  });
  const prepared = prepareRichInline(items);
  kernSpaces(items, prepared);
  scaleWidths(split, items, prepared);
  return { prepared, runs: split, ...(joined ? { joined } : {}), ...keepSpaces(split, items, prepared) };
}

/** Prepare an arbitrary run list (used for tab-stop pieces, which are laid out
 *  outside the per-paragraph segment cache). */
export function prepareRuns(runs: Run[]): PreparedRichInline {
  return prepareRunSegment(runs).prepared;
}

export class PrepareCache {
  private map = new Map<string, Entry>();

  get(p: Paragraph): PreparedSegment[] {
    const hit = this.map.get(p.id);
    if (hit && hit.revision === p.revision) return hit.segments;

    const segments: PreparedSegment[] = segmentRuns(p.runs).map((seg): PreparedSegment => {
      const shown = seg.runs.filter((r) => !r.style.hidden);
      if (shown.length > 0 && shown.every((r) => r.style.equation)) {
        const runs = seg.runs.map((r) => (r.style.equation ? { ...r, style: { ...r.style, equation: { ...r.style.equation, display: true } } } : r));
        return { ...seg, ...prepareRunSegment(runs), apart: true };
      }
      // Script-split for CJK fallback BEFORE prepare so item indices, fragment
      // styles, and offsets all derive from the same (split) run list.
      return { ...seg, ...prepareRunSegment(seg.runs) };
    });
    this.map.set(p.id, { revision: p.revision, segments });
    return segments;
  }

  evict(blockId: string): void {
    this.map.delete(blockId);
  }

  /** Drop every entry — used when the whole document is replaced (the importer
   *  re-mints block ids from i0, so a stale entry at the same id+revision would
   *  otherwise leak the previous document's prepared text into the new one). */
  clear(): void {
    this.map.clear();
  }

  /** Drop every entry whose id is NOT in `keep` (paragraphs no longer in the
   *  document). Called after a full layout to bound the cache to live blocks. */
  retainOnly(keep: ReadonlySet<string>): void {
    for (const id of this.map.keys()) if (!keep.has(id)) this.map.delete(id);
  }
}
