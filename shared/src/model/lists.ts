// List definitions — a direct mirror of OOXML numbering.xml abstractNum levels,
// so the docx importer can feed Document.lists losslessly (id space = numId).
// A marker lives in the hanging indent and doesn't affect line breaking, unless it
// has no room there: then the first line goes on behind it.

import type { CharStyle, PageNumFmt, ParaStyle, TabStop } from "./document";

export type ListNumberFormat =
  | "bullet"
  | "decimal"
  | "lowerLetter"
  | "upperLetter"
  | "lowerRoman"
  | "upperRoman";

export interface ListLevel {
  format: ListNumberFormat;
  /** Marker pattern; %N is the counter of level N-1, formatted per THAT level
   *  (OOXML §17.9.11 semantics). E.g. "%1." or "%1.%2.%3". Ignored for bullets. */
  text: string;
  bulletChar?: string;
  /** Text indent for paragraphs at this level (added to ParaStyle.indentLeftPx). */
  indentLeftPx: number;
  /** The number hangs this far left of the text's other lines, and the first line starts where they do. Where the
   *  number is longer, or has no tab after it (`numberSuffix`), the first line goes on behind it, and a negative value
   *  starts it further in. */
  hangingPx: number;
  start: number;
  markerStyle?: Partial<CharStyle>;
  /** Properties from a Word file that the model doesn't know (see carried.ts). */
  carried?: import("./carried").Carried;
}

/** What stands between a level's number and the text (w:suff): a tab to where the text is, which is usual, a space, or nothing. */
export function numberSuffix({ carried }: ListLevel): "tab" | "space" | "nothing" {
  const said = /w:val="(space|nothing)"/.exec(carried?.["w:suff"] ?? "")?.[1];
  return (said as "space" | "nothing" | undefined) ?? "tab";
}

/** The tab stops that a level of a Word file brings, by their place from the margin. */
export function numberStops({ carried }: ListLevel): TabStop[] {
  const tabs = [...(carried?.["w:pPr"] ?? "").matchAll(/<w:tab ([^>]*)>/g)].map(([, said]) => ({ kind: /w:val="(\w+)"/.exec(said!)?.[1], pos: Number(/w:pos="(-?\d+)"/.exec(said!)?.[1]) }));
  return tabs.flatMap(({ kind, pos }) => (kind === "clear" || !Number.isFinite(pos) ? [] : [{ posPx: pos / 15, align: kind === "center" || kind === "right" || kind === "decimal" ? kind : "left", leader: "none" }]));
}

export interface ListDefinition {
  id: string;
  levels: ListLevel[]; // up to 9 (levels 0..8)
  /** Properties from a Word file that the model doesn't know (see carried.ts). */
  carried?: import("./carried").Carried;
}

// ---------------------------------------------------------------------------
// Limits. A document may come from anywhere and say anything, so what it says is held to
// what a list can have where it is used: a number costs no more for being large.

/** The highest number that Word lets one choose. Above it, all are written in digits. */
export const MAX_LIST_NUMBER = 32767;
/** The longest marker, and pattern of one. */
const MAX_MARKER = 255;

const startOf = (lvl: ListLevel | undefined): number => (Number.isFinite(lvl?.start) ? lvl!.start : 1);

/** The pattern of a level's marker ("%1.%2"). */
export const markerPattern = (lvl: ListLevel | undefined): string => (typeof lvl?.text === "string" ? lvl.text.slice(0, MAX_MARKER) : "");

/** A paragraph's place in its list. */
export interface CountedItem {
  def: ListDefinition;
  level: number;
  /** The level's definition: that of the last one if the list has fewer. */
  own: ListLevel;
  /** The numbers of this level and those above it. Changed by the next item. */
  numbers: number[];
}

/** Count a paragraph, for one who goes through a document in reading order and keeps
 *  `counters` by list. Undefined if it is in no list that there is. */
export function countListItem(counters: Map<string, number[]>, lists: Record<string, ListDefinition> | undefined, ref: ParaStyle["list"]): CountedItem | undefined {
  const def = ref ? lists?.[ref.listId] : undefined;
  if (!ref || !Array.isArray(def?.levels)) return undefined;
  const level = Number.isFinite(ref.level) ? Math.min(LIST_LEVELS - 1, Math.max(0, Math.trunc(ref.level))) : 0;
  const own = def.levels[Math.min(level, def.levels.length - 1)];
  if (!own) return undefined;
  const numbers = counters.get(ref.listId) ?? [];
  numbers[level] = (numbers[level] ?? startOf(own) - 1) + 1;
  numbers.length = level + 1; // counting a level starts all deeper ones again
  counters.set(ref.listId, numbers);
  return { def, level, own, numbers };
}

// ---------------------------------------------------------------------------
// Number formatting

const ROMAN: [number, string][] = [
  [1000, "m"], [900, "cm"], [500, "d"], [400, "cd"], [100, "c"], [90, "xc"],
  [50, "l"], [40, "xl"], [10, "x"], [9, "ix"], [5, "v"], [4, "iv"], [1, "i"],
];

function toRoman(n: number): string {
  let out = "";
  let v = Math.max(1, n);
  for (const [value, sym] of ROMAN) {
    while (v >= value) {
      out += sym;
      v -= value;
    }
  }
  return out;
}

function toLetter(n: number): string {
  // 1->a .. 26->z, 27->aa (Word repeats: 27 is actually "aa")
  let out = "";
  let v = Math.max(1, n);
  while (v > 0) {
    v -= 1;
    out = String.fromCharCode(97 + (v % 26)) + out;
    v = Math.floor(v / 26);
  }
  return out;
}

export function formatListNumber(n: number, format: ListNumberFormat): string {
  if (!(n <= MAX_LIST_NUMBER)) return format === "bullet" ? "" : String(n);
  switch (format) {
    case "decimal": return String(n);
    case "lowerLetter": return toLetter(n);
    case "upperLetter": return toLetter(n).toUpperCase();
    case "lowerRoman": return toRoman(n);
    case "upperRoman": return toRoman(n).toUpperCase();
    case "bullet": return "";
  }
}

/** What the formats of page numbers are called in lists (and in a Word file). */
export const PAGE_NUMBER_FORMATS: Record<PageNumFmt, ListNumberFormat> = { arabic: "decimal", roman: "lowerRoman", Roman: "upperRoman", alpha: "lowerLetter", Alpha: "upperLetter" };

/** A page number as it is shown: "3", "iii", "C". */
export const pageNumberText = (n: number, format: PageNumFmt = "arabic"): string => formatListNumber(n, PAGE_NUMBER_FORMATS[format]);

/** Render a level's marker from the counter stack (counters[k] = level k's value). */
export function markerText(def: ListDefinition, level: number, counters: number[]): string {
  const lvl = def.levels[Math.min(level, def.levels.length - 1)];
  if (!lvl) return "";
  if (lvl.format === "bullet") return typeof lvl.bulletChar === "string" ? lvl.bulletChar.slice(0, MAX_MARKER) : DEFAULT_BULLET;
  return markerPattern(lvl).replace(/%(\d)/g, (_, d: string) => {
    const k = Number(d) - 1;
    const refLevel = def.levels[Math.min(k, def.levels.length - 1)];
    return formatListNumber(counters[k] ?? startOf(refLevel), refLevel?.format ?? "decimal");
  }).slice(0, MAX_MARKER);
}

// ---------------------------------------------------------------------------
// Default definitions (what the toolbar buttons create)

export const DEFAULT_BULLET_LIST_ID = "bullets";
export const DEFAULT_NUMBER_LIST_ID = "numbers";
export const DEFAULT_MULTILEVEL_LIST_ID = "multilevel";

/** OOXML abstractNum holds up to 9 levels (0..8). */
const LIST_LEVELS = 9;
/** Per-level text indent + step (px): level i sits at LIST_INDENT_STEP_PX*(i+1). */
const LIST_INDENT_STEP_PX = 24;
/** How far the marker hangs left of the text origin, per list kind. */
const BULLET_HANGING_PX = 18;
const NUMBER_HANGING_PX = 22;

const DEFAULT_BULLET = "•";
const BULLETS = [DEFAULT_BULLET, "◦", "▪"];
const NUMBER_FORMATS: ListNumberFormat[] = ["decimal", "lowerLetter", "lowerRoman"];

export const levelIndentPx = (i: number): number => LIST_INDENT_STEP_PX * (i + 1);

export function defaultListDefinition(kind: "bullet" | "decimal"): ListDefinition {
  const levels: ListLevel[] = [];
  for (let i = 0; i < LIST_LEVELS; i++) {
    if (kind === "bullet") {
      levels.push({
        format: "bullet",
        text: "",
        bulletChar: BULLETS[i % BULLETS.length]!,
        indentLeftPx: levelIndentPx(i),
        hangingPx: BULLET_HANGING_PX,
        start: 1,
      });
    } else {
      levels.push({
        format: NUMBER_FORMATS[i % NUMBER_FORMATS.length]!,
        text: `%${i + 1}.`,
        indentLeftPx: levelIndentPx(i),
        hangingPx: NUMBER_HANGING_PX,
        start: 1,
      });
    }
  }
  return { id: kind === "bullet" ? DEFAULT_BULLET_LIST_ID : DEFAULT_NUMBER_LIST_ID, levels };
}

/** A single-glyph bullet list (every level uses `char`) — what the bullet
 *  style picker applies. */
export function bulletListDefinition(id: string, char: string): ListDefinition {
  const levels: ListLevel[] = [];
  for (let i = 0; i < LIST_LEVELS; i++) {
    levels.push({ format: "bullet", text: "", bulletChar: char, indentLeftPx: levelIndentPx(i), hangingPx: BULLET_HANGING_PX, start: 1 });
  }
  return { id, levels };
}

/** A single-format numbered list (every level uses `format`), with `suffix`
 *  after each counter ("." or ")") — what the number style picker applies. */
export function numberListDefinition(id: string, format: ListNumberFormat, suffix: string): ListDefinition {
  const levels: ListLevel[] = [];
  for (let i = 0; i < LIST_LEVELS; i++) {
    levels.push({ format, text: `%${i + 1}${suffix}`, indentLeftPx: levelIndentPx(i), hangingPx: NUMBER_HANGING_PX, start: 1 });
  }
  return { id, levels };
}

/** Legal-style multilevel list: every level is decimal and its marker compounds
 *  all ancestors — level 0 "1.", level 1 "1.1.", level 2 "1.1.1.", … (Word's
 *  default Multilevel List). Tab/Shift+Tab walk the levels. */
export function multilevelListDefinition(): ListDefinition {
  const levels: ListLevel[] = [];
  for (let i = 0; i < LIST_LEVELS; i++) {
    const text = Array.from({ length: i + 1 }, (_, k) => `%${k + 1}`).join(".") + ".";
    levels.push({
      format: "decimal",
      text, // "%1.", "%1.%2.", "%1.%2.%3.", …
      indentLeftPx: levelIndentPx(i),
      hangingPx: LIST_INDENT_STEP_PX + i * 8, // compound markers widen with depth
      start: 1,
    });
  }
  return { id: DEFAULT_MULTILEVEL_LIST_ID, levels };
}
