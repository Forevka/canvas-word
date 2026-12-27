// How high Word makes a line of a font, in parts of its size: what is above the baseline and
// what is below it. That goes by the font that the document names, not by the one it is drawn
// with here: Verdana is higher than Arimo, which stands in for it.
//
// The numbers are the fonts' own, as Windows gives them: usWinAscent and usWinDescent, with
// what hhea's lineGap leaves over on top; the typo ones where the font asks for those (Aptos).
// Checked against the lines of documents that Word printed.

import { customMetrics } from "./customRegistry";

export interface NaturalHeight {
  ascent: number;
  descent: number;
}

const HEIGHTS: Record<string, readonly [ascent: number, descent: number]> = {
  "aptos": [0.939, 0.2817],
  "aptos display": [0.939, 0.2817],
  "arial": [0.938, 0.2119],
  "arial black": [1.1006, 0.3096],
  "arial narrow": [0.937, 0.2104],
  "bahnschrift": [0.9941, 0.2061],
  "book antiqua": [0.9604, 0.2822],
  "bookman old style": [0.9429, 0.231],
  "calibri": [0.9521, 0.2686],
  "calibri light": [0.9521, 0.2686],
  "calisto mt": [0.9248, 0.2295],
  "cambria": [0.9502, 0.2222],
  "candara": [0.9521, 0.2686],
  "cascadia code": [0.9277, 0.2344],
  "cascadia mono": [0.9277, 0.2344],
  "century": [0.9863, 0.2158],
  "century gothic": [1.0059, 0.2202],
  "century schoolbook": [0.9858, 0.2158],
  "comic sans ms": [1.1021, 0.2915],
  "consolas": [0.9199, 0.251],
  "constantia": [0.9521, 0.2686],
  "corbel": [0.9521, 0.2686],
  "courier new": [0.8325, 0.3003],
  "ebrima": [1.1069, 0.251],
  "franklin gothic medium": [0.9165, 0.2173],
  "gabriola": [1.3835, 0.3164],
  "garamond": [0.8618, 0.2632],
  "georgia": [0.917, 0.2192],
  "gill sans mt": [0.9292, 0.2305],
  "impact": [1.0088, 0.2109],
  "leelawadee ui": [1.0791, 0.251],
  "lucida console": [0.7891, 0.2109],
  "lucida sans": [0.9681, 0.2109], // as measured in Word: the font itself says less
  "lucida sans unicode": [1.0967, 0.4399],
  "microsoft sans serif": [0.9219, 0.21],
  "nirmala ui": [1.0791, 0.251],
  "palatino linotype": [1.0498, 0.2993],
  "roboto": [0.9502, 0.25],
  "rockwell": [0.9458, 0.2285],
  "segoe print": [1.27, 0.4951],
  "segoe script": [1.0889, 0.4951],
  "segoe ui": [1.0791, 0.251],
  "segoe ui light": [1.0791, 0.251],
  "segoe ui semibold": [1.0791, 0.251],
  "segoe ui symbol": [1.0791, 0.251],
  "sitka text": [1.0071, 0.2431],
  "sylfaen": [1.0068, 0.3101],
  "symbol": [1.0054, 0.2197],
  "tahoma": [1.0005, 0.2065],
  "times new roman": [0.9336, 0.2163],
  "trebuchet ms": [0.939, 0.2222],
  "tw cen mt": [0.856, 0.2329],
  "verdana": [1.0054, 0.21],
  "webdings": [0.7998, 0.2002],
  "wingdings": [0.8989, 0.2109],
};

/** Word adds 0.3 of the height to the East Asian fonts, half of it above and half below. It is
 *  in these numbers. */
const EAST_ASIAN: typeof HEIGHTS = {
  "simsun": [1.009, 0.291],
  "malgun gothic": [1.2879, 0.4412],
  "microsoft jhenghei": [1.2752, 0.4539],
  "microsoft yahei": [1.2561, 0.4597],
  "yu gothic": [1.178, 0.495],
  "yu mincho": [1.1882, 0.4851],
};
for (const same of ["nsimsun", "simhei", "kaiti", "fangsong", "ms gothic", "ms pgothic", "ms mincho", "ms pmincho"]) {
  EAST_ASIAN[same] = EAST_ASIAN.simsun!;
}

/** Other names for the same height: the fonts that ours stand in for, and generic families. */
const SAME_AS: Record<string, string> = {
  "carlito": "calibri",
  "caladea": "cambria",
  "gelasio": "georgia",
  "arimo": "arial",
  "helvetica": "arial",
  "helvetica neue": "arial",
  "liberation sans": "arial",
  "sans-serif": "arial",
  "timesnewroman": "times new roman",
  "times": "times new roman",
  "liberation serif": "times new roman",
  "serif": "times new roman",
  "cousine": "courier new",
  "courier": "courier new",
  "liberation mono": "courier new",
  "monospace": "courier new",
};

/** Fonts without Cyrillic letters: Word takes those from Calibri. */
const NO_CYRILLIC = new Set(["calisto mt", "gill sans mt", "lucida sans", "rockwell", "tw cen mt"]);
const CYRILLIC = /[\u0400-\u052f]/;

/** For East Asian text whose font isn't an East Asian one. */
export const EAST_ASIAN_FAMILY = "SimSun";

const keyOf = (family: string): string => {
  const key = family.trim().toLowerCase().replace(/^["']|["']$/g, "");
  return key in Object.prototype ? "" : key; // "constructor" would find something in the tables
};

export const isEastAsianFamily = (family: string): boolean => EAST_ASIAN[keyOf(family)] !== undefined;

/** The height of a font by its name in the document, for a text in it. For one that isn't known
 *  here it is Calibri's, which Word takes for most of the fonts that it doesn't have. */
export function naturalHeight(family: string, text = ""): NaturalHeight {
  const custom = customMetrics(family);
  if (custom) return custom;
  const key = keyOf(family);
  const [ascent, descent] = EAST_ASIAN[key] ?? HEIGHTS[SAME_AS[key] ?? key] ?? HEIGHTS.calibri!;
  if (NO_CYRILLIC.has(key) && CYRILLIC.test(text)) {
    const other = HEIGHTS.calibri!;
    return { ascent: Math.max(ascent, other[0]), descent: Math.max(descent, other[1]) };
  }
  return { ascent, descent };
}

/** A font that somebody chose for East Asian text, as far as its name says: one we know, one named in
 *  such letters (Word writes "\uff2d\uff33 \uff30\u660e\u671d" for MS PMincho), or of a common family. */
export const namesEastAsianFont = (family: string): boolean =>
  isEastAsianFamily(family) || /[\u1100-\u11ff\u3040-\u9fff\uac00-\ud7af\uff00-\uffef]|mincho|meiryo|hiragino|mingliu|dengxian|batang|gulim|dotum|gungsuh/i.test(family);
