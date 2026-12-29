// Which face draws which characters. A face that lacks one leaves it to its stand-ins
// (fonts/clones.ts), as the browser does on screen with the same list.
//
// Used by both the measure context (fontkitContext.ts) and the PDF (paintBlock.ts,
// canvasToPdf.ts), so that text is painted where it was measured.

import { KERNED, standInsFor } from "../../fonts/clones";
import { likeSymbol } from "../../fonts/symbolFonts";
import { resolveFont, type ResolvedFont } from "./fontRegistry";

/** A contiguous run of text that is drawn with one face. */
export interface FaceSegment {
  text: string;
  face: ResolvedFont;
  /** The characters that no face has. `text` is the sign that stands for them. */
  missing?: string;
  /** How wide it is, in em, where that isn't what the face says. */
  em?: number;
}

/** Stands for what no face has. A glyph like others: pdfkit gives a face's own box a wrong width, which shifts the text after it. */
const SIGN = "\u25a1";

/** A character with its marks, and emoji that are joined into one. They need the same face. */
const CLUSTER = /(?:\p{RI}\p{RI}|.)[\p{M}\p{EMod}]*(?:\u200d.[\p{M}\p{EMod}]*)*/gsu;
/** Never drawn, even if the face has something for them: soft hyphens, selectors, marks for direction. */
const INVISIBLE = /[\p{Default_Ignorable_Code_Point}\p{Cc}]/u;
/** These too, but letters join by them. */
const JOINER = /[\u200c\u200d]/;
/** Drawn as a space by a canvas. */
const AS_SPACE = /^[\t-\r\u00a0\u2028\u2029]$/;
/** Spaces of a certain width, in em. A browser makes them itself for a face that lacks them. */
const SPACES: Record<string, number> = {
  "\u2000": 1 / 2, "\u2001": 1, "\u2002": 1 / 2, "\u2003": 1, "\u2004": 1 / 3, "\u2005": 1 / 4, "\u2006": 1 / 6, "\u2009": 1 / 5, "\u200a": 1 / 16, "\u205f": 4 / 18,
};

const has = (face: ResolvedFont, char: string): boolean => face.font.hasGlyphForCodePoint(char.codePointAt(0)!);
const emOf = ({ font }: ResolvedFont, text: string): number => font.layout(text).advanceWidth / font.unitsPerEm;

/** How wide a segment is. */
export const segmentWidth = (seg: FaceSegment, sizePx: number): number => (seg.em ?? emOf(seg.face, seg.text)) * sizePx;

function spaceIn(face: ResolvedFont, char: string): FaceSegment | undefined {
  if (has(face, char)) return undefined;
  if (AS_SPACE.test(char)) return { text: " ", face };
  const em = SPACES[char] ?? (char === "\u2007" ? emOf(face, "0") : char === "\u2008" ? emOf(face, ".") : char === "\u202f" ? emOf(face, " ") / 2 : undefined);
  return em === undefined ? undefined : { text: " ", face, em };
}

function facesFor(cluster: string, primary: ResolvedFont): FaceSegment[] {
  const like = primary.symbols && likeSymbol(primary.symbols, cluster);
  if (like) return facesFor(like, primary);
  const space = spaceIn(primary, cluster);
  if (space) return [space];
  const visible = [...cluster].filter((c) => !INVISIBLE.test(c));
  // A face may have the letter with its accents, without one of them, or only the parts.
  const parts = [...cluster.normalize("NFD")];
  const forms = [...([...cluster].length === 1 ? [cluster] : []), ...parts.map((_, i) => parts.slice(0, parts.length - i).join("").normalize("NFC") + parts.slice(parts.length - i).join(""))];
  const faces = [primary, ...standInsFor(primary.family).map((f) => resolveFont(f, primary.bold, primary.italic)).filter((f) => !f.substituted)];
  for (const face of faces) {
    for (const form of forms) {
      const chars = [...form].filter((c) => !INVISIBLE.test(c) || (JOINER.test(c) && has(face, c)));
      if (chars.every((c) => has(face, c))) return [{ text: chars.join(""), face }];
    }
  }
  if (visible.length > 1 && visible.some((c) => faces.some((f) => has(f, c)))) return visible.flatMap((c) => facesFor(c, primary));
  const face = faces.find((f) => has(f, SIGN)) ?? primary;
  return [{ text: SIGN, face, missing: cluster }];
}

/** By face and pair of letters: whether kerning changes the room of a space between them. */
const kernedAt = new WeakMap<ResolvedFont["font"], Map<string, boolean>>();

/** Divide a segment after every space that kerning makes narrower or wider: pdfkit sets word by word,
 *  and would put the next word where it stands without. */
export function dividedAtKerns(seg: FaceSegment): FaceSegment[] {
  const { text, face } = seg;
  if (seg.em !== undefined || seg.missing || !face.file.endsWith(KERNED) || !text.includes(" ")) return [seg];
  let pairs = kernedAt.get(face.font);
  if (!pairs) kernedAt.set(face.font, (pairs = new Map()));
  const out: FaceSegment[] = [];
  let start = 0;
  for (let at = text.indexOf(" "); at > 0 && at < text.length - 1; at = text.indexOf(" ", at + 1)) {
    const pair = text.slice(at - 1, at + 2);
    let kerned = pairs.get(pair);
    if (kerned === undefined) pairs.set(pair, (kerned = Math.abs(emOf(face, pair) - [...pair].reduce((sum, c) => sum + emOf(face, c), 0)) > 1e-4));
    if (!kerned) continue;
    const next = text[at + 1]!;
    out.push({ text: text.slice(start, at + 1), face, em: emOf(face, text.slice(start, at + 2)) - emOf(face, next) });
    start = at + 1;
  }
  return start === 0 ? [seg] : [...out, { text: text.slice(start), face }];
}

/** By face, so that those of custom fonts go with them. */
const known = new WeakMap<ResolvedFont["font"], Map<string, FaceSegment[]>>();

/** Split text into segments of one face each. ASCII is in all faces. */
export function segmentByFace(text: string, primary: ResolvedFont): FaceSegment[] {
  if (text.length === 0) return [];
  if (/^[ -~]*$/.test(text)) return [{ text, face: primary }];

  let cache = known.get(primary.font);
  if (!cache) known.set(primary.font, (cache = new Map()));
  const segs: FaceSegment[] = [];
  for (const [cluster] of text.matchAll(CLUSTER)) {
    const key = `${primary.symbols ?? ""}|${primary.family}|${primary.bold}|${primary.italic}|${cluster}`;
    let found = cache.get(key);
    if (!found) cache.set(key, (found = facesFor(cluster, primary)));
    for (const seg of found) {
      const last = segs[segs.length - 1];
      if (last && !last.missing && !seg.missing && last.em === undefined && seg.em === undefined && last.face.file === seg.face.file) last.text += seg.text;
      else if (seg.text) segs.push({ ...seg });
    }
  }
  return segs;
}
