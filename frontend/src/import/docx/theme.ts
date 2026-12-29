// theme1.xml → font scheme + color scheme. Styles and direct formatting can
// reference these indirectly (w:asciiTheme="minorHAnsi", w:themeColor="accent1");
// the StyleResolver translates the references using this data.

import { DRAWING, xmlOf } from "./carry";
import { attr, children, el, els, numAttr, parseXml, rootEl, type XmlNode } from "./xml";

export interface Theme {
  /** a:majorFont a:latin typeface — headings ("majorHAnsi" etc.). */
  majorLatin?: string;
  /** a:minorFont a:latin typeface — body text ("minorHAnsi" etc.). */
  minorLatin?: string;
  /** See fontSchemeId. */
  fontSchemeId?: string;
  /** a:majorFont a:ea typeface — East-Asian headings ("majorEastAsia"). */
  majorEastAsia?: string;
  /** a:minorFont a:ea typeface — East-Asian body ("minorEastAsia"). */
  minorEastAsia?: string;
  /** a:majorFont a:cs typeface — complex-script headings ("majorBidi"). */
  majorComplexScript?: string;
  /** a:minorFont a:cs typeface — complex-script body ("minorBidi"). */
  minorComplexScript?: string;
  /** Scheme color slot → hex (no '#'), e.g. "accent1" → "4472C4". */
  colors: Map<string, string>;
  /** How wide the lines are that a shape can refer to (a:lnRef), in EMU. */
  lineWidths?: number[];
}

export const EMPTY_THEME: Theme = { colors: new Map() };

/** w:themeColor names → clrScheme element names. text/background map onto
 *  dk/lt (the standard clrMap; we assume Word's default mapping). */
const THEME_COLOR_ALIASES: Record<string, string> = {
  dark1: "dk1",
  light1: "lt1",
  dark2: "dk2",
  light2: "lt2",
  text1: "dk1",
  background1: "lt1",
  text2: "dk2",
  background2: "lt2",
  hyperlink: "hlink",
  followedHyperlink: "folHlink",
};

export function themeColor(theme: Theme, name: string): string | undefined {
  return theme.colors.get(THEME_COLOR_ALIASES[name] ?? name);
}

export function themeFont(theme: Theme, slot: string): string | undefined {
  // Slots: major/minor × {HAnsi|Ascii → latin, EastAsia → a:ea, Bidi → a:cs}.
  const major = slot.startsWith("major");
  if (!major && !slot.startsWith("minor")) return undefined;
  if (slot.endsWith("EastAsia")) return major ? theme.majorEastAsia : theme.minorEastAsia;
  if (slot.endsWith("Bidi")) return major ? theme.majorComplexScript : theme.minorComplexScript;
  return major ? theme.majorLatin : theme.minorLatin;
}

/** Apply OOXML w:themeTint / w:themeShade to a base sRGB hex (no '#'). themeTint
 *  lightens the color toward white, themeShade darkens it toward black; each is a
 *  hex byte ("00".."FF") read as a fraction = value/255 and applied per RGB
 *  channel — the linear interpretation Word uses for w:color tints/shades. At most
 *  one applies (Word never emits both). Returns hex without '#'; unparseable input
 *  is returned unchanged. */
export function applyTintShade(hex: string, tint?: string, shade?: string): string {
  const rgb = parseHex(hex);
  if (!rgb) return hex;
  let [r, g, b] = rgb;
  const tintF = parseByteFraction(tint);
  const shadeF = parseByteFraction(shade);
  if (tintF !== undefined) {
    const lift = (c: number): number => Math.round(c * tintF + 255 * (1 - tintF));
    [r, g, b] = [lift(r), lift(g), lift(b)];
  } else if (shadeF !== undefined) {
    [r, g, b] = [Math.round(r * shadeF), Math.round(g * shadeF), Math.round(b * shadeF)];
  }
  return toHexByte(r) + toHexByte(g) + toHexByte(b);
}

/** The names of DrawingML that are common in a:prstClr. */
const PRESET_COLORS: Record<string, string> = {
  black: "000000", white: "FFFFFF", red: "FF0000", green: "008000", blue: "0000FF", yellow: "FFFF00", cyan: "00FFFF", aqua: "00FFFF", magenta: "FF00FF", fuchsia: "FF00FF", lime: "00FF00",
  gray: "808080", grey: "808080", dkGray: "A9A9A9", dkGrey: "A9A9A9", darkGray: "A9A9A9", darkGrey: "A9A9A9", ltGray: "D3D3D3", ltGrey: "D3D3D3", lightGray: "D3D3D3", lightGrey: "D3D3D3", dimGray: "696969",
  silver: "C0C0C0", navy: "000080", maroon: "800000", olive: "808000", purple: "800080", teal: "008080", orange: "FFA500", gold: "FFD700", brown: "A52A2A", pink: "FFC0CB",
  dkRed: "8B0000", darkRed: "8B0000", dkGreen: "006400", darkGreen: "006400", dkBlue: "00008B", darkBlue: "00008B", ltBlue: "ADD8E6", lightBlue: "ADD8E6", ltGreen: "90EE90", lightGreen: "90EE90",
};
/** What a color of a shape is mapped to where the document says nothing else (w:clrSchemeMapping). */
const MAPPED: Record<string, string> = { tx1: "dk1", bg1: "lt1", tx2: "dk2", bg2: "lt2" };

/** A DrawingML color (the child of `parent`: a:srgbClr, a:schemeClr, …) as "#rrggbb", with what makes
 *  it lighter or darker. Undefined for one that isn't known here. */
export function drawingColor(parent: XmlNode | undefined, theme: Theme): string | undefined {
  const node = parent && children(parent).find((c) => /^a:(?:srgb|scheme|prst|sys)Clr$/.test(c.tagName));
  if (!node) return undefined;
  const said = attr(node, "val") ?? "";
  const own = (from: Record<string, string>): string | undefined => (Object.hasOwn(from, said) ? from[said] : undefined);
  const base = node.tagName === "a:srgbClr" ? said : node.tagName === "a:schemeClr" ? theme.colors.get(own(MAPPED) ?? said) : node.tagName === "a:prstClr" ? own(PRESET_COLORS) : attr(node, "lastClr");
  let rgb = parseHex(base ?? "");
  if (!rgb) return undefined;
  for (const change of children(node)) {
    const by = (numAttr(change, "val") ?? 100_000) / 100_000;
    if (change.tagName === "a:lumMod") rgb = withLightness(rgb, (l) => l * by);
    else if (change.tagName === "a:lumOff") rgb = withLightness(rgb, (l) => l + by);
    else if (change.tagName === "a:shade") rgb = inLight(rgb, (c) => c * by);
    else if (change.tagName === "a:tint") rgb = inLight(rgb, (c) => c * by + 1 - by);
  }
  return `#${rgb.map((c) => toHexByte(Math.round(c))).join("")}`;
}

/** A gradient: the color between those it goes through, and itself with its colors as numbers, as
 *  every color of a shape is written. */
export function gradientFill(node: XmlNode, theme: Theme): { color: string; gradient?: string } | undefined {
  const stops = children(el(node, "a:gsLst") ?? node).filter((c) => c.tagName === "a:gs");
  const colors = stops.map((s) => drawingColor(s, theme));
  const known = colors.flatMap((c) => parseHex(c?.slice(1) ?? "") ?? []);
  if (known.length === 0) return undefined;
  const mean = [0, 1, 2].map((i) => known.filter((_, k) => k % 3 === i).reduce((sum, v) => sum + v, 0) / (known.length / 3));
  const color = `#${mean.map((c) => toHexByte(Math.round(c))).join("")}`;
  if (stops.length < 2 || colors.includes(undefined)) return { color };
  const list = stops.map((s, i): XmlNode => {
    const clear = children(s).flatMap((c) => children(c).filter((x) => x.tagName === "a:alpha"));
    return { ...s, children: [{ tagName: "a:srgbClr", attributes: { val: colors[i]!.slice(1) }, children: clear }] };
  });
  const gradient = xmlOf({ ...node, children: node.children.map((c) => (typeof c !== "string" && (c as XmlNode).tagName === "a:gsLst" ? { ...(c as XmlNode), children: list } : c)) }, DRAWING);
  return gradient === undefined ? { color } : { color, gradient };
}

type Rgb = [number, number, number];

/** The same hue, as light as `change` says. */
function withLightness([r, g, b]: Rgb, change: (lightness: number) => number): Rgb {
  const [max, min] = [Math.max(r, g, b) / 255, Math.min(r, g, b) / 255];
  const was = (max + min) / 2;
  const now = Math.max(0, Math.min(1, change(was)));
  // How far the channels are from the middle goes with how far that is from black and white.
  const room = (l: number): number => 1 - Math.abs(2 * l - 1);
  const by = room(was) > 0 ? room(now) / room(was) : 0;
  return [r, g, b].map((c) => (now + (c / 255 - was) * by) * 255) as Rgb;
}

/** Shades and tints are of the light itself, not of the numbers that stand for it. */
const inLight = (rgb: Rgb, change: (light: number) => number): Rgb =>
  rgb.map((c) => {
    const v = c / 255;
    const light = Math.max(0, Math.min(1, change(v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4)));
    return (light <= 0.0031308 ? light * 12.92 : 1.055 * light ** (1 / 2.4) - 0.055) * 255;
  }) as Rgb;

function parseHex(hex: string): [number, number, number] | undefined {
  if (!/^[0-9a-fA-F]{6}$/.test(hex)) return undefined;
  return [parseInt(hex.slice(0, 2), 16), parseInt(hex.slice(2, 4), 16), parseInt(hex.slice(4, 6), 16)];
}

/** A hex byte ("00".."FF") as a 0..1 fraction, or undefined if absent/invalid. */
function parseByteFraction(v: string | undefined): number | undefined {
  if (!v || !/^[0-9a-fA-F]{1,2}$/.test(v)) return undefined;
  return parseInt(v, 16) / 255;
}

const toHexByte = (c: number): string => Math.max(0, Math.min(255, c)).toString(16).padStart(2, "0");

/** Which fonts a theme names, as one word: a reference to a theme font means the same font only in a
 *  document whose theme says the same. All of the scheme counts: Japanese ones name theirs by script. */
export function fontSchemeId(xmlText: string): string {
  return hashOf(/<a:fontScheme[^]*?<\/a:fontScheme>/.exec(xmlText)?.[0] ?? "");
}
/** A short word that is another for another text. */
export function hashOf(text: string): string {
  let hash = 2166136261;
  for (let i = 0; i < text.length; i++) hash = Math.imul(hash ^ text.charCodeAt(i), 16777619);
  return (hash >>> 0).toString(36);
}

export function parseThemeXml(xmlText: string): Theme {
  const theme: Theme = { colors: new Map(), fontSchemeId: fontSchemeId(xmlText) };
  const root = rootEl(parseXml(xmlText, "theme"), "a:theme");
  const elements = root && el(root, "a:themeElements");
  if (!elements) return theme;

  const fontScheme = el(elements, "a:fontScheme");
  if (fontScheme) {
    const major = el(fontScheme, "a:majorFont");
    const minor = el(fontScheme, "a:minorFont");
    const assign = (font: XmlNode | undefined, latin: keyof Theme, ea: keyof Theme, cs: keyof Theme): void => {
      if (!font) return;
      const set = (tag: string, key: keyof Theme): void => {
        const face = typeface(el(font, tag));
        if (face) (theme as Record<keyof Theme, unknown>)[key] = face;
      };
      set("a:latin", latin);
      set("a:ea", ea);
      set("a:cs", cs);
    };
    assign(major, "majorLatin", "majorEastAsia", "majorComplexScript");
    assign(minor, "minorLatin", "minorEastAsia", "minorComplexScript");
  }

  const lines = el(elements, "a:fmtScheme") && el(el(elements, "a:fmtScheme")!, "a:lnStyleLst");
  if (lines) theme.lineWidths = els(lines, "a:ln").map((ln) => numAttr(ln, "w") ?? 9525);

  const clrScheme = el(elements, "a:clrScheme");
  if (clrScheme) {
    for (const slot of children(clrScheme)) {
      const name = slot.tagName.replace(/^a:/, "");
      const srgb = el(slot, "a:srgbClr");
      const sys = el(slot, "a:sysClr");
      const hex = (srgb && attr(srgb, "val")) ?? (sys && attr(sys, "lastClr"));
      if (hex) theme.colors.set(name, hex);
    }
  }
  return theme;
}

/** A font-scheme face element's typeface attribute (empty typeface="" → undefined). */
function typeface(face: XmlNode | undefined): string | undefined {
  const t = face && attr(face, "typeface");
  return t || undefined;
}
