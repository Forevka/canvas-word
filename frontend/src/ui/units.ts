// Length unit conversion for the Page Layout dialog. The model is native CSS px
// at 96 dpi everywhere; these helpers convert ONLY at the input boundary so the
// user can type inches or centimetres. 1 in = 96 px; 1 cm = 96/2.54 px.

import { readPref, writePref } from "./prefs";

export type LengthUnit = "in" | "cm";
const UNITS = ["in", "cm"] as const;
const UNIT_PREF = "cw:pref:units";

/** Centimetres, unless the person's country measures paper in inches. */
export function unitOfLocale(locale: string): LengthUnit {
  try {
    return ["US", "LR", "MM"].includes(new Intl.Locale(locale).maximize().region ?? "") ? "in" : "cm";
  } catch {
    return "cm";
  }
}
/** What the person chose, or else what their country uses. */
export const lengthUnit = (): LengthUnit => readPref(UNIT_PREF, UNITS) ?? unitOfLocale(typeof navigator === "undefined" ? "en-US" : navigator.language);
export const setLengthUnit = (u: LengthUnit): void => writePref(UNIT_PREF, u);

/** A typed length in px: "2.5", "2,5 cm", "25 mm", "1in" or 1". Without a unit it is in `unit`. */
export function parseLength(typed: string, unit: LengthUnit): number | undefined {
  const m = /^\s*(-?(?:\d+(?:[.,]\d*)?|[.,]\d+))\s*(cm|mm|in|inch(?:es)?|"|\u201d|\u2033)?\s*$/i.exec(typed);
  if (!m) return undefined;
  const v = Number(m[1]!.replace(",", "."));
  const written = m[2]?.toLowerCase();
  if (written === "mm") return cmToPx(v / 10);
  return unitToPx(v, written === undefined ? unit : written === "cm" ? "cm" : "in");
}

const CM_PER_IN = 2.54;

export const inToPx = (inch: number): number => inch * 96;
export const pxToIn = (px: number): number => px / 96;
export const cmToPx = (cm: number): number => (cm / CM_PER_IN) * 96;
export const pxToCm = (px: number): number => (px / 96) * CM_PER_IN;

export const pxToUnit = (px: number, u: LengthUnit): number => (u === "in" ? pxToIn(px) : pxToCm(px));
export const unitToPx = (v: number, u: LengthUnit): number => (u === "in" ? inToPx(v) : cmToPx(v));

/** Format a px length for display in the given unit, rounded to 2 decimals. */
export const formatUnit = (px: number, u: LengthUnit): string => {
  const v = pxToUnit(px, u);
  return (Math.round(v * 100) / 100).toString();
};
