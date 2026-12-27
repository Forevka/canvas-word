// The ways a person's own language and country write a date, as Word's \@ pictures.
import { formatFieldDate } from "@cw/shared";

/** A day and a month of one figure, so that the padding shows. */
const SAMPLE = new Date(2006, 1, 3, 12);

const STYLES: Intl.DateTimeFormatOptions[] = [
  { day: "numeric", month: "long", year: "numeric" },
  { day: "2-digit", month: "2-digit", year: "numeric" },
  { weekday: "long", day: "numeric", month: "long", year: "numeric" },
  { day: "numeric", month: "short", year: "numeric" },
  { month: "long", year: "numeric" },
];

function picture(locale: string, style: Intl.DateTimeFormatOptions): string {
  const format = new Intl.DateTimeFormat(locale, { ...style, calendar: "gregory", numberingSystem: "latn" });
  return format.formatToParts(SAMPLE).map(({ type, value }) => {
    const figures = /^\d+$/.test(value);
    if (type === "day") return value.length > 1 ? "dd" : "d";
    if (type === "month") return figures ? (value.length > 1 ? "MM" : "M") : style.month === "short" ? "MMM" : "MMMM";
    if (type === "weekday") return "dddd";
    if (type === "year") return "yyyy";
    // Letters in a picture stand for parts of the date unless they are quoted.
    return /\p{L}/u.test(value) ? `'${value.replace(/'/g, "")}'` : value.replace(/[\u200e\u200f\u061c]/g, "");
  }).join("");
}

/** Pictures for `locale`, the written-out date first and the figures second; the ISO form last. */
export function dateForms(locale: string): string[] {
  let own: string[] = [];
  try {
    own = STYLES.map((style) => picture(locale, style));
  } catch {
    own = ["d MMMM yyyy", "dd/MM/yyyy"];
  }
  return [...new Set([...own, "yyyy-MM-dd"])];
}

export const ownLocale = (): string => (typeof navigator === "undefined" ? "en-US" : navigator.language || "en-US");

export const dateExample = (format: string, locale: string, now = new Date()): string => formatFieldDate(now, format, locale);
