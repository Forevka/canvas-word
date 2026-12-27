// How styles write people: in what order, with what initials, and after how many "et al.".

import type { Source, SourceName } from "./types";

export const isOrganisation = (n: SourceName): boolean => !n.family && !!n.literal;
/** How BibTeX says that there are more authors than it names; here it stands as the last name. */
export const OTHERS = "others";
export const isOthers = (n: SourceName | undefined): boolean => n?.literal === OTHERS;
export const hasNames = (names: readonly SourceName[] | undefined): names is SourceName[] => !!names?.some((n) => n.family || n.given || n.literal);

/** The name used in the text: the family name, or the organisation. */
export const surname = (n: SourceName): string => n.family ?? n.literal ?? n.given ?? "";

export interface InitialsStyle {
  /** After each letter. */
  dot: string;
  /** Between the letters of two names. */
  gap: string;
  /** Between the letters of a double name: "J.-P." */
  hyphen: string;
}

/** "John Maynard" → "J. M.". Letters that are initials already ("JM", "J.M.") are taken so. */
export function initials(given: string | undefined, style: InitialsStyle): string {
  if (!given) return "";
  const names = given
    .replace(/\.(?=\S)(?!-)/g, ". ")
    .split(/\s+/)
    .flatMap((w) => (/^\p{Lu}{2,3}$/u.test(w) ? [...w] : [w]));
  return names
    .map((w) => {
      if (/^\p{Ll}/u.test(w)) return w; // "van", "de"
      return w
        .split("-")
        .map((part) => part.replace(/^[^\p{L}]+/u, ""))
        .filter(Boolean)
        .map((part) => `${[...part][0]!.toUpperCase()}${style.dot}`)
        .join(style.hyphen);
    })
    .filter(Boolean)
    .join(style.gap);
}

const SPACED: InitialsStyle = { dot: ".", gap: " ", hyphen: "-" };
const TIGHT: InitialsStyle = { dot: ".", gap: "", hyphen: "-" };
const BARE: InitialsStyle = { dot: "", gap: "", hyphen: "" };

const together = (sep: string, ...parts: (string | undefined)[]): string => parts.filter(Boolean).join(sep);

/** "Smith, J. M., Jr." */
export const familyFirst = (n: SourceName, tight = false): string =>
  n.family ? together(", ", n.family, initials(n.given, tight ? TIGHT : SPACED), n.suffix) : surname(n);
/** "J. M. Smith Jr." */
export const initialsFirst = (n: SourceName, tight = false): string =>
  n.family ? together(" ", initials(n.given, tight ? TIGHT : SPACED), n.family, n.suffix) : surname(n);
/** "Smith, John Maynard" */
export const familyFirstInFull = (n: SourceName): string => (n.family ? together(", ", n.family, n.given, n.suffix) : surname(n));
/** "John Maynard Smith" */
export const inFull = (n: SourceName): string => (n.family ? together(" ", n.given, n.family, n.suffix) : surname(n));
/** "Smith JM" */
export const medical = (n: SourceName): string => (n.family ? together(" ", n.family, initials(n.given, BARE), n.suffix?.replace(/\.$/, "")) : surname(n));
/** "Smith J. M." */
export const familyThenInitials = (n: SourceName): string => (n.family ? together(" ", n.family, initials(n.given, SPACED), n.suffix) : surname(n));

/** "A, B and C"; `serial` puts a comma before the last one as well. */
export function list(names: readonly string[], and: string, serial: "never" | "three" | "always"): string {
  if (names.length < 2) return names[0] ?? "";
  if (names[names.length - 1] === OTHERS) return `${names.slice(0, -1).join(", ")}${names.length > 2 || names[0]!.includes(",") ? "," : ""} et al.`;
  const comma = serial === "always" || (serial === "three" && names.length > 2) ? "," : "";
  return `${names.slice(0, -1).join(", ")}${comma} ${and} ${names[names.length - 1]!}`;
}

/** Who a source is listed under: its authors, or the editors of a book that has none. */
export function creators(s: Source): { names: SourceName[]; editors: boolean } {
  const real = (names: SourceName[] | undefined): SourceName[] => (names ?? []).filter((n) => surname(n));
  if (hasNames(s.author)) return { names: real(s.author), editors: false };
  // The editors of a chapter are the book's, not the chapter's.
  if (hasNames(s.editor) && !isPart(s)) return { names: real(s.editor), editors: true };
  return { names: [], editors: false };
}

/** Whether it is a part of something bigger, whose title is then the one in italics. */
export const isPart = (s: Source): boolean => s.type === "chapter" || s.type === "article" || (s.type === "conference" && !!s.containerTitle);
