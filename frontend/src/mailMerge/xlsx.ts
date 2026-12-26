// The cells of the first sheet of an Excel workbook, as Excel shows them.

import { MAX_RECIPIENT_FIELDS } from "@cw/shared";
import { openArchive } from "../import/docx/zip";
import { ImportError } from "../import/docx/types";
import { attrOf, child, elsOf, parsePart, type XmlEl } from "../review/ooxml/xml";

/** A small file can unpack to gigabytes, and ten thousand cells can share one long text. This
 *  is a list of some 80,000 people with 20 columns, in bytes of XML and in letters. */
const [MAX_UNPACKED, MAX_LETTERS] = [64_000_000, 64_000_000];
/** Excel takes no longer format. */
const MAX_FORMAT = 255;
const tooLarge = (): Error => new Error("This workbook is too large. Copy the recipients into a workbook of their own.");

/** Formats that a workbook names by number only. */
const BUILT_IN: Record<number, string> = {
  0: "General", 1: "0", 2: "0.00", 3: "#,##0", 4: "#,##0.00", 9: "0%", 10: "0.00%", 11: "0.00E+00", 14: "[$-F400D]", 15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy",
  18: "h:mm AM/PM", 19: "h:mm:ss AM/PM", 20: "h:mm", 21: "h:mm:ss", 22: "[$-F400D] h:mm", 37: "#,##0;-#,##0", 38: "#,##0;-#,##0", 39: "#,##0.00;-#,##0.00", 40: "#,##0.00;-#,##0.00",
  45: "mm:ss", 46: "[h]:mm:ss", 47: "mm:ss", 48: "##0.0E+0", 49: "@",
};

export function readXlsx(bytes: Uint8Array, locale?: string): string[][] {
  let [unpacked, letters] = [0, 0];
  known.clear();
  const unpack = (name: string): string | undefined => {
    try {
      return openArchive(bytes, (f) => {
        if (f.name !== name) return false;
        unpacked += Math.max(f.size, f.originalSize);
        return unpacked <= MAX_UNPACKED;
      }).text(name);
    } catch (e) {
      throw new Error(e instanceof ImportError && e.code === "ENCRYPTED" ? "This workbook has a password, or is of an old kind (.xls). Save it as .xlsx without a password." : "This is not an Excel workbook (.xlsx).");
    }
  };
  // Some programs put a prefix before every name.
  const part = (name: string): XmlEl | undefined => {
    const text = unpack(name);
    if (unpacked > MAX_UNPACKED) throw tooLarge();
    return text === undefined ? undefined : elsOf(parsePart(text.replace(/(<\/?)\w+:/g, "$1"), name)).find((n) => !n.tagName.startsWith("?"));
  };
  const book = part("xl/workbook.xml");
  const sheets = named(child(book, "sheets"), "sheet");
  const sheet = sheets.find((s) => !attrOf(s, "state")?.toLowerCase().includes("hidden")) ?? sheets[0];
  const target = named(part("xl/_rels/workbook.xml.rels"), "Relationship").find((r) => attrOf(r, "Id") === attrOf(sheet, "r:id"));
  const path = attrOf(target, "Target");
  const data = path && part(path.startsWith("/") ? path.slice(1) : `xl/${path}`);
  if (!data) throw new Error("There is no sheet in this workbook that can be read.");

  const strings = named(part("xl/sharedStrings.xml"), "si").map(stringOf);
  const styles = part("xl/styles.xml");
  const custom = new Map(named(child(styles, "numFmts"), "numFmt").map((f) => [Number(attrOf(f, "numFmtId")), (attrOf(f, "formatCode") ?? "General").slice(0, MAX_FORMAT)]));
  const formats = named(child(styles, "cellXfs"), "xf").map((xf) => {
    const id = Number(attrOf(xf, "numFmtId") ?? 0);
    return custom.get(id) ?? BUILT_IN[id] ?? "General";
  });
  const from1904 = /^(1|true)$/.test(attrOf(child(book, "workbookPr"), "date1904") ?? "");

  const valueOf = (c: XmlEl): string => {
    const v = textOf(child(c, "v"));
    switch (attrOf(c, "t")) {
      case "s": return strings[Number(v)] ?? "";
      case "inlineStr": return stringOf(child(c, "is"));
      case "str": return unescape(v);
      case "b": return v === "1" ? "TRUE" : "FALSE";
      case "e": return v;
      case "d": return v.replace(/T00:00(:00(\.0+)?)?Z?$/, "");
      default: return v === "" ? "" : formatNumber(Number(v), formats[Number(attrOf(c, "s") ?? 0)] ?? "General", { from1904, locale });
    }
  };
  return named(child(data, "sheetData"), "row").map((row) => {
    const cells: string[] = [];
    named(row, "c").forEach((c, i) => {
      const at = columnOf(attrOf(c, "r")) ?? i;
      if (at >= MAX_RECIPIENT_FIELDS) return;
      cells[at] = valueOf(c);
      if ((letters += cells[at]!.length) > MAX_LETTERS) throw tooLarge();
    });
    return Array.from(cells, (cell) => cell ?? "");
  });
}

const named = (n: XmlEl | undefined, tag: string): XmlEl[] => (n ? elsOf(n).filter((c) => c.tagName === tag) : []);
const textOf = (n: XmlEl | undefined): string => n?.children.filter((c) => typeof c === "string").join("") ?? "";
/** Excel writes a character that XML can't hold as _x000D_. */
const unescape = (s: string): string => s.replace(/_x([0-9A-Fa-f]{4})_/g, (_, code: string) => String.fromCharCode(parseInt(code, 16))).replace(/\r\n?/g, "\n");
/** A text with its formatting left out, and without the reading aids of Japanese. */
const stringOf = (n: XmlEl | undefined): string => unescape(n ? elsOf(n).map((c) => (c.tagName === "t" ? textOf(c) : c.tagName === "r" ? textOf(child(c, "t")) : "")).join("") : "");

function columnOf(ref: string | undefined): number | undefined {
  const letters = ref?.match(/^[A-Z]+/)?.[0];
  return letters ? [...letters].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) - 1 : undefined;
}

export interface NumberFormatOptions {
  /** The workbook counts days from 1904. */
  from1904?: boolean;
  /** For decimal signs and names of months. The browser's own if left out. */
  locale?: string | undefined;
}

/** What a part of a number format is: a text as it is, or a sign with a meaning. */
type Token = { text: string } | { sign: string };

/** The sections of a format. A sheet has few formats and many cells. */
const known = new Map<string, { section: string; tokens: Token[] }[]>();
function sectionsOf(code: string): { section: string; tokens: Token[] }[] {
  let sections = known.get(code);
  if (!sections) known.set(code, (sections = splitSections(code).map((section) => ({ section, tokens: tokensOf(section) }))));
  return sections;
}

export function formatNumber(value: number, code: string, o: NumberFormatOptions = {}): string {
  if (!Number.isFinite(value)) return "";
  const sections = sectionsOf(code);
  // Positive; negative; zero. A negative number with a section of its own has no minus.
  const own = sections.length > 1 && value < 0;
  const { section, tokens } = own ? sections[1]! : sections.length > 2 && value === 0 ? sections[2]! : sections[0]!;
  const n = own ? -value : value;
  const locale = /\[\$-(0*409)\]/.test(section) ? "en-US" : o.locale;
  if (tokens.some((t) => "sign" in t && /^(\[?[ymdhs]|date|time|longdate)/i.test(t.sign))) return formatDate(n, tokens, { ...o, locale });
  const digits = tokens.filter((t): t is { sign: string } => "sign" in t).map((t) => t.sign).join("");
  // Not a pattern for numbers, or a fraction.
  if (/General|@|\?.*\/|\/.*\?/i.test(section) || !/[0#?]/.test(digits)) {
    const plain = general(n, locale);
    if (!/General|@/i.test(section)) return digits === "" && tokens.length > 0 ? tokens.map((t) => ("text" in t ? t.text : "")).join("").trim() : plain;
    return tokens.map((t) => ("text" in t ? t.text : /General|@/i.test(t.sign) ? plain : "")).join("").trim();
  }
  return formatDigits(n, tokens, digits, locale);
}

function splitSections(code: string): string[] {
  return (code.match(/(?:"[^"]*"|\\.|\[[^\]]*\]|[^;"\\[])+|;/g) ?? []).reduce<string[]>((all, s) => {
    if (s === ";") all.push("");
    else all[all.length - 1] += s;
    return all;
  }, [""]);
}

function tokensOf(section: string): Token[] {
  const out: Token[] = [];
  const pattern = /"([^"]*)"|\\(.)|_(.)|\*(.)|\[([^\]]*)\]|(AM\/PM|A\/P|General)|(y+|m+|d+|h+|s+(?:\.0+)?)|(E[+-])|([0#?.,%@])|(.)/gis;
  for (const [, quoted, escaped, space, fill, bracket, word, date, exponent, digit, other] of section.matchAll(pattern)) {
    if (quoted !== undefined || escaped !== undefined) out.push({ text: quoted ?? escaped! });
    else if (space !== undefined) out.push({ text: " " });
    else if (fill !== undefined) continue;
    else if (bracket !== undefined) {
      const symbol = bracket.match(/^\$([^-]*)(?:-(.*))?$/);
      if (symbol?.[1]) out.push({ text: symbol[1] });
      else if (symbol?.[2] === "F400D") out.push({ sign: "date" });
      else if (symbol?.[2]?.toUpperCase() === "F800") return [{ sign: "longdate" }];
      else if (symbol?.[2]?.toUpperCase() === "F400") return [{ sign: "time" }];
      else if (/^(h+|m+|s+)$/i.test(bracket)) out.push({ sign: `[${bracket.toLowerCase()}` });
    } else if (word ?? date ?? exponent ?? digit) out.push({ sign: (word ?? date ?? exponent ?? digit)! });
    else out.push({ text: other! });
  }
  return out;
}

// One takes longer to make than a thousand numbers to write.
const numberFormats = new Map<string, Intl.NumberFormat>();
function numberFormat(locale: string | undefined, options: Intl.NumberFormatOptions): Intl.NumberFormat {
  const key = JSON.stringify([locale, options]);
  let format = numberFormats.get(key);
  if (!format) numberFormats.set(key, (format = new Intl.NumberFormat(locale, options)));
  return format;
}

const general = (n: number, locale: string | undefined): string =>
  numberFormat(locale, { useGrouping: false, maximumSignificantDigits: Math.abs(n) >= 1e11 ? 15 : 11, numberingSystem: "latn" }).format(n);

function formatDigits(value: number, tokens: Token[], digits: string, locale: string | undefined): string {
  const percent = digits.split("%").length - 1;
  const [mantissa, exponent] = digits.replace(/%/g, "").split(/E[+-]/i) as [string, string?];
  const [whole, fraction = ""] = mantissa.split(".") as [string, string?];
  // Commas after the last digit divide by a thousand each.
  const thousands = /(,*)\.?$/.exec(whole)![1]!.length + /,*$/.exec(fraction)![0].length;
  let n = Math.abs(value) * 100 ** percent / 1000 ** thousands;
  let power = 0;
  if (exponent !== undefined && n !== 0) {
    power = Math.floor(Math.log10(n));
    n /= 10 ** power;
  }
  const places = fraction.replace(/[^0#?]/g, "").slice(0, 20); // no browser writes more
  const least = places.replace(/#+$/, "").length;
  const shown = numberFormat(locale, {
    minimumIntegerDigits: Math.max(1, Math.min(21, whole.replace(/[^0]/g, "").length)),
    minimumFractionDigits: least,
    maximumFractionDigits: places.length,
    useGrouping: /[0#?],+[0#?]/.test(whole),
    numberingSystem: "latn",
  }).format(Number(n.toPrecision(15)));
  const number = (/0/.test(whole) || n >= 1 ? shown : shown.replace(/^0(?=\D)/, "")) + (exponent === undefined ? "" : `E${power < 0 ? "-" : "+"}${String(Math.abs(power)).padStart(exponent.length, "0")}`);
  // The number goes where its first digit is; texts between digits, as in a phone number, stay between them.
  const signs = value < 0 && /[1-9]/.test(shown) ? "-" : "";
  const slots = tokens.filter((t) => "sign" in t && /^[0#?]$/.test(t.sign)).length;
  const first = tokens.findIndex((t) => "sign" in t && /[0#?]/.test(t.sign));
  const last = tokens.reduce((found, t, i) => ("sign" in t && /[0#?]/.test(t.sign) ? i : found), first);
  if (exponent === undefined && !fraction && tokens.slice(first, last).some((t) => "text" in t)) {
    const all = number.replace(/\D/g, "").padStart(slots, " ");
    let at = all.length - slots;
    let lead = all.slice(0, at);
    const body = tokens.map((t) => {
      if ("text" in t) return t.text;
      if (!/^[0#?]$/.test(t.sign)) return t.sign === "%" ? "%" : "";
      const digit = lead + all[at++]!.trim();
      lead = "";
      return digit;
    });
    return (signs + body.join("")).trim();
  }
  return (signs + tokens.map((t, i) => ("text" in t ? t.text : i === first ? number : t.sign === "%" ? "%" : "")).join("")).trim();
}

/** The day after the last one that Excel knows. */
const AFTER_9999 = 2958466;
const dateFormats = new Map<string, Intl.DateTimeFormat>();
function dateFormat(locale: string | undefined, options: Intl.DateTimeFormatOptions): Intl.DateTimeFormat {
  const key = JSON.stringify([locale, options]);
  let format = dateFormats.get(key);
  if (!format) dateFormats.set(key, (format = new Intl.DateTimeFormat(locale, { timeZone: "UTC", calendar: "gregory", numberingSystem: "latn", ...options })));
  return format;
}

function formatDate(serial: number, tokens: Token[], o: NumberFormatOptions): string {
  if (serial < 0 || serial >= AFTER_9999) return general(serial, o.locale);
  // Excel counts a 29 February 1900, which there was not.
  const days = o.from1904 ? serial + 1462 : serial < 60 ? serial + 1 : serial;
  const at = new Date(Math.round((days - 25569) * 86400) * 1000);
  const intl = (options: Intl.DateTimeFormatOptions): string => dateFormat(o.locale, options).format(at);
  const seconds = Math.round(serial * 86400);
  const pad = (n: number, length: number): string => String(n).padStart(length, "0");
  const noon = tokens.some((t) => "sign" in t && /^A/i.test(t.sign));
  const signs = tokens.flatMap((t, i) => ("sign" in t && /^\[?[ymdhs]/i.test(t.sign) ? [{ i, sign: t.sign.toLowerCase() }] : []));
  const isMinute = (i: number): boolean => {
    const k = signs.findIndex((s) => s.i === i);
    return /^\[?h/.test(signs[k - 1]?.sign ?? "") || /^\[?s/.test(signs[k + 1]?.sign ?? "");
  };
  return tokens
    .map((t, i) => {
      if ("text" in t) return t.text;
      const sign = t.sign.toLowerCase();
      const length = sign.length;
      switch (sign.replace(/\..*/, "")) {
        case "date": return intl({ year: "numeric", month: "numeric", day: "numeric" });
        case "longdate": return intl({ dateStyle: "full" });
        case "time": return intl({ timeStyle: "medium" });
        case "y": case "yy": return pad(at.getUTCFullYear() % 100, 2);
        case "yyy": case "yyyy": return pad(at.getUTCFullYear(), 4);
        case "d": case "dd": return pad(at.getUTCDate(), length);
        case "ddd": return intl({ weekday: "short" });
        case "dddd": return intl({ weekday: "long" });
        case "m": case "mm": return pad(isMinute(i) ? at.getUTCMinutes() : at.getUTCMonth() + 1, length);
        case "mmm": return intl({ month: "short" });
        case "mmmm": return monthWithDay(o.locale, at) ?? intl({ month: "long" });
        case "mmmmm": return intl({ month: "narrow" });
        case "h": case "hh": return pad(noon ? at.getUTCHours() % 12 || 12 : at.getUTCHours(), length);
        case "s": case "ss": return pad(at.getUTCSeconds(), Math.min(2, sign.replace(/\..*/, "").length));
        case "am/pm": return at.getUTCHours() < 12 ? "AM" : "PM";
        case "a/p": return at.getUTCHours() < 12 ? "A" : "P";
        case "[h": case "[hh": return pad(Math.floor(seconds / 3600), length - 1);
        case "[m": case "[mm": return pad(Math.floor(seconds / 60), length - 1);
        case "[s": case "[ss": return pad(seconds, length - 1);
        default: return /^[.,%/]$/.test(sign) ? sign : "";
      }
    })
    .join("")
    .trim();
}

/** The month as it is after a day, which in some languages is another form of the word. */
const monthWithDay = (locale: string | undefined, at: Date): string | undefined =>
  dateFormat(locale, { day: "numeric", month: "long" }).formatToParts(at).find((p) => p.type === "month")?.value;
