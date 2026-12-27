// Generic OOXML field-instruction parsing. Pure and layout-free, so import,
// export, and the editor command layer all share it.
//
// A "field" in OOXML is a region delimited by w:fldChar begin/separate/end runs
// with a w:instrText instruction (e.g. ` TOC \o "1-3" \h `, ` PAGEREF _Toc1 \h `,
// ` MYCHART "sales-2026" `). Word ships a fixed set of BUILT-IN field types it
// knows how to render; everything else is a developer-defined CUSTOM field whose
// result the host computes (see Document.fields + the editor's resolveField hook).
// This module only classifies an instruction and splits out its name + arguments;
// TOC has its own richer parser in ./toc.

import type { FieldDef } from "./model/document";

/** A field instruction split into its keyword and arguments. */
export interface ParsedFieldInstruction {
  /** Field keyword, uppercased (e.g. "TOC", "MYCHART"). "" when the instruction
   *  is blank. */
  name: string;
  /** Whitespace/quote-delimited tokens after the keyword (surrounding double
   *  quotes stripped). Switches like `\o` appear here verbatim. */
  args: string[];
  /** The instruction exactly as given (untrimmed). */
  raw: string;
}

/** Field keywords Word renders itself — NOT treated as host-resolvable custom
 *  fields. TOC is built-in here too (the editor handles it on its own tocEntry
 *  path), so it is never captured as a generic custom field. */
const BUILTIN_FIELDS = new Set([
  "TOC", "PAGE", "NUMPAGES", "PAGEREF", "HYPERLINK", "REF", "SEQ", "STYLEREF",
  "DATE", "TIME", "CREATEDATE", "SAVEDATE", "PRINTDATE", "EDITTIME", "FILENAME",
  "FILESIZE", "AUTHOR", "LASTSAVEDBY", "TITLE", "SUBJECT", "KEYWORDS", "COMMENTS",
  "NUMWORDS", "NUMCHARS", "TOA", "INDEX", "XE", "TC", "TA", "RD",
  "FORMTEXT", "FORMCHECKBOX", "FORMDROPDOWN", "SYMBOL", "QUOTE", "IF",
  "DOCPROPERTY", "DOCVARIABLE", "MERGEFIELD", "ADDRESSBLOCK", "GREETINGLINE",
  "FILLIN", "ASK", "SET", "GOTOBUTTON", "MACROBUTTON", "EQ", "LISTNUM",
  "BIBLIOGRAPHY", "CITATION", "SECTION", "SECTIONPAGES", "AUTONUM", "AUTONUMLGL",
  "AUTONUMOUT", "NOTEREF",
]);

/** Is `name` one of Word's built-in field types (so NOT a custom field)? */
export function isBuiltinField(name: string): boolean {
  return BUILTIN_FIELDS.has(name.trim().toUpperCase());
}

// Instructions come from files and from the clipboard. What follows goes through one once,
// whatever is in it: a pattern for the same takes exponential time on an open quotation mark.

/** The merge fields inside the instruction of another field, which Word nests and we keep in
 *  braces: ` IF { MERGEFIELD Title } = "" "Hello" "Dear { MERGEFIELD Title }" `. */
function nestedMergeFields(instr: string): { start: number; end: number }[] {
  const out: { start: number; end: number }[] = [];
  let start = -1;
  for (const { 0: brace, index } of instr.matchAll(/[{}]/g)) {
    if (brace === "{") start = index;
    else {
      if (start >= 0 && /^\{\s*MERGEFIELD\s/i.test(instr.slice(start, index))) out.push({ start, end: index + 1 });
      start = -1;
    }
  }
  return out;
}

/** An instruction in parts: every second one is that of a merge field inside it, without its
 *  braces, and the others are what is around those. */
export function splitMergeFields(instr: string): string[] {
  const out: string[] = [];
  let at = 0;
  for (const { start, end } of nestedMergeFields(instr)) {
    out.push(instr.slice(at, start), instr.slice(start + 1, end - 1).trim());
    at = end;
  }
  out.push(instr.slice(at));
  return out;
}

/** Tokenize a field instruction, honoring double-quoted arguments. A quotation mark within a
 *  nested merge field belongs to that, and one that is never closed is a character. */
function tokenizeField(instr: string): string[] {
  const nested = nestedMergeFields(instr);
  const out: string[] = [];
  const [first, blank] = [/\S/g, /\s|$/g];
  let n = 0; // the first merge field that ends after `at`
  let open = false; // no quotation mark is left but in merge fields
  const closing = (from: number): number => {
    const own = nested[n] && nested[n]!.start < from ? nested[n]!.end : 0;
    let k = own ? n + 1 : n;
    for (let q = from; (q = instr.indexOf('"', q + 1)) >= 0; ) {
      if (q < own) return q;
      if (open) return -1;
      while (k < nested.length && nested[k]!.end <= q) k++;
      if (k === nested.length || nested[k]!.start > q) return q;
      q = nested[k]!.end - 1;
    }
    open = true;
    return -1;
  };
  for (let at = 0; ; ) {
    first.lastIndex = at;
    if (!first.test(instr)) return out;
    at = first.lastIndex - 1;
    while (n < nested.length && nested[n]!.end <= at) n++;
    const close = instr[at] === '"' ? closing(at) : -1;
    if (close >= 0) {
      out.push(instr.slice(at + 1, close));
      at = close + 1;
    } else {
      blank.lastIndex = at;
      const end = nested[n]?.start === at ? nested[n]!.end : blank.exec(instr)!.index;
      out.push(instr.slice(at, end));
      at = end;
    }
  }
}

/** Parse a field instruction into its keyword + arguments. */
export function parseFieldInstruction(instr: string): ParsedFieldInstruction {
  const tokens = tokenizeField(instr);
  return { name: tokens.length > 0 ? tokens[0]!.toUpperCase() : "", args: tokens.slice(1), raw: instr };
}

/** Is this instruction a host-resolvable custom field (has a keyword and isn't a
 *  Word built-in)? Drives import capture + the editor's "Update Field" menu. */
export function isCustomFieldInstruction(instr: string): boolean {
  const name = parseFieldInstruction(instr).name;
  return name.length > 0 && !isBuiltinField(name);
}

/** Fields of Word's that aren't in the list above, and those of add-ins (ADDIN), by which
 *  programs like Zotero, Mendeley and EndNote find their citations again. */
const NOT_THE_HOSTS = new Set([
  "ADDIN", "ADVANCE", "AUTOTEXT", "AUTOTEXTLIST", "BARCODE", "BIDIOUTLINE", "COMPARE", "CONTROL", "DATABASE", "DDE", "DDEAUTO",
  "DISPLAYBARCODE", "EMBED", "GLOSSARY", "HTMLACTIVEX", "INCLUDE", "INCLUDEPICTURE", "INCLUDETEXT", "INFO", "LINK", "MERGEBARCODE", "MERGEREC", "MERGESEQ", "NEXT", "NEXTIF",
  "PRINT", "PRIVATE", "REVNUM", "SHAPE", "SKIPIF", "TEMPLATE", "USERADDRESS", "USERINITIALS", "USERNAME",
]);

/** Can the host work this field out (resolveField)? */
export function isHostField(instr: string): boolean {
  const { name } = parseFieldInstruction(instr);
  return isCustomFieldInstruction(instr) && !NOT_THE_HOSTS.has(name) && !name.startsWith("=");
}

/** Is it a field that is only kept? What it says is written by the program it belongs to. */
export const isForeignField = (def: FieldDef | undefined): boolean => !!def && !def.spec && typeof def.instruction === "string" && isCustomFieldInstruction(def.instruction.slice(0, 100));

const [AT_ONCE, PICTURE] = ["DDE|DDEAUTO|HTMLACTIVEX", "INCLUDEPICTURE|IMPORT"];
const REACHING = `${AT_ONCE}|${PICTURE}|INCLUDE|INCLUDETEXT|LINK|DATABASE|RD`;
const begins = (names: string): RegExp => new RegExp(`(?:^|\\{)[\\s"]*(?:${names})(?![\\p{L}\\d_])`, "iu");
const says = (names: string): RegExp => new RegExp(`(?<![\\p{L}\\d_])(?:${names})(?![\\p{L}\\d_])`, "iu");
const [BEGINS, SAYS] = [begins, says].map((made) => ({ reaching: made(REACHING), atOnce: made(AT_ONCE), picture: made(PICTURE) })) as [Named, Named];
type Named = Record<"reaching" | "atOnce" | "picture", RegExp>;
/** An address on another computer, or one that another field works out. */
const AWAY = /(?<![a-z\d+.-])(?!file:\/{3}[a-z]:)[a-z][a-z\d+.-]+:|(?:^|[\s"“”])(?:[\\/]{2}|\{(?!\s*MERGEFIELD\s))/iu;
const plain = (instr: string): string => instr.replace(/[^\P{C}\t\n\r]/gu, "");
function acts(instr: string, named: Named): boolean {
  const picture = named.picture.exec(instr);
  return named.atOnce.test(instr) || (!!picture && AWAY.test(instr.slice(picture.index + picture[0].length)));
}
// What an add-in says is its own data, often JSON, and only other ADDIN fields are written inside it.
const isReal = (instr: unknown): instr is string => typeof instr === "string" && !/^\s*ADDIN\s/i.test(instr);

/** Whether a field, or one inside it, has Word start a program or fetch something from outside
 *  the file. None is pasted from another document. */
export const reachesOut = (instr: unknown): boolean => isReal(instr) && BEGINS.reaching.test(plain(instr));
/** Whether it does so when the file is opened, without asking. No file gets such a field from
 *  here, wherever the model has it from. For LINK Word asks, and the others wait for F9. */
export const actsOnOpening = (instr: unknown): boolean => isReal(instr) && acts(plain(instr), BEGINS);

/** XML of Word's without its fields, but with what they show, if one of them acts on opening.
 *  `pasted`, by anybody: if one of them reaches out at all, or hides what it says. */
export function withoutActingFields(xml: string, pasted = false): string {
  // The pieces of one instruction are joined, and those of two fields aren't.
  const said = plain([...xml.matchAll(/<(?:[^\s<>/:]+:)?(?:(?:instrText|delInstrText)\b[^<>]*>([^<]*)|fldChar\b([^<>]*))|\s(?:[^\s<>/:=]+:)?instr="([^"]*)"/g)]
    .map(([, text, mark, simple]) => text ?? (mark === undefined ? ` ${simple} ` : /Type="begin"/.test(mark) ? "{" : /Type="end"/.test(mark) ? "}" : " ")).join(""));
  if (!(pasted ? SAYS.reaching.test(said) || /&#|<!/.test(xml) : acts(said, SAYS))) return xml;
  let [out, at, within] = ["", 0, ""];
  for (const { 0: tag, 1: closes, 2: name, 3: simple, index } of xml.matchAll(/<(\/?)((?:[^\s<>/:]+:)?(?:fldChar|instrText|delInstrText|(fldSimple)))\b[^<>]*>/g)) {
    if (!within) out += xml.slice(at, index);
    at = index + tag.length;
    if (closes && name === within) within = "";
    else if (!closes && !within && !simple && !tag.endsWith("/>")) within = name!;
  }
  return within ? out : out + xml.slice(at);
}

/** One of those that Zotero, Mendeley, EndNote or another add-in of Word put in. */
export const isAddinField = (def: FieldDef): boolean => !def.spec && typeof def.instruction === "string" && /^\s*ADDIN\s/i.test(def.instruction);
