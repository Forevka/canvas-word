// Field evaluation — pure, layout-free, so import, the editor, and the headless
// render all agree. Two result shapes:
//   • "token"  — layout-dependent fields (PAGE/NUMPAGES). The result run holds a
//     `{page}`/`{pages}` token the layout engine re-substitutes per page (see
//     engine.ts substituteTokens). The run's CharStyle.fieldId is what marks it a
//     real field vs literal text.
//   • "runs"   — static fields (DATE/TIME/IF), materialized once on insert/update.
// Fields whose text follows from the rest of the document (SEQ, STYLEREF, REF, NOTEREF)
// give "runs" too, but that is only what is stored: references.ts says what is shown.
//
// `spec` ⇄ `instruction` round-trips via parseFieldSpec / buildInstruction; the
// verbatim instruction stays the export source of truth (unknown switches survive).

import type { CharStyle, FieldSpec, IfOp, PageNumFmt, RefShow, Run } from "./model/document";
import { parseFieldInstruction, splitMergeFields, type ParsedFieldInstruction } from "./fields";
import { wordFieldName } from "./mailMerge/recipients";
import { isDerivedField } from "./references";
import { textOfRuns } from "./model/text";
import { itemsOf } from "./citations/clean";
import type { CitationItem } from "./citations/types";

export interface FieldEvalCtx {
  /** "Now" for DATE/TIME — passed in so evaluation stays pure/deterministic. */
  now: Date;
  /** Resolve a REF cross-reference's bookmark to its current display text. Pure
   *  (reads the model), so the command layer can supply it. Falls back to the
   *  bookmark name when absent/unresolved. */
  refText?: (bookmark: string) => string | undefined;
  /** Resolve a PAGEREF cross-reference's bookmark to its page number. Needs
   *  layout, so only the editor/render layers supply it; absent → "?" placeholder
   *  (refreshed with Update Field once layout is available). */
  pageRef?: (bookmark: string) => number | string | undefined;
  /** What a citation says, which depends on the other sources and citations. Absent → the
   *  tags of its sources. */
  citation?: (items: readonly CitationItem[]) => string | undefined;
  /** What a SEQ, STYLEREF, REF or NOTEREF shows where it stands (resolveReferences). */
  shown?: string;
}

export type FieldEvalResult =
  | { kind: "runs"; runs: Run[] }
  | { kind: "token"; token: string };

const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
const DAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];

const cloneRuns = (runs: Run[]): Run[] => runs.map((r) => ({ text: r.text, style: { ...r.style } }));

/** The token of a page field, as it is stored. It is one that every version of the editor
 *  knows: an older one shows "{page:arabic}" and "{sectionpages}" just like that, in every
 *  footer. What the token doesn't say, the field's definition does: see `fullPageToken`. */
export const pageToken = (spec: Extract<FieldSpec, { type: "PAGE" | "NUMPAGES" }>): string =>
  spec.type === "NUMPAGES" ? "{pages}" : spec.numFmt && spec.numFmt !== "arabic" ? `{page:${spec.numFmt}}` : "{page}";

/** A stored token with what the definition of its field adds, for layout. */
export function fullPageToken(text: string, spec: FieldSpec | undefined): string {
  if (spec?.type === "PAGE" && spec.numFmt === "arabic") return text.replace("{page}", "{page:arabic}");
  return spec?.type === "NUMPAGES" && spec.ofSection ? text.replace("{pages}", "{sectionpages}") : text;
}

/** OOXML `\* <fmt>` switch for a page-number format (matches export fieldInstr). */
const numFmtSwitch = (f: PageNumFmt | undefined): string =>
  f === "roman" ? " \\* roman"
  : f === "Roman" ? " \\* ROMAN"
  : f === "alpha" ? " \\* alphabetic"
  : f === "Alpha" ? " \\* ALPHABETIC"
  : f === "arabic" ? " \\* Arabic"
  : "";

/** The names of a date's month and day, in the language of the text; English without one. */
function dateNames(d: Date, fmt: string, locale: string | undefined): { month: string; shortMonth: string; day: string; shortDay: string } {
  const english = { month: MONTHS[d.getMonth()]!, shortMonth: MONTHS[d.getMonth()]!.slice(0, 3), day: DAYS[d.getDay()]!, shortDay: DAYS[d.getDay()]!.slice(0, 3) };
  if (!locale || /^en\b/i.test(locale)) return english;
  try {
    // Beside a day, many languages decline the month: "27 \u0434\u0435\u043a\u0430\u0431\u0440\u044f", not "\u0434\u0435\u043a\u0430\u0431\u0440\u044c".
    const beside = /d(?!d)/.test(fmt.replace(/'[^']*'/g, "").replace(/ddd+/g, ""));
    const part = (type: "month" | "weekday", options: Intl.DateTimeFormatOptions): string =>
      new Intl.DateTimeFormat(locale, { calendar: "gregory", ...options }).formatToParts(d).find((p) => p.type === type)!.value;
    const month = (width: "long" | "short"): string => part("month", beside ? { day: "numeric", month: width } : { month: width });
    return { month: month("long"), shortMonth: month("short"), day: part("weekday", { weekday: "long" }), shortDay: part("weekday", { weekday: "short" }) };
  } catch {
    return english;
  }
}

/** Format a Date with a Word `\@` picture (subset): yyyy/yy, MMMM/MMM/MM/M,
 *  dddd/ddd/dd/d, HH/H, hh/h, mm/m, ss/s, AM/PM, am/pm. `'literal'` passes through. */
export function formatFieldDate(d: Date, fmt: string, locale?: string): string {
  const names = dateNames(d, fmt, locale);
  const pad = (n: number, w = 2): string => String(n).padStart(w, "0");
  const h12 = ((d.getHours() + 11) % 12) + 1;
  let out = "";
  let i = 0;
  while (i < fmt.length) {
    if (fmt[i] === "'") {
      const end = fmt.indexOf("'", i + 1);
      if (end < 0) { out += fmt.slice(i + 1); break; }
      out += fmt.slice(i + 1, end);
      i = end + 1;
      continue;
    }
    const rest = fmt.slice(i);
    const tok = (t: string): boolean => rest.startsWith(t);
    if (tok("yyyy")) { out += pad(d.getFullYear(), 4); i += 4; }
    else if (tok("yy")) { out += pad(d.getFullYear() % 100); i += 2; }
    else if (tok("MMMM")) { out += names.month; i += 4; }
    else if (tok("MMM")) { out += names.shortMonth; i += 3; }
    else if (tok("MM")) { out += pad(d.getMonth() + 1); i += 2; }
    else if (tok("M")) { out += String(d.getMonth() + 1); i += 1; }
    else if (tok("dddd")) { out += names.day; i += 4; }
    else if (tok("ddd")) { out += names.shortDay; i += 3; }
    else if (tok("dd")) { out += pad(d.getDate()); i += 2; }
    else if (tok("d")) { out += String(d.getDate()); i += 1; }
    else if (tok("HH")) { out += pad(d.getHours()); i += 2; }
    else if (tok("H")) { out += String(d.getHours()); i += 1; }
    else if (tok("hh")) { out += pad(h12); i += 2; }
    else if (tok("h")) { out += String(h12); i += 1; }
    else if (tok("mm")) { out += pad(d.getMinutes()); i += 2; }
    else if (tok("m")) { out += String(d.getMinutes()); i += 1; }
    else if (tok("ss")) { out += pad(d.getSeconds()); i += 2; }
    else if (tok("s")) { out += String(d.getSeconds()); i += 1; }
    else if (tok("AM/PM")) { out += d.getHours() < 12 ? "AM" : "PM"; i += 5; }
    else if (tok("am/pm")) { out += d.getHours() < 12 ? "am" : "pm"; i += 5; }
    else { out += fmt[i]; i += 1; }
  }
  return out;
}

/** Compare two literal operands; numeric when both parse as finite numbers, else string. */
function compare(a: string, op: IfOp, b: string): boolean {
  const na = Number(a);
  const nb = Number(b);
  const numeric = a.trim() !== "" && b.trim() !== "" && Number.isFinite(na) && Number.isFinite(nb);
  const [x, y]: [number | string, number | string] = numeric ? [na, nb] : [a, b];
  switch (op) {
    case "=": return x === y;
    case "<>": return x !== y;
    case "<": return x < y;
    case ">": return x > y;
    case "<=": return x <= y;
    case ">=": return x >= y;
  }
}

/** The chosen branch of an IF field, as fresh (cloned) runs. */
export function evaluateIf(field: Extract<FieldSpec, { type: "IF" }>): Run[] {
  const spec = withMergeValues(field, (f) => mergeFieldLabel(f.args[0] ?? "")); // those that have no value
  const [chosen, other] = compare(spec.operandA, spec.op, spec.operandB) ? [spec.trueRuns, spec.falseRuns] : [spec.falseRuns, spec.trueRuns];
  // Without a value it isn't settled yet. If it showed nothing, nobody would know that it is there.
  const open = spec.operandA !== field.operandA || spec.operandB !== field.operandB;
  return cloneRuns(open && textOfRuns(chosen) === "" ? other : chosen);
}

/** How a merge field shows while there is no recipient. */
export const mergeFieldLabel = (name: string): string => `«${name.replace(/_/g, " ").trim()}»`;

/** An IF whose nested merge fields say what `valueOf` gives for their instruction. */
export function withMergeValues(spec: Extract<FieldSpec, { type: "IF" }>, valueOf: (field: ParsedFieldInstruction) => string): Extract<FieldSpec, { type: "IF" }> {
  const fill = (text: string): string => splitMergeFields(text).map((part, i) => (i % 2 ? valueOf(parseFieldInstruction(part)) : part)).join("");
  const runs = (rs: Run[]): Run[] => rs.map((r) => ({ ...r, text: fill(r.text) }));
  return { ...spec, operandA: fill(spec.operandA), operandB: fill(spec.operandB), trueRuns: runs(spec.trueRuns), falseRuns: runs(spec.falseRuns) };
}

/** Evaluate a built-in field to its display result. `baseStyle` styles DATE/TIME text. */
export function evaluateField(spec: FieldSpec, baseStyle: CharStyle, ctx: FieldEvalCtx): FieldEvalResult {
  switch (spec.type) {
    case "PAGE":
    case "NUMPAGES": return { kind: "token", token: pageToken(spec) };
    case "DATE": return { kind: "runs", runs: [{ text: formatFieldDate(ctx.now, spec.format, baseStyle.lang?.val), style: { ...baseStyle } }] };
    case "TIME": return { kind: "runs", runs: [{ text: formatFieldDate(ctx.now, spec.format), style: { ...baseStyle } }] };
    case "IF": return { kind: "runs", runs: evaluateIf(spec) };
    case "MERGEFIELD": return { kind: "runs", runs: [{ text: mergeFieldLabel(spec.name), style: { ...baseStyle } }] };
    case "REF": return { kind: "runs", runs: [{ text: ctx.shown ?? ctx.refText?.(spec.bookmark) ?? spec.bookmark, style: { ...baseStyle } }] };
    case "SEQ":
    case "STYLEREF":
    case "NOTEREF": return { kind: "runs", runs: [{ text: ctx.shown ?? "1", style: { ...baseStyle } }] };
    case "PAGEREF": {
      const page = ctx.pageRef?.(spec.bookmark);
      return { kind: "runs", runs: [{ text: page != null ? String(page) : "?", style: { ...baseStyle } }] };
    }
    case "CITATION":
      return { kind: "runs", runs: [{ text: ctx.citation?.(itemsOf(spec)) ?? `(${itemsOf(spec).map((i) => i.tag).join("; ")})`, style: { ...baseStyle } }] };
  }
}

// --- spec ⇄ instruction --------------------------------------------------------

const IF_OPS = new Set<string>(["=", "<>", "<", ">", "<=", ">="]);

function numFmtFromInstr(raw: string): PageNumFmt | undefined {
  if (/\\\*\s*ROMAN\b/.test(raw)) return "Roman";
  if (/\\\*\s*roman\b/.test(raw)) return "roman";
  if (/\\\*\s*ALPHABETIC\b/.test(raw)) return "Alpha";
  if (/\\\*\s*alphabetic\b/.test(raw)) return "alpha";
  if (/\\\*\s*arabic\b/i.test(raw)) return "arabic";
  return undefined;
}

/** The `\@ "..."` (or `\@ token`) date/time picture from an instruction. */
function atFormat(raw: string): string | undefined {
  return raw.match(/\\@\s*"([^"]*)"/)?.[1] ?? raw.match(/\\@\s*(\S+)/)?.[1];
}

const hasSwitch = (raw: string, letter: string): boolean => new RegExp(`\\\\${letter}(?![A-Za-z])`, "i").test(raw);
const numberSwitch = (raw: string, letter: string): number | undefined => {
  const n = raw.match(new RegExp(`\\\\${letter}\\s*(\\d+)`, "i"))?.[1];
  return n === undefined ? undefined : Number(n);
};
/** A format of the result that we would lose by working it out ourselves (`\* CardText`). */
const hasOtherFormat = (raw: string): boolean =>
  [...raw.matchAll(/\\\*\s*"?(\w+)/g)].some((m) => !/^(MERGEFORMAT|CHARFORMAT|ARABIC|ROMAN|ALPHABETIC)$/i.test(m[1]!));

const REF_SHOW: [string, RefShow][] = [["n", "number"], ["w", "fullNumber"], ["r", "relativeNumber"], ["p", "position"]];

/** Parse a built-in field instruction into a typed spec, or undefined (custom /
 *  unsupported / unparseable). IF result runs use `baseStyle` (plain text). */
export function parseFieldSpec(parsed: ParsedFieldInstruction, baseStyle: CharStyle): FieldSpec | undefined {
  switch (parsed.name) {
    case "PAGE": { const f = numFmtFromInstr(parsed.raw); return f ? { type: "PAGE", numFmt: f } : { type: "PAGE" }; }
    case "NUMPAGES": { const f = numFmtFromInstr(parsed.raw); return f ? { type: "NUMPAGES", numFmt: f } : { type: "NUMPAGES" }; }
    case "DATE": return { type: "DATE", format: atFormat(parsed.raw) ?? "M/d/yyyy" };
    case "TIME": return { type: "TIME", format: atFormat(parsed.raw) ?? "h:mm AM/PM" };
    case "IF": {
      const [operandA, op, operandB, trueText, falseText] = parsed.args;
      if (operandA === undefined || op === undefined || operandB === undefined || !IF_OPS.has(op)) return undefined;
      return {
        type: "IF", operandA, op: op as IfOp, operandB,
        trueRuns: [{ text: trueText ?? "", style: { ...baseStyle } }],
        falseRuns: [{ text: falseText ?? "", style: { ...baseStyle } }],
      };
    }
    case "REF":
    case "NOTEREF":
    case "PAGEREF": {
      // First non-switch argument is the target bookmark (` REF intro \h `).
      const bookmark = parsed.args.find((a) => !a.startsWith("\\"));
      if (!bookmark) return undefined;
      if (parsed.name === "PAGEREF") return { type: "PAGEREF", bookmark };
      const show = REF_SHOW.filter(([letter]) => hasSwitch(parsed.raw, letter)).map(([, s]) => s);
      // "1.2 above" and the like: keep what Word made of it.
      if (hasOtherFormat(parsed.raw) || hasSwitch(parsed.raw, "[dt]") || show.length > 1) return undefined;
      if (parsed.name === "REF") return show[0] ? { type: "REF", bookmark, show: show[0] } : { type: "REF", bookmark };
      if (show.length > 0) return undefined;
      return hasSwitch(parsed.raw, "f") ? { type: "NOTEREF", bookmark, superscript: true } : { type: "NOTEREF", bookmark };
    }
    case "SEQ": {
      const [label, next] = parsed.args;
      // A second name is a bookmark whose number is meant; \h hides the number.
      if (!label || label.startsWith("\\") || (next !== undefined && !next.startsWith("\\"))) return undefined;
      if (hasSwitch(parsed.raw, "h") || hasOtherFormat(parsed.raw)) return undefined;
      const [numFmt, resetLevel, start] = [numFmtFromInstr(parsed.raw), numberSwitch(parsed.raw, "s"), numberSwitch(parsed.raw, "r")];
      const spec: FieldSpec = {
        type: "SEQ", label,
        ...(numFmt && numFmt !== "arabic" ? { numFmt } : {}),
        ...(resetLevel !== undefined ? { resetLevel } : {}),
        ...(start !== undefined ? { start } : {}),
        ...(hasSwitch(parsed.raw, "c") ? { repeat: true as const } : {}),
      };
      return isDerivedField(spec) ? spec : undefined; // its numbers may be out of all bounds
    }
    case "STYLEREF": {
      const [name] = parsed.args;
      if (!name || name.startsWith("\\")) return undefined;
      const level = Number(name.match(/^(?:heading\s*)?([1-9])$/i)?.[1] ?? 0);
      const show = REF_SHOW.filter(([letter]) => hasSwitch(parsed.raw, letter)).map(([, s]) => s);
      const number = hasSwitch(parsed.raw, "s");
      if (hasOtherFormat(parsed.raw) || hasSwitch(parsed.raw, "t") || show.length + (number ? 1 : 0) > 1) return undefined;
      const spec: FieldSpec = {
        type: "STYLEREF", level,
        ...(level ? {} : { style: name }),
        ...(number ? { number: true as const } : {}),
        ...(show[0] ? { show: show[0] } : {}),
        ...(hasSwitch(parsed.raw, "l") ? { last: true as const } : {}),
      };
      return isDerivedField(spec) ? spec : undefined;
    }
    case "MERGEFIELD": {
      const name = parsed.args[0];
      return name && !name.startsWith("\\") ? { type: "MERGEFIELD", name } : undefined;
    }
    case "CITATION": return parseCitation(parsed.args);
    default: return undefined;
  }
}

/** An operand of an IF is one argument, also with blanks in it or nothing at all. */
const operand = (text: string): string => (text === "" || (/\s/.test(text) && !/^\{[^{}]*\}$/.test(text)) ? `"${text}"` : text);

/** Synthesize the verbatim instruction for a typed spec (inverse of parseFieldSpec). */
export function buildInstruction(spec: FieldSpec): string {
  switch (spec.type) {
    case "PAGE": return ` PAGE${numFmtSwitch(spec.numFmt)} \\* MERGEFORMAT `;
    case "NUMPAGES": return ` ${spec.ofSection ? "SECTIONPAGES" : "NUMPAGES"} \\* MERGEFORMAT `;
    case "DATE": return ` DATE \\@ "${spec.format}" `;
    case "TIME": return ` TIME \\@ "${spec.format}" `;
    case "IF": return ` IF ${operand(spec.operandA)} ${spec.op} ${operand(spec.operandB)} "${textOfRuns(spec.trueRuns)}" "${textOfRuns(spec.falseRuns)}" `;
    case "REF": {
      const letter = REF_SHOW.find(([, s]) => s === spec.show)?.[0];
      return ` REF ${spec.bookmark}${letter ? ` \\${letter}` : ""} \\h `;
    }
    case "NOTEREF": return ` NOTEREF ${spec.bookmark}${spec.superscript ? " \\f" : ""} \\h `;
    case "SEQ":
      // A second word would be the name of a bookmark.
      return ` SEQ ${/\s/.test(spec.label) ? `"${spec.label.replace(/["\\]/g, "")}"` : spec.label}${spec.repeat ? " \\c" : ""} ${(numFmtSwitch(spec.numFmt) || " \\* ARABIC").trim()}` +
        `${spec.start !== undefined ? ` \\r ${spec.start}` : ""}${spec.resetLevel !== undefined ? ` \\s ${spec.resetLevel}` : ""} `;
    case "STYLEREF": {
      const letter = spec.number ? "s" : REF_SHOW.find(([, s]) => s === spec.show)?.[0];
      // A heading by its number: its name is another in a Word of another language.
      const style = spec.level || `"${(spec.style ?? "").replace(/["\\]/g, "")}"`;
      return ` STYLEREF ${style}${letter ? ` \\${letter}` : ""}${spec.last ? " \\l" : ""} `;
    }
    case "PAGEREF": return ` PAGEREF ${spec.bookmark} \\h `;
    case "MERGEFIELD": return ` MERGEFIELD ${wordFieldName(spec.name)} \\* MERGEFORMAT `;
    case "CITATION": {
      const items = itemsOf(spec).map((it, i) => {
        const says = [["\\f", it.prefix && `${it.prefix} `], ["\\s", it.suffix && `, ${it.suffix}`], ["\\p", it.locator], ["\\v", it.volume]] as const;
        const texts = says.flatMap(([sw, v]) => (v ? [` ${sw} ${quote(v)}`] : [])).join("");
        const flags = `${it.suppressAuthor ? " \\n" : ""}${it.suppressTitle ? " \\t" : ""}${it.suppressYear ? " \\y" : ""}`;
        // Word reads the language once, with the first source.
        return `${i ? "\\m " : ""}${/\s/.test(it.tag) ? quote(it.tag) : it.tag}${texts}${flags}${i ? "" : ` \\l ${spec.lcid ?? "1033"}`}`;
      });
      return ` CITATION ${items.join(" ")} `;
    }
  }
}

/** A field's text can't hold its own quotation mark. */
const quote = (text: string): string => (/[\s"\\]/.test(text) ? `"${text.replace(/"/g, "”").replace(/\\/g, "/")}"` : text);

/** ` CITATION Smith2020 \p 12 \l 1033 \m Other2019 \n `: switches belong to the source before
 *  them. */
function parseCitation(args: readonly string[]): FieldSpec | undefined {
  const items: CitationItem[] = [];
  let lcid: string | undefined;
  let it: CitationItem | undefined;
  const add = (tag: string | undefined): void => {
    if (tag) items.push((it = { tag }));
  };
  for (let i = 0; i < args.length; i++) {
    const a = args[i]!;
    const sw = /^\\([a-z*@#])$/i.exec(a)?.[1]?.toLowerCase();
    if (!sw) {
      if (!it) add(a);
      continue;
    }
    if (sw === "n" && it) it.suppressAuthor = true;
    else if (sw === "y" && it) it.suppressYear = true;
    else if (sw === "t" && it) it.suppressTitle = true;
    else if ("mlpvfs*@#".includes(sw)) {
      const v = args[++i];
      if (sw === "m") add(v);
      else if (sw === "l") lcid = v;
      else if (it && v?.trim()) {
        if (sw === "p") it.locator = v;
        else if (sw === "v") it.volume = v;
        else if (sw === "f") it.prefix = v.trim();
        else if (sw === "s") it.suffix = v.trim().replace(/^,\s*/, "");
      }
    }
  }
  return items.length ? { type: "CITATION", items, ...(lcid ? { lcid } : {}) } : undefined;
}

/** Convenience: build a field name from a spec (uppercased keyword). */
export function fieldName(spec: FieldSpec): string {
  return spec.type;
}

export { parseFieldInstruction };
