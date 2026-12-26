// A letter for one recipient: the document with its merge fields replaced by what is in the
// recipient's row, and the conditions (IF) around them settled. The document itself stays
// as it is, and what has no field in it is shared with the result.

import { evaluateIf, withMergeValues, formatFieldDate, parseFieldSpec } from "../fieldEval";
import { parseFieldInstruction, splitMergeFields, type ParsedFieldInstruction } from "../fields";
import { BAND_CONTAINERS } from "../model/document";
import type { Block, CharStyle, Document, FieldDef, Paragraph, Run, SectionPatch, ShapeBlock, TableBlock } from "../model/document";
import type { DocPosition } from "../model/position";
import { mergeKey } from "./recipients";
import { soundDocument } from "../sound";

/** The names of the columns that a field asks for. */
function namesIn(def: FieldDef): string[] {
  if (def.spec?.type === "MERGEFIELD") return typeof def.spec.name === "string" ? [def.spec.name] : [];
  if (def.spec?.type !== "IF" || typeof def.instruction !== "string") return [];
  return splitMergeFields(def.instruction).flatMap((part, i) => (i % 2 ? [parseFieldInstruction(part).args[0] ?? ""] : []));
}

/** A field that is different for each recipient. */
export const isMergeField = (def: FieldDef | undefined): boolean => !!def && namesIn(def).length > 0;

/** Word's own blocks for a greeting and an address, which need to know what each column means. */
const COMPOSED = new Set(["ADDRESSBLOCK", "GREETINGLINE"]);

/** What a document asks of the list of recipients. */
export function mergeFieldsOf(model: Document): { names: string[]; composed: boolean } {
  const doc = soundDocument(model);
  const used = usedFields(doc);
  const names = new Map<string, string>();
  let composed = false;
  for (const def of Object.values(doc.fields ?? {})) {
    if (!used.has(def.id)) continue; // a field that was deleted leaves its definition
    composed ||= COMPOSED.has(def.name);
    for (const name of namesIn(def)) if (!names.has(mergeKey(name))) names.set(mergeKey(name), name);
  }
  return { names: [...names.values()], composed };
}

function usedFields(doc: Document): Set<string> {
  const used = new Set<string>();
  const runs = (p: Paragraph): Paragraph => {
    for (const r of p.runs) if (r.style.fieldId) used.add(r.style.fieldId);
    return p;
  };
  mapDocument(doc, runs);
  return used;
}

const cap = (word: string): string => word.charAt(0).toUpperCase() + word.slice(1);
const CASES: Record<string, (text: string) => string> = {
  UPPER: (t) => t.toUpperCase(),
  LOWER: (t) => t.toLowerCase(),
  FIRSTCAP: cap,
  CAPS: (t) => t.replace(/\S+/g, cap),
};

/** `\# "$ #,##0.00"`: the number of decimals, a mark for thousands and what is around it. */
function formatNumber(value: string, picture: string): string {
  const parts = /^([^#0]*)([#0](?:[#0,. ]*[#0])?)(.*)$/s.exec(picture);
  const n = Number(value.replace(/[\s,](?=\d{3}(?:\D|$))/g, ""));
  if (!parts || value.trim() === "" || !Number.isFinite(n)) return value;
  const decimals = Math.min(20, /\.([#0]*)$/.exec(parts[2]!)?.[1]!.length ?? 0); // no browser writes more
  return parts[1]! + n.toLocaleString("en-US", { minimumFractionDigits: decimals, maximumFractionDigits: decimals, useGrouping: parts[2]!.includes(",") }) + parts[3]!;
}

/** What a field makes of a value, by the switches in its instruction. */
export function formatMergeValue(field: ParsedFieldInstruction, value: string): string {
  if (value === "") return "";
  let out = value;
  let [before, after] = ["", ""];
  for (let i = 1; i < field.args.length; i++) {
    const sw = /^\\([*#@bf])(.*)$/i.exec(field.args[i]!);
    if (!sw) continue;
    const arg = sw[2] || field.args[++i] || "";
    const kind = sw[1]!.toLowerCase();
    if (kind === "b") before = arg;
    else if (kind === "f") after = arg;
    else if (kind === "*") out = CASES[arg.toUpperCase()]?.(out) ?? out;
    else if (kind === "#") out = formatNumber(out, arg);
    else {
      const day = /^(\d{4})-(\d\d)-(\d\d)$/.exec(out); // any other date could be read in two ways
      if (day) out = formatFieldDate(new Date(+day[1]!, +day[2]! - 1, +day[3]!), arg);
    }
  }
  return before + out + after;
}

/** A piece of a paragraph: `old` is where it was. What came from a field has no inside. */
interface Piece {
  text: string;
  style: CharStyle;
  old: number;
  filled: boolean;
}

const isObject = (s: CharStyle): boolean => !!(s.footnoteRef || s.endnoteRef || s.equation || s.symbol);

/** The document as `row` has it. `n` counts the letters that are made of the same document:
 *  what changes gets a revision of its own, so that a layout engine can be used for all. */
export function fillDocument(model: Document, fields: readonly string[], row: readonly string[], n = 0): Document {
  const doc = soundDocument(model);
  const values = new Map(fields.map((name, i) => [mergeKey(name), row[i] ?? ""]));
  const results = new Map<string, string>();
  for (const def of Object.values(doc.fields ?? {})) {
    // What asks for a column that isn't there stays, so that it is seen.
    const names = namesIn(def);
    if (names.length === 0 || names.some((name) => !values.has(mergeKey(name)))) continue;
    const valueOf = (f: ParsedFieldInstruction): string => formatMergeValue(f, values.get(mergeKey(f.args[0] ?? "")) ?? "");
    const parsed = parseFieldInstruction(def.instruction);
    if (def.spec!.type === "MERGEFIELD") results.set(def.id, valueOf(parsed));
    else {
      const spec = parseFieldSpec(parsed, {} as CharStyle);
      if (spec?.type === "IF") results.set(def.id, evaluateIf(withMergeValues(spec, valueOf)).map((r) => r.text).join(""));
    }
  }
  if (results.size === 0) return doc;

  const moved = new Map<string, (offset: number) => number>();
  const fillParagraph = (p: Paragraph): Paragraph | null => {
    if (!p.runs.some((r) => r.style.fieldId !== undefined && results.has(r.style.fieldId))) return p;
    // Lines, each with the break that ends it. A line that had only fields and now has nothing goes.
    const lines: Piece[][] = [[]];
    const add = (text: string, style: CharStyle, old: number, filled: boolean): void => {
      text.split("\v").forEach((part, i) => {
        if (i > 0) {
          lines[lines.length - 1]!.push({ text: "\v", style, old, filled });
          lines.push([]);
          if (!filled) old++;
        }
        lines[lines.length - 1]!.push({ text: part, style, old, filled });
        if (!filled) old += part.length;
      });
    };
    let at = 0;
    for (let i = 0; i < p.runs.length; ) {
      const r = p.runs[i]!;
      const id = r.style.fieldId;
      const result = id === undefined ? undefined : results.get(id);
      const from = at;
      if (result === undefined) {
        add(r.text, r.style, from, false);
        at += r.text.length;
        i++;
        continue;
      }
      for (; i < p.runs.length && p.runs[i]!.style.fieldId === id; i++) at += p.runs[i]!.text.length;
      const { fieldId: _, ...style } = r.style;
      add(result.replace(/\n/g, "\v"), style, from, true);
    }
    const blank = (line: Piece[]): boolean => line.some((x) => x.filled) && line.every((x) => x.text.trim() === "" && !isObject(x.style));
    const kept = lines.filter((line) => !blank(line));
    if (kept.length === 0 && !p.style.sectionBreak && !p.style.pageBreakBefore && !p.style.columnBreakBefore) return null;
    // The last line has no break after it, also if it wasn't the last before.
    const end = kept[kept.length - 1];
    if (end && end !== lines[lines.length - 1] && end[end.length - 1]?.text === "\v") end.pop();
    const pieces = kept.flat();
    const runs: Run[] = [];
    const places: [old: number, now: number, length: number][] = [];
    let now = 0;
    for (const x of pieces) {
      places.push([x.old, now, x.filled ? 0 : x.text.length]);
      now += x.text.length;
      const last = runs[runs.length - 1];
      if (last && last.style === x.style) last.text += x.text;
      else if (x.text !== "" || isObject(x.style)) runs.push({ text: x.text, style: x.style });
    }
    if (runs.length === 0) {
      const { fieldId: _, ...style } = p.runs[0]!.style;
      runs.push({ text: "", style });
    }
    moved.set(p.id, (offset) => {
      if (offset >= at) return now;
      let to = 0;
      for (const [old, start, length] of places) if (old <= offset) to = start + Math.min(offset - old, length);
      return to;
    });
    return { ...p, revision: p.revision + 1 + n, runs };
  };

  const out = mapDocument(doc, fillParagraph, 1 + n);
  if (doc.bookmarks) {
    const ids = blockIds(out);
    const place = (pos: DocPosition): DocPosition => {
      const to = moved.get(pos.blockId);
      return to ? { ...pos, offset: to(pos.offset) } : pos;
    };
    out.bookmarks = Object.fromEntries(
      Object.entries(doc.bookmarks)
        .filter(([, range]) => ids.has(range.start.blockId) && ids.has(range.end.blockId))
        .map(([name, range]) => [name, { ...range, start: place(range.start), end: place(range.end) }]),
    );
  }
  out.fields = Object.fromEntries(Object.entries(doc.fields!).filter(([id]) => !results.has(id)));
  if (Object.keys(out.fields).length === 0) delete out.fields;
  return out;
}

function blockIds(doc: Document): Set<string> {
  const ids = new Set<string>();
  const visit = (blocks: readonly Block[]): void => {
    for (const b of blocks) {
      ids.add(b.id);
      if (b.kind === "table") for (const row of b.rows) for (const cell of row.cells) visit(cell.blocks);
    }
  };
  visit(doc.blocks);
  for (const key of BAND_CONTAINERS) visit(doc.section[key] ?? []);
  for (const note of [...Object.values(doc.footnotes ?? {}), ...Object.values(doc.endnotes ?? {})]) visit(note);
  return ids;
}

/** The document with every paragraph of it changed by `fn`, or gone (null) if another one is
 *  left beside it. What stays the same is the same object; what holds a change is `step`
 *  revisions on. */
export function mapDocument(doc: Document, fn: (p: Paragraph) => Paragraph | null, step = 1): Document {
  const list = <T extends Block>(blocks: T[]): T[] => {
    const out: T[] = [];
    let changed = false;
    for (const b of blocks) {
      const to = block(b) as T | null;
      changed ||= to !== b;
      if (to) out.push(to);
    }
    if (!changed) return blocks;
    const last = blocks[blocks.length - 1]!;
    // A cell, a note and a page need a paragraph.
    if (!out.some((b) => b.kind === "paragraph") && last.kind === "paragraph") {
      const { fieldId: _, ...style } = last.runs[0]!.style;
      out.push({ ...last, revision: last.revision + step, runs: [{ text: "", style }] });
    }
    return out;
  };
  const block = (b: Block): Block | null => {
    if (b.kind === "paragraph") {
      const to = fn(b);
      const brk = to?.style.sectionBreak;
      const props = brk && section(brk.props);
      return to && brk && props !== brk.props ? { ...to, style: { ...to.style, sectionBreak: { ...brk, props: props! } } } : to;
    }
    if (b.kind === "shape") return shape(b);
    if (b.kind !== "table") return b;
    let changed = false;
    const rows: TableBlock["rows"] = b.rows.map((row) => ({
      ...row,
      cells: row.cells.map((cell) => {
        const blocks = list(cell.blocks);
        if (blocks === cell.blocks) return cell;
        changed = true;
        return { ...cell, blocks };
      }),
    }));
    return changed ? { ...b, revision: b.revision + step, rows } : b;
  };
  const shape = (b: ShapeBlock): ShapeBlock => {
    const blocks = b.text && list(b.text.blocks);
    const children = b.group?.children.map((c) => {
      const to = shape(c.shape);
      return to === c.shape ? c : { ...c, shape: to };
    });
    const regrouped = !!children?.some((c, i) => c !== b.group!.children[i]);
    if (blocks === b.text?.blocks && !regrouped) return b;
    return {
      ...b,
      revision: b.revision + step,
      ...(blocks ? { text: { ...b.text, blocks } } : {}),
      ...(regrouped ? { group: { ...b.group!, children: children! } } : {}),
    };
  };
  const section = <T extends SectionPatch>(props: T): T => {
    const bands: Partial<SectionPatch> = {};
    for (const key of BAND_CONTAINERS) {
      const band = props[key];
      const to = band && list(band);
      if (to !== band) bands[key] = to!;
    }
    return Object.keys(bands).length ? { ...props, ...bands } : props;
  };
  const notes = (all: Record<string, Paragraph[]> | undefined): Record<string, Paragraph[]> | undefined =>
    all && Object.fromEntries(Object.entries(all).map(([id, note]) => [id, list(note)]));
  const [footnotes, endnotes] = [notes(doc.footnotes), notes(doc.endnotes)];
  return { ...doc, blocks: list(doc.blocks), section: section(doc.section), ...(footnotes ? { footnotes } : {}), ...(endnotes ? { endnotes } : {}) };
}
