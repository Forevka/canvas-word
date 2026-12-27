// All letters in one document, each a section (or more) of its own that starts on a new
// page and counts its pages from the start.

import { DEFAULT_CHAR_STYLE, DEFAULT_PARA_STYLE } from "../model/defaults";
import { BAND_CONTAINERS } from "../model/document";
import type { BandContainer, Block, Document, FieldDef, SectionPatch, SectionProps } from "../model/document";
import { foldRegistries, reconcileSource } from "../model/merge";
import { freshId } from "../ids";
import { buildInstruction } from "../fieldEval";
import { displayDocument } from "../display";
import { mapDocument } from "./fill";
import { isDerivedField } from "../references";

/** `letters` are made of one document by fillDocument. */
export function combineLetters(letters: Iterable<Document>): Document | undefined {
  let all: Document | undefined;
  let last: SectionProps | undefined;
  let common: SectionProps | undefined;
  const personal = new Set<BandContainer>();
  const blocks: Block[] = [];
  let simple = true; // no letter has more than one section
  /** Headers and footers that a section got from the end of its letter. */
  const inherited: { props: SectionPatch; keys: BandContainer[] }[] = [];
  const inherit = (props: SectionPatch, section: SectionProps): SectionPatch => {
    const keys = BAND_CONTAINERS.filter((key) => !props[key] && section[key]);
    for (const key of keys) props[key] = section[key]!;
    inherited.push({ props, keys });
    return props;
  };

  for (const each of letters) {
    const letter = withCitationsAsText(each);
    common ??= letter.section;
    simple &&= !letter.blocks.some((b) => b.kind === "paragraph" && b.style.sectionBreak);
    for (const key of BAND_CONTAINERS) if (letter.section[key] !== common[key]) personal.add(key);
    let [own, section] = [letter.blocks, letter.section];
    if (all) {
      const r = reconcileSource(all, letter);
      restartCaptions(r.sourceBlocks, r.fields);
      all = foldRegistries(all, r, letter.section, []);
      [own, section] = [r.sourceBlocks, r.sourceSection];
    } else all = { ...letter, blocks: [] };
    if (last) endSection(blocks, last, inherit);

    let start = 1 as number | undefined; // for the first section of the letter
    for (const b of own) {
      const brk = b.kind === "paragraph" ? b.style.sectionBreak : undefined;
      if (b.kind !== "paragraph" || !brk) {
        blocks.push(b);
        continue;
      }
      const props = inherit({ ...brk.props }, section);
      const type = start !== undefined && brk.type === "continuous" ? "nextPage" : brk.type;
      if (start !== undefined) props.pageNumberStart ??= start;
      start = undefined;
      blocks.push({ ...b, style: { ...b.style, sectionBreak: { type, props } } });
    }
    last = start === undefined ? section : { ...section, pageNumberStart: section.pageNumberStart ?? start };
    if (start !== undefined && last.breakType === "continuous") delete last.breakType;
  }

  if (!all || !common || !last) return undefined;
  // A header that is the same in all letters is there once, for the whole document.
  const section = { ...last };
  for (const key of BAND_CONTAINERS) if (common[key] && !personal.has(key)) section[key] = common[key];
  for (const { props, keys } of inherited) for (const key of keys) if (!personal.has(key)) delete props[key];
  if (simple) for (const props of [section, ...inherited.map((i) => i.props)]) for (const key of BAND_CONTAINERS) if (props[key]) props[key] = countOwnPages(props[key]);
  return { ...all, blocks, section };
}

/** Each letter numbers and lists its own sources. Nothing says so of a part of a document, here
 *  or in Word, so in all of them together that is text. */
function withCitationsAsText(letter: Document): Document {
  const cites = (id: string | undefined): boolean => id !== undefined && letter.fields?.[id]?.spec?.type === "CITATION";
  const { doc, entries } = displayDocument(letter);
  if (entries.size === 0 && !Object.keys(letter.fields ?? {}).some(cites)) return letter;
  const out = mapDocument(doc, (p) => (p.runs.some((r) => cites(r.style.fieldId))
    ? { ...p, runs: p.runs.map((r) => (cites(r.style.fieldId) ? { ...r, style: { ...r.style, fieldId: undefined } } : r)) }
    : p));
  out.fields = Object.fromEntries(Object.entries(letter.fields ?? {}).filter(([id]) => !cites(id)));
  return out;
}

/** The captions of a letter count from 1, not on from those of the letter before. */
function restartCaptions(blocks: readonly Block[], fields: Record<string, FieldDef>, seen = new Set<string>()): void {
  for (const b of blocks) {
    if (b.kind === "table") for (const row of b.rows) for (const cell of row.cells) restartCaptions(cell.blocks, fields, seen);
    else if (b.kind === "shape") restartCaptions(b.text?.blocks ?? [], fields, seen);
    else if (b.kind === "paragraph") {
      for (const { style } of b.runs) {
        const def = style.fieldId !== undefined ? fields[style.fieldId] : undefined;
        if (def?.spec?.type !== "SEQ" || !isDerivedField(def.spec) || seen.has(def.spec.label.toLowerCase())) continue;
        seen.add(def.spec.label.toLowerCase());
        const spec = { ...def.spec, start: def.spec.start ?? 1 };
        fields[def.id] = { ...def, spec, instruction: buildInstruction(spec) };
      }
    }
  }
}

/** "Page 1 of 2" means the pages of the letter, which is a section. */
function countOwnPages(blocks: Block[]): Block[] {
  if (!JSON.stringify(blocks).includes("{pages}")) return blocks;
  return blocks.map((b) => {
    if (b.kind === "table") return { ...b, rows: b.rows.map((row) => ({ ...row, cells: row.cells.map((c) => ({ ...c, blocks: countOwnPages(c.blocks) })) })) };
    if (b.kind !== "paragraph" || !b.runs.some((r) => r.text.includes("{pages}"))) return b;
    return { ...b, runs: b.runs.map((r) => ({ ...r, text: r.text.replace(/\{pages\}/g, "{sectionpages}") })) };
  });
}

/** Lets the letter that `blocks` end with end there: its last paragraph closes the section. */
function endSection(blocks: Block[], section: SectionProps, inherit: (props: SectionPatch, section: SectionProps) => SectionPatch): void {
  const props = inherit(
    {
      ...(section.pageNumberStart !== undefined ? { pageNumberStart: section.pageNumberStart } : {}),
      ...(section.pageNumberFormat ? { pageNumberFormat: section.pageNumberFormat } : {}),
      ...(section.lineNumbering ? { lineNumbering: section.lineNumbering } : {}),
      ...(section.carried ? { carried: section.carried } : {}),
    },
    section,
  );
  let end = blocks[blocks.length - 1];
  if (end?.kind !== "paragraph" || end.style.sectionBreak) {
    // After a table or a picture, a paragraph so small that it doesn't need a page of its own.
    end = { kind: "paragraph", id: freshId(), revision: 0, runs: [{ text: "", style: { ...DEFAULT_CHAR_STYLE, fontSizePx: 1 } }], style: { ...DEFAULT_PARA_STYLE, lineHeight: 1 } };
    blocks.push(end);
  }
  blocks[blocks.length - 1] = { ...end, style: { ...end.style, sectionBreak: { type: section.breakType ?? "nextPage", props } } };
}
