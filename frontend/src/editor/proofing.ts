// The language a text is in, and whether it is left out of spellcheck.

import { applyStylePatchToRuns, blockById, paragraphsOf, type CharStyle, type Document, type Op, type Paragraph, type Run, type RunLang } from "@cw/shared";
import type { Command } from "./state";

/** A run has three languages, one for each kind of script. */
const SLOTS: [keyof RunLang, RegExp, RegExp][] = [
  ["bidi", /^(ar|he|fa|ur|yi|ps|sd|ug|dv|syr|ckb)\b/i, /[\p{Script=Arabic}\p{Script=Hebrew}]/u],
  ["eastAsia", /^(zh|ja|ko)\b/i, /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/u],
];
const slotOf = (language: string): keyof RunLang => SLOTS.find(([, tag]) => tag.test(language))?.[0] ?? "val";

const languageOf = (run: Run): string | undefined => {
  const slot = SLOTS.find(([, , script]) => script.test(run.text))?.[0];
  return (slot && run.style.lang?.[slot]) ?? run.style.lang?.val;
};

/** Text in paragraphs, such as `getSelectedRanges()` gives. */
export type Ranges = { para: Paragraph; start: number; end: number }[];

function* runsOf(ranges: Ranges): Generator<{ para: Paragraph; run: Run; start: number; end: number }> {
  for (const { para, start, end } of ranges) {
    let at = 0;
    for (const run of para.runs) {
      const [from, to] = [Math.max(start, at), Math.min(end, at + run.text.length)];
      if (from < to) yield { para, run, start: from, end: to };
      at += run.text.length;
    }
  }
}

/** The languages a document's text says it is in, the most used first. */
export function languagesOf(doc: Document): string[] {
  const used = new Map<string, number>();
  for (const para of paragraphsOf(doc)) {
    for (const run of para.runs) {
      const language = languageOf(run);
      if (language) used.set(language, (used.get(language) ?? 0) + run.text.length);
    }
  }
  return [...used].sort((a, b) => b[1] - a[1]).map(([language]) => language);
}

export interface Proofing {
  /** Undefined if the text doesn't say, null if it says different things. */
  language: string | null | undefined;
  noProof: boolean | null;
}

export function proofingOf(ranges: Ranges): Proofing | null {
  const all = [...runsOf(ranges)].map(({ run }) => run);
  if (all.length === 0) return null;
  const same = <T>(values: T[]): T | null => (values.every((v) => v === values[0]) ? values[0]! : null);
  return { language: same(all.map(languageOf)), noProof: same(all.map((r) => r.style.noProof === true)) };
}

export function setProofing(ranges: Ranges, change: { language?: string; noProof?: boolean }): Command {
  return (state) => {
    const changed = new Map<string, Run[]>();
    for (const { para, run, start, end } of runsOf(ranges)) {
      if (blockById(state.doc, para.id) !== para) continue;
      const patch: Partial<CharStyle> = {};
      if (change.language !== undefined && run.style.lang?.[slotOf(change.language)] !== change.language) patch.lang = { ...run.style.lang, [slotOf(change.language)]: change.language };
      if (change.noProof !== undefined && (run.style.noProof === true) !== change.noProof) patch.noProof = change.noProof;
      if (Object.keys(patch).length > 0) changed.set(para.id, applyStylePatchToRuns(changed.get(para.id) ?? para.runs, start, end, patch));
    }
    if (changed.size === 0) return null;
    return { ops: [...changed].map(([blockId, runs]): Op => ({ type: "setRuns", blockId, runs })), selectionAfter: state.selection, origin: "command" };
  };
}
