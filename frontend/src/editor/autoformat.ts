// What the editor changes by itself while somebody types. The typed text goes in first
// and the change is a step of its own, so that Ctrl+Z gives back what was typed.

import {
  applyOp,
  applyStylePatchToRuns,
  blockById,
  DEFAULT_NUMBER_LIST_ID,
  defaultListDefinition,
  freshId,
  numberListDefinition,
  paragraphsOf,
  textOfRuns,
  type CharStyle,
  type DocPosition,
  type DocSelection,
  type Op,
  type Paragraph,
} from "@cw/shared";
import { applyHeading, applyListStyleCmd, toggleList } from "./commands";
import { addressAtEnd } from "./links";
import type { Command } from "./state";

export const AUTOFORMAT_RULES = ["quotes", "dashes", "symbols", "fractions", "ordinals", "links", "lists", "headings", "lines"] as const;
export type AutoformatRule = (typeof AUTOFORMAT_RULES)[number];

/** Off until somebody turns them on: they get in the way of plain writing. */
const OFF: readonly AutoformatRule[] = ["ordinals", "headings"];
export const isOnByDefault = (rule: AutoformatRule): boolean => !OFF.includes(rule);

const FRACTIONS: Record<string, string> = { "1/2": "½", "1/4": "¼", "3/4": "¾" };
const caretAt = (at: DocPosition): DocSelection => ({ anchor: at, focus: at });

/** Replace a stretch of the paragraph's text, which keeps its formatting. */
const replace =
  (blockId: string, start: number, end: number, text: string): Command =>
  (state) => {
    const caret = state.selection?.focus;
    if (!caret) return null;
    const shift = caret.blockId === blockId && caret.offset >= end ? text.length - (end - start) : 0;
    const ops: Op[] = [{ type: "insertText", at: { blockId, offset: end }, text }];
    if (end > start) ops.push({ type: "deleteRange", blockId, start, end });
    return { ops, selectionAfter: caretAt({ ...caret, offset: caret.offset + shift }), origin: "command" };
  };

const restyle =
  (block: Paragraph, start: number, end: number, patch: Partial<CharStyle>): Command =>
  (state) => ({
    ops: [{ type: "setRuns", blockId: block.id, runs: applyStylePatchToRuns(block.runs, start, end, patch) }],
    selectionAfter: state.selection,
    origin: "command",
  });

/** Several commands as one step; nothing happens if one of them can't. */
export const inOneStep =
  (...commands: Command[]): Command =>
  (state) => {
    const ops: Op[] = [];
    let { doc, selection } = state;
    for (const command of commands) {
      const t = command({ doc, selection });
      if (!t) return null;
      ops.push(...t.ops);
      doc = t.ops.reduce((d, op) => applyOp(d, op).doc, doc);
      selection = t.selectionAfter;
    }
    return { ops, selectionAfter: selection, origin: "command" };
  };

/** "3)" starts a list at 3; only the first list of the document can share the button's. */
function startNumbers(start: number, suffix: string): Command {
  return (state) => {
    const first = !paragraphsOf(state.doc).some((p) => p.style.list?.listId === DEFAULT_NUMBER_LIST_ID);
    if (start === 1 && suffix === "." && first) return toggleList("decimal")(state);
    const def = suffix === "." ? { ...defaultListDefinition("decimal"), id: `list-${freshId()}` } : numberListDefinition(`list-${freshId()}`, "decimal", suffix);
    return applyListStyleCmd({ ...def, levels: def.levels.map((l, i) => (i === 0 ? { ...l, start } : l)) })(state);
  };
}

/** What follows from `typed`, which now stands before `at`; "\n" for a new paragraph,
 *  with `at` the end of the one before it. Null for nothing. */
export function autoformat(typed: string, at: DocPosition, isOn: (rule: AutoformatRule) => boolean): Command {
  return (state) => {
    const block = blockById(state.doc, at.blockId);
    if (!block) return null;
    const { id, style } = block;
    const newLine = typed === "\n";
    const from = newLine ? at.offset : at.offset - typed.length;
    const before = textOfRuns(block.runs).slice(0, from);

    if (isOn("quotes") && (typed === '"' || typed === "'")) {
      const opens = /(^|[\s([{‘“—-])$/.test(before);
      return replace(id, from, at.offset, typed === '"' ? (opens ? "“" : "”") : opens ? "‘" : "’")(state);
    }
    if (isOn("dashes")) {
      // Not at the start of a paragraph, where "---" is on its way to a line.
      if (typed === "-" && /[^-]-$/.test(before)) return replace(id, from - 1, at.offset, "—")(state);
      if (typed === " " && before === "--") return replace(id, 0, 2, "—")(state);
    }
    if (isOn("symbols")) {
      if (typed === ">" && /[-—]$/.test(before)) return replace(id, from - 1, at.offset, "→")(state);
      const sign = typed === ")" ? /\((c|r|tm)$/i.exec(before) : null;
      if (sign) return replace(id, sign.index, at.offset, { c: "©", r: "®", tm: "™" }[sign[1]!.toLowerCase() as "c" | "r" | "tm"])(state);
    }

    if (typed === " " && !style.list) {
      const start = (command: Command): Command => inOneStep(replace(id, 0, at.offset, ""), command);
      const heading = isOn("headings") ? /^#{1,6}$/.exec(before)?.[0].length : undefined;
      if (heading) return start(applyHeading(heading))(state);
      if (isOn("lists")) {
        if (before === "-" || before === "*") return start(toggleList("bullet"))(state);
        const number = /^(\d{1,3})([.)])$/.exec(before);
        if (number) return start(startNumbers(Number(number[1]), number[2]!))(state);
      }
    }
    if (newLine && isOn("lines") && /^(-{3,}|_{3,}|\*{3,})$/.test(before) && !style.list) {
      const { selection } = state;
      return {
        ops: [
          { type: "deleteRange", blockId: id, start: 0, end: before.length },
          { type: "setParaStyle", blockId: id, patch: { borders: { ...style.borders, bottom: { color: "#808080", widthPx: 1 } } } },
        ],
        selectionAfter: selection,
        origin: "command",
      };
    }

    const wordEnds = newLine || typed === " " || typed === "\v";
    if (isOn("links") && wordEnds) {
      const found = addressAtEnd(before);
      if (found && !linked(block, found.start, found.end)) return restyle(block, found.start, found.end, { link: found.url })(state);
    }
    if (wordEnds || /^[.,;:!?)]$/.test(typed)) {
      const fraction = isOn("fractions") ? /(?:^|[\s(])([13]\/[24])$/.exec(before)?.[1] : undefined;
      if (fraction && FRACTIONS[fraction]) return replace(id, from - 3, from, FRACTIONS[fraction])(state);
      const ordinal = isOn("ordinals") ? /(?:^|[\s(])(?:\d*1st|\d*2nd|\d*3rd|\d*[04-9]th|\d*1[1-3]th)$/.test(before) : false;
      if (ordinal) return restyle(block, from - 2, from, { verticalAlign: "super" })(state);
    }
    return null;
  };
}

/** Whether a part of this stretch is a link already. */
function linked(block: Paragraph, start: number, end: number): boolean {
  let at = 0;
  return block.runs.some((r) => {
    const from = at;
    at += r.text.length;
    return r.style.link !== undefined && from < end && at > start;
  });
}
