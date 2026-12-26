// What the list of changes says about each of them.

import { everyBlock, type CharStyle, type CompareChange, type CompareSide, type Comparison, type Document, type ParaStyle } from "@cw/shared";

export interface ChangeText {
  /** "Added", "Moved", … */
  title: string;
  /** Where, if that isn't the text itself: "in the header". */
  where: string;
  before: string;
  after: string;
  /** What was done to the look of `after`. */
  detail: string;
}

const TITLES: Record<CompareChange["kind"], string> = { insert: "Added", delete: "Removed", replace: "Replaced", format: "Formatting", move: "Moved", other: "Changed" };
const WHERE: Record<CompareChange["where"], string> = { body: "", header: "in the header", footer: "in the footer", footnote: "in a footnote", endnote: "in an endnote" };
const WHAT: Record<NonNullable<CompareChange["what"]>, string> = {
  tableFormat: "How the table looks",
  objectFormat: "Size, place or look of a picture or shape",
  pageSetup: "Page setup, such as margins or paper size",
  contents: "The table of contents",
  watermark: "The watermark",
};
const OBJECTS: Record<string, string> = { image: "a picture", table: "a table", shape: "a shape", equation: "a formula", custom: "an object" };

export function describeChanges(c: Comparison): ChangeText[] {
  const kinds = new Map<string, string>();
  for (const b of everyBlock(c.doc.blocks)) if (b.kind !== "paragraph") kinds.set(b.id, OBJECTS[b.kind]!);
  // For what has no text of its own.
  const things: Partial<Record<CompareSide, string>>[] = c.changes.map(() => ({}));
  for (const m of c.marks) {
    if (!("side" in m)) continue;
    const thing = m.type === "block" ? (kinds.get(m.blockId) ?? "an object") : m.type === "row" ? "an empty row" : m.type === "paragraph" ? "a paragraph break" : undefined;
    if (thing && (m.type !== "paragraph" || !things[m.change]![m.side])) things[m.change]![m.side] = thing;
  }
  return c.changes.map((change, i) => {
    const text = (s: string, side: CompareSide): string => {
      const line = s.replace(/￼/g, "").replace(/\s*\n\s*/g, " ¶ ").replace(/\s+/g, " ").trim();
      return line.replace(/[¶ ]/g, "") === "" ? (things[i]![side] ? `(${things[i]![side]})` : "") : line;
    };
    const look = [...charChanges(change.text), ...paraChanges(change.paragraph, c.doc)];
    return {
      title: TITLES[change.kind],
      where: WHERE[change.where],
      before: text(change.before, "del"),
      after: text(change.after, "ins"),
      detail: change.what ? WHAT[change.what] : look.join(", "),
    };
  });
}

const pt = (px: unknown): string => `${Math.round((Number(px) || 0) * 0.75 * 10) / 10} pt`;
const family = (v: unknown): string => String(v).split(",")[0]!.replace(/["']/g, "").trim();

type Pair<T> = { before: Partial<T>; after: Partial<T> } | undefined;

function charChanges(change: Pair<CharStyle>): string[] {
  if (!change) return [];
  const { before, after } = change;
  const out = new Set<string>();
  for (const key of new Set([...Object.keys(before), ...Object.keys(after)]) as Set<keyof CharStyle>) {
    const [was, now] = [before[key], after[key]];
    const flag = (name: string): string => (now ? name : `not ${name}`);
    switch (key) {
      case "bold": case "italic": out.add(flag(key)); break;
      case "underline": out.add(flag("underlined")); break;
      case "strikethrough": case "doubleStrikethrough": out.add(flag("struck through")); break;
      case "hidden": out.add(flag("hidden")); break;
      case "fontFamily": out.add(was && now ? `${family(was)} → ${family(now)}` : "font"); break;
      case "fontSizePx": out.add(was && now ? `${pt(was)} → ${pt(now)}` : "size"); break;
      case "color": out.add("text color"); break;
      case "highlightColor": case "highlightCleared": out.add("highlight"); break;
      case "verticalAlign": out.add(now === "super" ? "superscript" : now === "sub" ? "subscript" : "on the line"); break;
      case "link": out.add(now ? (was ? "another link" : "link added") : "link removed"); break;
      case "letterSpacingPx": out.add("letter spacing"); break;
      default: out.add("other text formatting");
    }
  }
  return [...out];
}

function paraChanges(change: Pair<ParaStyle>, doc: Document): string[] {
  if (!change) return [];
  const { before, after } = change;
  const out = new Set<string>();
  const style = (id: string | undefined): string => (id && doc.stylesheet?.styles.find((s) => s.id === id)?.name) || "Normal";
  for (const key of new Set([...Object.keys(before), ...Object.keys(after)]) as Set<keyof ParaStyle>) {
    switch (key) {
      case "align": out.add(`aligned ${before.align ?? "left"} → ${after.align ?? "left"}`); break;
      case "namedStyle": out.add(`style ${style(before.namedStyle)} → ${style(after.namedStyle)}`); break;
      case "lineHeight": case "lineRule": case "lineHeightPx": out.add("line spacing"); break;
      case "spaceBeforePx": case "spaceAfterPx": case "contextualSpacing": out.add("space around the paragraph"); break;
      case "indentLeftPx": case "indentRightPx": case "indentFirstLinePx": out.add("indent"); break;
      case "list": case "listCleared": out.add(after.list ? (before.list ? "list level or kind" : "now a list item") : "no longer a list item"); break;
      case "borders": case "bordersCleared": out.add("borders"); break;
      case "shading": case "shadingCleared": out.add("shading"); break;
      case "tabStops": out.add("tab stops"); break;
      case "pageBreakBefore": out.add(after.pageBreakBefore ? "starts a new page" : "no page break before"); break;
      case "sectionBreak": out.add("section break"); break;
      default: out.add("other paragraph formatting");
    }
  }
  return [...out];
}
