// What the list of changes says about each of them.

import { styleTitle } from "../texts/styleTitle";
import { everyBlock, type CharStyle, type CompareChange, type CompareSide, type Comparison, type Document, type ParaStyle } from "@cw/shared";
import { say } from "../texts/en/compare";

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

const TITLES = { insert: "compare.added", delete: "compare.removed", replace: "compare.replaced", format: "compare.formatting", move: "compare.moved", other: "compare.changed" } as const satisfies Record<CompareChange["kind"], string>;
const WHERE = { body: "", header: "compare.inHeader", footer: "compare.inFooter", footnote: "compare.inFootnote", endnote: "compare.inEndnote" } as const satisfies Record<CompareChange["where"], string>;
const WHAT = {
  tableFormat: "compare.tableLook",
  objectFormat: "compare.objectLook",
  pageSetup: "compare.pageSetup",
  contents: "compare.contents",
  watermark: "compare.watermark",
} as const satisfies Record<NonNullable<CompareChange["what"]>, string>;
const OBJECTS = { image: "compare.aPicture", table: "compare.aTable", shape: "compare.aShape", equation: "compare.aFormula", custom: "compare.anObject" } as const;
type Thing = (typeof OBJECTS)[keyof typeof OBJECTS] | "compare.emptyRow" | "compare.paragraphBreak";

export function describeChanges(c: Comparison): ChangeText[] {
  const kinds = new Map<string, Thing>();
  for (const b of everyBlock(c.doc.blocks)) if (b.kind !== "paragraph") kinds.set(b.id, OBJECTS[b.kind]!);
  // For what has no text of its own.
  const things: Partial<Record<CompareSide, Thing>>[] = c.changes.map(() => ({}));
  for (const m of c.marks) {
    if (!("side" in m)) continue;
    const thing = m.type === "block" ? (kinds.get(m.blockId) ?? "compare.anObject") : m.type === "row" ? "compare.emptyRow" : m.type === "paragraph" ? "compare.paragraphBreak" : undefined;
    if (thing && (m.type !== "paragraph" || !things[m.change]![m.side])) things[m.change]![m.side] = thing;
  }
  return c.changes.map((change, i) => {
    const text = (s: string, side: CompareSide): string => {
      const thing = things[i]![side];
      const line = s.replace(/￼/g, "").replace(/\s*\n\s*/g, " ¶ ").replace(/\s+/g, " ").trim();
      return line.replace(/[¶ ]/g, "") === "" ? (thing ? `(${say(thing)})` : "") : line;
    };
    const look = [...charChanges(change.text), ...paraChanges(change.paragraph, c.doc)];
    return {
      title: say(TITLES[change.kind]),
      where: change.where === "body" ? "" : say(WHERE[change.where]),
      before: text(change.before, "del"),
      after: text(change.after, "ins"),
      detail: change.what ? say(WHAT[change.what]) : look.join(", "),
    };
  });
}

const pt = (px: unknown): string => say("compare.points", { size: Math.round((Number(px) || 0) * 0.75 * 10) / 10 });
const family = (v: unknown): string => String(v).split(",")[0]!.replace(/["']/g, "").trim();

/** With a text for having it, and one for not having it any more. */
type Flag = "bold" | "italic" | "underlined" | "struckThrough" | "hidden";
type Pair<T> = { before: Partial<T>; after: Partial<T> } | undefined;

function charChanges(change: Pair<CharStyle>): string[] {
  if (!change) return [];
  const { before, after } = change;
  const out = new Set<string>();
  for (const key of new Set([...Object.keys(before), ...Object.keys(after)]) as Set<keyof CharStyle>) {
    const [was, now] = [before[key], after[key]];
    const flag = (key: Flag): string => say(now ? `compare.${key}` : `compare.${key}Off`);
    switch (key) {
      case "bold": case "italic": out.add(flag(key)); break;
      case "underline": out.add(flag("underlined")); break;
      case "strikethrough": case "doubleStrikethrough": out.add(flag("struckThrough")); break;
      case "hidden": out.add(flag("hidden")); break;
      case "fontFamily": out.add(was && now ? `${family(was)} → ${family(now)}` : say("compare.font")); break;
      case "fontSizePx": out.add(was && now ? `${pt(was)} → ${pt(now)}` : say("compare.size")); break;
      case "color": out.add(say("compare.textColor")); break;
      case "highlightColor": case "highlightCleared": out.add(say("compare.highlight")); break;
      case "verticalAlign": out.add(now === "super" ? say("compare.superscript") : now === "sub" ? say("compare.subscript") : say("compare.onTheLine")); break;
      case "link": out.add(now ? (was ? say("compare.anotherLink") : say("compare.linkAdded")) : say("compare.linkRemoved")); break;
      case "letterSpacingPx": out.add(say("compare.letterSpacing")); break;
      default: out.add(say("compare.otherText"));
    }
  }
  return [...out];
}

const SIDES = { left: "compare.left", center: "compare.center", right: "compare.right", justify: "compare.justify" } as const;
const side = (align: ParaStyle["align"] = "left"): string => say(SIDES[align]);

function paraChanges(change: Pair<ParaStyle>, doc: Document): string[] {
  if (!change) return [];
  const { before, after } = change;
  const out = new Set<string>();
  const style = (id: string | undefined): string => styleTitle((id && doc.stylesheet?.styles.find((s) => s.id === id)?.name) || "Normal");
  for (const key of new Set([...Object.keys(before), ...Object.keys(after)]) as Set<keyof ParaStyle>) {
    switch (key) {
      case "align": out.add(say("compare.aligned", { before: side(before.align), after: side(after.align) })); break;
      case "namedStyle": out.add(say("compare.style", { before: style(before.namedStyle), after: style(after.namedStyle) })); break;
      case "lineHeight": case "lineRule": case "lineHeightPx": out.add(say("compare.lineSpacing")); break;
      case "spaceBeforePx": case "spaceAfterPx": case "contextualSpacing": out.add(say("compare.paragraphSpace")); break;
      case "indentLeftPx": case "indentRightPx": case "indentFirstLinePx": out.add(say("compare.indent")); break;
      case "list": case "listCleared": out.add(after.list ? (before.list ? say("compare.listLevel") : say("compare.nowListItem")) : say("compare.noListItem")); break;
      case "borders": case "bordersCleared": out.add(say("compare.borders")); break;
      case "shading": case "shadingCleared": out.add(say("compare.shading")); break;
      case "tabStops": out.add(say("compare.tabStops")); break;
      case "pageBreakBefore": out.add(after.pageBreakBefore ? say("compare.startsPage") : say("compare.noPageBreak")); break;
      case "sectionBreak": out.add(say("compare.sectionBreak")); break;
      default: out.add(say("compare.otherParagraph"));
    }
  }
  return [...out];
}
