// Editing shortcuts -> commands. Navigation keys live in selectionController;
// this map handles the modifier-chord editing surface. Both listen on the
// container, so keys bubbling out of the IME proxy land here too.

import type { CharStyle, ParaStyle } from "@cw/shared";
import type { Command } from "../editor/state";
import { applyHeading, applyNamedStyle, CLEARED_FORMAT, cycleCase, insertColumnBreak, insertEndnoteCmd, insertFootnoteCmd, insertPageBreak, toggleList } from "../editor/commands";
import { isMac, keyMatches } from "../commands";

export type StyleKey = "bold" | "italic" | "underline" | "strikethrough" | "caps" | "smallCaps" | "doubleStrikethrough";

export interface KeymapDeps {
  dispatch(cmd: Command): void;
  /** As dispatch, for what is put into the text: behind the object, where one is selected. */
  insert(cmd: Command): void;
  undo(): void;
  redo(): void;
  /** Range -> restyle ops; collapsed caret -> pending typing style. */
  toggleStyle(key: StyleKey): void;
  setCharStyle(patch: Partial<CharStyle>): void;
  toggleBaseline(which: "sub" | "super"): void;
  /** By a point, or to the next of the usual sizes. */
  stepFontSize(direction: 1 | -1, by: "point" | "preset"): void;
  align(align: ParaStyle["align"]): void;
  indent(direction: 1 | -1): void;
  editLink(): void;
  comment(): void;
  cite(): void;
  spelling(): void;
  /** False in view mode, where the browser keeps the keys that would edit. */
  canEdit(): boolean;
  canComment(): boolean;
  canCite(): boolean;
  canCheckSpelling(): boolean;
  /** Has the host bound a command of its own to these keys? It keeps them, except for the
   *  first few shortcuts, which always belonged to the editor. */
  isHostShortcut?(ev: KeyboardEvent): boolean;
}

interface Shortcut {
  chord: string;
  /** Other keys for the same, not in the sheet. */
  also?: string;
  label: string;
  group: "Formatting" | "Paragraph" | "Insert" | "Breaks" | "History" | "Review";
  run(deps: KeymapDeps): void;
  /** Works even if the host uses the keys. */
  ours?: true;
  when?: "comment" | "spelling" | "citations";
}

const heading = (level: number): Shortcut => ({ chord: `Ctrl+Alt+${level}`, label: `Heading ${level}`, group: "Paragraph", run: (d) => d.dispatch(applyHeading(level)) });

/** Every editing shortcut; the shortcuts sheet lists them from here. `Ctrl` is `⌘` on macOS.
 *  Left out are those of Word that a browser never hands over: Ctrl+1, 2 and 5 (tabs) and
 *  Ctrl+Shift+N (a private window). */
export const KEYMAP_ENTRIES: readonly Shortcut[] = [
  { chord: "Ctrl+B", label: "Bold", group: "Formatting", ours: true, run: (d) => d.toggleStyle("bold") },
  { chord: "Ctrl+I", label: "Italic", group: "Formatting", ours: true, run: (d) => d.toggleStyle("italic") },
  { chord: "Ctrl+U", label: "Underline", group: "Formatting", ours: true, run: (d) => d.toggleStyle("underline") },
  { chord: "Ctrl+Shift+X", also: "Alt+Shift+5", label: "Strikethrough", group: "Formatting", run: (d) => d.toggleStyle("strikethrough") },
  { chord: "Ctrl+=", label: "Subscript", group: "Formatting", run: (d) => d.toggleBaseline("sub") },
  { chord: "Ctrl+Shift+=", label: "Superscript", group: "Formatting", run: (d) => d.toggleBaseline("super") },
  { chord: "Ctrl+Shift+>", label: "Larger font", group: "Formatting", run: (d) => d.stepFontSize(1, "preset") },
  { chord: "Ctrl+Shift+<", label: "Smaller font", group: "Formatting", run: (d) => d.stepFontSize(-1, "preset") },
  { chord: "Ctrl+]", label: "Font one point larger", group: "Formatting", run: (d) => d.stepFontSize(1, "point") },
  { chord: "Ctrl+[", label: "Font one point smaller", group: "Formatting", run: (d) => d.stepFontSize(-1, "point") },
  { chord: "Shift+F3", label: "Change case", group: "Formatting", run: (d) => d.dispatch(cycleCase()) },
  { chord: "Ctrl+Space", also: "Ctrl+\\", label: "Clear formatting", group: "Formatting", run: (d) => d.setCharStyle(CLEARED_FORMAT) },
  heading(1),
  heading(2),
  heading(3),
  heading(4),
  heading(5),
  heading(6),
  { chord: "Ctrl+Alt+0", label: "Normal text", group: "Paragraph", run: (d) => d.dispatch(applyNamedStyle("Normal")) },
  { chord: "Ctrl+L", label: "Align left", group: "Paragraph", run: (d) => d.align("left") },
  { chord: "Ctrl+E", label: "Center", group: "Paragraph", run: (d) => d.align("center") },
  { chord: "Ctrl+R", label: "Align right", group: "Paragraph", run: (d) => d.align("right") },
  { chord: "Ctrl+J", label: "Justify", group: "Paragraph", run: (d) => d.align("justify") },
  { chord: "Ctrl+M", label: "Increase indent", group: "Paragraph", run: (d) => d.indent(1) },
  { chord: "Ctrl+Shift+M", label: "Decrease indent", group: "Paragraph", run: (d) => d.indent(-1) },
  { chord: "Ctrl+Shift+7", label: "Numbered list", group: "Paragraph", run: (d) => d.dispatch(toggleList("decimal")) },
  { chord: "Ctrl+Shift+8", also: "Ctrl+Shift+L", label: "Bulleted list", group: "Paragraph", run: (d) => d.dispatch(toggleList("bullet")) },
  { chord: "Ctrl+K", label: "Link", group: "Insert", run: (d) => d.editLink() },
  { chord: "Ctrl+Alt+F", label: "Footnote", group: "Insert", run: (d) => d.insert(insertFootnoteCmd()) },
  { chord: "Ctrl+Alt+D", label: "Endnote", group: "Insert", run: (d) => d.insert(insertEndnoteCmd()) },
  { chord: "Ctrl+Alt+M", label: "Comment", group: "Insert", when: "comment", run: (d) => d.comment() },
  { chord: "Ctrl+Alt+C", label: "Citation", group: "Insert", when: "citations", run: (d) => d.cite() },
  { chord: "F7", label: "Next spelling mistake", group: "Review", when: "spelling", run: (d) => d.spelling() },
  { chord: "Ctrl+Z", label: "Undo", group: "History", ours: true, run: (d) => d.undo() },
  { chord: "Ctrl+Shift+Z", also: "Ctrl+Y", label: "Redo", group: "History", ours: true, run: (d) => d.redo() },
  { chord: "Ctrl+Enter", label: "Page break", group: "Breaks", ours: true, run: (d) => d.insert(insertPageBreak()) },
  { chord: "Ctrl+Shift+Enter", label: "Column break", group: "Breaks", ours: true, run: (d) => d.insert(insertColumnBreak()) },
];

/** What the digit keys give without Shift on a French keyboard, which is not typing. */
const FRENCH_DIGITS = "à&é\"'(-è_ç";

/** Is this a character that somebody types with AltGr, which Windows reports as Ctrl+Alt: '€',
 *  'ż', 'µ', '²'? Then it isn't a shortcut, whatever key it is on. */
const typesWithAltGr = (key: string, ev: KeyboardEvent): boolean => {
  if (ev.getModifierState?.("AltGraph")) return true;
  if (ev.metaKey || ev.key.length !== 1 || ev.key.toLowerCase() === key) return false; // ⌘⌥ types nothing
  if (/\d/.test(key) && FRENCH_DIGITS[Number(key)] === ev.key) return false;
  return /[\p{Script=Latin}\p{Script=Common}]/u.test(ev.key); // a Cyrillic letter is the key's own
};

const pressed = (chord: string, ev: KeyboardEvent): boolean => {
  const parts = chord.split("+");
  const key = parts.pop()!.toLowerCase();
  const [ctrl, alt, shift] = ["Ctrl", "Alt", "Shift"].map((m) => parts.includes(m)) as [boolean, boolean, boolean];
  if (ctrl !== (ev.ctrlKey || ev.metaKey) || alt !== ev.altKey) return false;
  // Where these are on the keyboard differs, and so whether they need Shift.
  if ((key === "<" || key === ">") && ev.key === key) return true;
  if (shift !== ev.shiftKey) return false;
  if (ctrl && alt && typesWithAltGr(key, ev)) return false;
  if (key === "<" || key === ">") return ev.code === (key === "<" ? "Comma" : "Period");
  if (key === "space") return ev.code === "Space" || ev.key === " ";
  // Shift changes what these keys give.
  if (/^\d$/.test(key)) return ctrl ? ev.code === `Digit${key}` || ev.key === key : ev.code === `Digit${key}` && ["%", key].includes(ev.key);
  if (key === "=" && shift) return ev.code === "Equal" && "+=".includes(ev.key);
  return keyMatches(key, ev); // by position on a keyboard without Latin letters
};

/** In a field over the page, such as the box of a comment: not for the document. */
export const inField = (ev: Event): boolean => (ev.target as Element | null)?.matches?.("input, textarea, select") ?? false;

/** Is this key for the word that is being composed? Arrows, Tab and F7 choose how it is written in Japanese or Chinese.
 *  A letter with the key for shortcuts is still one: in Korean a syllable is nearly always open. On a Mac that is only ⌘,
 *  as Ctrl+J, K and L belong to the Japanese keyboard. */
export const isForComposing = (ev: Pick<KeyboardEvent, "isComposing" | "keyCode" | "ctrlKey" | "metaKey" | "key">, onMac = isMac): boolean =>
  (ev.isComposing || ev.keyCode === 229) && !((ev.metaKey || (ev.ctrlKey && !onMac)) && ev.key.length === 1);

export function createKeymapHandler(deps: KeymapDeps): (ev: KeyboardEvent) => void {
  return (ev: KeyboardEvent): void => {
    if (inField(ev) || isForComposing(ev)) return;
    if (!ev.ctrlKey && !ev.metaKey && !ev.altKey && !/^F\d/.test(ev.key)) return; // typing
    const s = KEYMAP_ENTRIES.find((e) => pressed(e.chord, ev) || (e.also !== undefined && pressed(e.also, ev)));
    if (!s || (!s.ours && deps.isHostShortcut?.(ev))) return;
    const may = s.when === "comment" ? deps.canComment() : s.when === "spelling" ? deps.canCheckSpelling() : s.when === "citations" ? deps.canCite() : deps.canEdit();
    if (s.group !== "History" && !may) return;
    s.run(deps);
    ev.preventDefault(); // also stops the proxy's beforeinput, for Enter
  };
}
