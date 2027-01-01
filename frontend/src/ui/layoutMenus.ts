// The menus of the "Section break", "Columns" and "Watermark" buttons.

import { documentLanguage, isCollapsed, type DocSelection, type Document, type SectionBreakType, type Watermark } from "@cw/shared";
import { insertSectionBreak, pageSetupAt, setColumnsCmd, setWatermarkCmd, type ColumnPreset, type SectionScope } from "../editor/commands";
import { columnsOf } from "../editor/sectionOps";
import { PLAIN_WATERMARK } from "../layout/watermark";
import type { Command } from "../editor/state";
import type { MenuEntry } from "./contextMenu";
import { ICONS } from "./icons";
import { say } from "../texts/en/layoutMenus";

export interface LayoutMenuEditor {
  getDocument(): Document;
  getSelection(): DocSelection | null;
  dispatch(cmd: Command): void;
  focus(): void;
}

const BREAKS = [
  ["nextPage", "layoutMenus.nextPage"],
  ["continuous", "layoutMenus.continuous"],
  ["evenPage", "layoutMenus.evenPage"],
  ["oddPage", "layoutMenus.oddPage"],
] as const satisfies readonly (readonly [SectionBreakType, string])[];

const COLUMNS = [
  ["one", "layoutMenus.one", ICONS.columnsOne],
  ["two", "layoutMenus.two", ICONS.columns],
  ["three", "layoutMenus.three", ICONS.columnsThree],
  ["left", "layoutMenus.left", ICONS.columnsLeft],
  ["right", "layoutMenus.right", ICONS.columnsRight],
] as const satisfies readonly (readonly [ColumnPreset, string, string])[];

export function sectionBreakMenu(editor: LayoutMenuEditor): MenuEntry[] {
  return [
    { kind: "header", label: say("layoutMenus.startANewSection") },
    ...BREAKS.map(([type, label]): MenuEntry => ({
      kind: "item",
      label: say(label),
      onClick: () => {
        editor.dispatch(insertSectionBreak(type));
        editor.focus();
      },
    })),
  ];
}

export function pageNumberMenu(editor: { insertPageNumber(where: "header" | "footer" | "caret"): void; focus(): void }): MenuEntry[] {
  return [
    { kind: "item", label: say("layoutMenus.inTheHeader"), onClick: () => editor.insertPageNumber("header") },
    { kind: "item", label: say("layoutMenus.inTheFooter"), onClick: () => editor.insertPageNumber("footer") },
    { kind: "item", label: say("layoutMenus.atTheCaret"), onClick: () => { editor.insertPageNumber("caret"); editor.focus(); } },
  ];
}

/** `more` opens the page layout dialog at its columns. */
export function columnsMenu(editor: LayoutMenuEditor, more: () => void): MenuEntry[] {
  const selection = editor.getSelection();
  const selected = !!selection && !isCollapsed(selection);
  const setup = pageSetupAt({ doc: editor.getDocument(), selection });
  const now = JSON.stringify(setup.columns);
  const presets = (scope: SectionScope): MenuEntry[] =>
    COLUMNS.map(([preset, label, icon]) => ({
      kind: "item",
      label: say(label),
      icon,
      ...(JSON.stringify(columnsOf(preset, setup)) === now ? { shortcut: "✓" } : {}),
      onClick: () => {
        editor.dispatch(setColumnsCmd(preset, scope));
        editor.focus();
      },
    }));
  return [
    { kind: "header", label: selected ? say("layoutMenus.selectedText") : say("layoutMenus.thisSection") },
    ...presets(selected ? "selection" : "section"),
    { kind: "sep" },
    ...(selected ? [{ kind: "submenu", label: say("layoutMenus.wholeSection"), items: presets("section") } as const] : []),
    { kind: "submenu", label: say("layoutMenus.fromHereOn"), items: presets("fromHere") },
    { kind: "sep" },
    { kind: "item", label: say("layoutMenus.moreColumns"), onClick: more },
  ];
}

/** `add` puts one in; `custom` opens the dialog for a text or picture of one's own. Nothing
 *  can be chosen if the server doesn't know watermarks (`known`): it would lose them. */
export function watermarkMenu(editor: LayoutMenuEditor, add: (cmd: Command) => void, custom: () => void, known: boolean): MenuEntry[] {
  const now = editor.getDocument().watermark;
  const set = (watermark: Watermark) => () => {
    add(setWatermarkCmd(watermark));
    editor.focus();
  };
  // They go into the document, so they are in its language.
  const ready = documentLanguage(editor.getDocument()) === "uk" ? ["ЧЕРНЕТКА", "КОНФІДЕНЦІЙНО"] : ["DRAFT", "CONFIDENTIAL"];
  const current = now?.kind === "text" && ready.includes(now.text) ? now.text : null;
  return [
    { kind: "header", label: known ? say("layoutMenus.behindTheTextOfEveryPage") : say("layoutMenus.notAvailableOnThisServerYet") },
    ...ready.map((text): MenuEntry => ({
      kind: "item",
      label: text,
      feature: "watermark",
      disabled: !known,
      ...(current === text ? { shortcut: "✓" } : {}),
      onClick: set({ kind: "text", text, ...PLAIN_WATERMARK, ...(now?.notOnFirst ? { notOnFirst: true } : {}) }),
    })),
    { kind: "item", label: say("layoutMenus.customWatermark"), feature: "watermark", disabled: !known, ...(now && !current ? { shortcut: "✓" } : {}), onClick: custom },
    { kind: "sep" },
    { kind: "item", label: say("layoutMenus.removeWatermark"), disabled: !now || !known, onClick: () => { editor.dispatch(setWatermarkCmd(null)); editor.focus(); } },
  ];
}
