// The menus of the "Section break", "Columns" and "Watermark" buttons.

import { isCollapsed, type DocSelection, type Document, type SectionBreakType, type Watermark } from "@cw/shared";
import { insertSectionBreak, pageSetupAt, setColumnsCmd, setWatermarkCmd, type ColumnPreset, type SectionScope } from "../editor/commands";
import { columnsOf } from "../editor/sectionOps";
import { PLAIN_WATERMARK } from "../layout/watermark";
import type { Command } from "../editor/state";
import type { MenuEntry } from "./contextMenu";
import { ICONS } from "./icons";

export interface LayoutMenuEditor {
  getDocument(): Document;
  getSelection(): DocSelection | null;
  dispatch(cmd: Command): void;
  focus(): void;
}

const BREAKS: [SectionBreakType, string][] = [
  ["nextPage", "On the next page"],
  ["continuous", "On the same page (continuous)"],
  ["evenPage", "On the next even page"],
  ["oddPage", "On the next odd page"],
];

const COLUMNS: [ColumnPreset, string, string][] = [
  ["one", "One", ICONS.columnsOne],
  ["two", "Two", ICONS.columns],
  ["three", "Three", ICONS.columnsThree],
  ["left", "Left (narrow, wide)", ICONS.columnsLeft],
  ["right", "Right (wide, narrow)", ICONS.columnsRight],
];

export function sectionBreakMenu(editor: LayoutMenuEditor): MenuEntry[] {
  return [
    { kind: "header", label: "Start a new section" },
    ...BREAKS.map(([type, label]): MenuEntry => ({
      kind: "item",
      label,
      onClick: () => {
        editor.dispatch(insertSectionBreak(type));
        editor.focus();
      },
    })),
  ];
}

export function pageNumberMenu(editor: { insertPageNumber(where: "header" | "footer" | "caret"): void; focus(): void }): MenuEntry[] {
  return [
    { kind: "item", label: "In the Header", onClick: () => editor.insertPageNumber("header") },
    { kind: "item", label: "In the Footer", onClick: () => editor.insertPageNumber("footer") },
    { kind: "item", label: "At the Caret", onClick: () => { editor.insertPageNumber("caret"); editor.focus(); } },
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
      label,
      icon,
      ...(JSON.stringify(columnsOf(preset, setup)) === now ? { shortcut: "✓" } : {}),
      onClick: () => {
        editor.dispatch(setColumnsCmd(preset, scope));
        editor.focus();
      },
    }));
  return [
    { kind: "header", label: selected ? "Selected text" : "This section" },
    ...presets(selected ? "selection" : "section"),
    { kind: "sep" },
    ...(selected ? [{ kind: "submenu", label: "Whole section", items: presets("section") } as const] : []),
    { kind: "submenu", label: "From here on", items: presets("fromHere") },
    { kind: "sep" },
    { kind: "item", label: "More columns…", onClick: more },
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
  const ready = ["DRAFT", "CONFIDENTIAL"];
  const current = now?.kind === "text" && ready.includes(now.text) ? now.text : null;
  return [
    { kind: "header", label: known ? "Behind the text of every page" : "Not available on this server yet" },
    ...ready.map((text): MenuEntry => ({
      kind: "item",
      label: text,
      feature: "watermark",
      disabled: !known,
      ...(current === text ? { shortcut: "✓" } : {}),
      onClick: set({ kind: "text", text, ...PLAIN_WATERMARK, ...(now?.notOnFirst ? { notOnFirst: true } : {}) }),
    })),
    { kind: "item", label: "Custom watermark…", feature: "watermark", disabled: !known, ...(now && !current ? { shortcut: "✓" } : {}), onClick: custom },
    { kind: "sep" },
    { kind: "item", label: "Remove watermark", disabled: !now || !known, onClick: () => { editor.dispatch(setWatermarkCmd(null)); editor.focus(); } },
  ];
}
