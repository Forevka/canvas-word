// The menus of the "Section break" and "Columns" buttons.

import { isCollapsed, type DocSelection, type Document, type SectionBreakType } from "@cw/shared";
import { insertSectionBreak, pageSetupAt, setColumnsCmd, type ColumnPreset, type SectionScope } from "../editor/commands";
import { columnsOf } from "../editor/sectionOps";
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
