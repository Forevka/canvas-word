// What the Mailings tab does. Loaded when one of its buttons is first used.

import { blockById, DEFAULT_CHAR_STYLE, fillDocument, isUkrainian, mergeFieldLabel, mergeFieldsOf, mergeKey, typingStyleAt, wordFieldName, type Document } from "@cw/shared";
import { editFieldCmd, fieldAtPosition, insertFieldCmd } from "../editor/commands";
import type { ExportFormat, ExportWarning } from "../export/types";
import type { ResolvedFontsConfig } from "../fonts/customRegistry";
import type { Editor } from "../index";
import { showInputDialog } from "../ui/inputDialog";
import type { SurfaceManager } from "../ui/surfaceManager";
import { exportLetters } from "./exportLetters";
import { openFinishDialog } from "./finishDialog";
import { chosen, type RecipientList } from "./list";
import { openPreview, type PreviewView } from "./previewView";
import { openRecipientsDialog } from "./recipientsDialog";
import { isRule, openRuleDialog } from "./ruleDialog";
import { say } from "../texts/en/mailMerge";

export interface MailingsDeps {
  root: HTMLElement;
  surfaces: SurfaceManager;
  /** An editor on a letter, for looking only. */
  mount(host: HTMLElement, doc: Document): Editor;
  /** The one with the document. */
  editor(): Editor;
  /** The document without what is only suggested. */
  document(): Document;
  name(): string;
  openMenu(items: { label: string; onClick: () => void }[]): void;
  fonts: ResolvedFontsConfig;
  cjk: { locale?: string; fallbackFont?: string };
  notice(text: string): void;
  /** Says what the letters lack. */
  missing(warnings: ExportWarning[], format: ExportFormat): void;
  save(file: Blob, name: string): void;
}

export interface Mailings {
  recipients(): void;
  insertField(): void;
  rule(): void;
  preview(): void;
  finish(): void;
  /** The document has changed. */
  changed(): void;
}

export function createMailings(d: MailingsDeps): Mailings {
  let list: RecipientList | undefined;
  let view: PreviewView | undefined;
  let waiting = 0;
  const focusEditor = (): void => d.editor().focus();

  const recipients = (): void => openRecipientsDialog({ surfaces: d.surfaces, list, ukrainian: isUkrainian(d.editor().getDocument()), onChange: (l) => (list = l), onClose: focusEditor });
  /** Who gets a letter, or a way to say so. */
  const letters = (): { fields: string[]; rows: string[][] } | undefined => {
    const rows = list ? chosen(list) : [];
    if (list && rows.length > 0) return { fields: list.fields, rows };
    d.notice(list ? say("mailMerge.nobodyInTheListIsTicked") : say("mailMerge.firstSayWhoTheLettersGo"));
    recipients();
    return undefined;
  };
  /** The columns, and what the document asks for besides. */
  const fields = (): string[] => {
    const known = [...(list?.fields ?? [])];
    const keys = new Set(known.map(mergeKey));
    return [...known, ...mergeFieldsOf(d.document()).names.filter((n) => !keys.has(mergeKey(n))).map((n) => mergeFieldLabel(n).slice(1, -1))];
  };
  const insert = (name: string): void => {
    d.editor().dispatch(insertFieldCmd({ type: "MERGEFIELD", name: wordFieldName(name) }));
    focusEditor();
  };
  const finish = (): void => {
    const to = letters();
    if (!to) return;
    const doc = d.document();
    openFinishDialog({
      ...to, doc,
      surfaces: d.surfaces, name: d.name(), save: d.save, onClose: focusEditor,
      run: async (format, job, signal, onLetter) => {
        const { bytes, warnings } = await exportLetters(doc, format, job, { fonts: d.fonts, cjk: d.cjk, signal, onLetter });
        d.missing(warnings, format);
        return bytes;
      },
    });
  };

  return {
    recipients,
    insertField: () =>
      d.openMenu([
        ...fields().map((name) => ({ label: name, onClick: () => insert(name) })),
        ...(list ? [] : [{ label: say("mailMerge.chooseRecipients"), onClick: recipients }]),
        {
          label: say("mailMerge.anotherName"),
          onClick: () => showInputDialog({
            surfaces: d.surfaces, title: say("mailMerge.insertField"), label: say("mailMerge.nameOfTheFieldAsIn"), okLabel: say("common.insert"),
            validate: (v) => (/[\p{L}\p{N}]/u.test(v) ? null : say("mailMerge.giveTheFieldAName")), onSubmit: insert,
          }),
        },
      ]),
    rule: () => {
      const editor = d.editor();
      const doc = editor.getDocument();
      const caret = editor.getSelection()?.focus;
      const id = caret && fieldAtPosition(doc, caret);
      const spec = id ? doc.fields?.[id]?.spec : undefined;
      const rule = isRule(spec) ? spec : undefined;
      const block = caret && blockById(doc, caret.blockId);
      const style = (block && (typingStyleAt(block.runs, caret.offset) ?? block.runs[0]?.style)) ?? DEFAULT_CHAR_STYLE;
      const known = fields();
      if (known.length === 0) return void letters();
      openRuleDialog({
        surfaces: d.surfaces, fields: known, rule, style, onClose: focusEditor,
        onApply: (r) => editor.dispatch(rule && id ? editFieldCmd(id, r) : insertFieldCmd(r)),
      });
    },
    preview: () => {
      const to = letters();
      if (!to) return;
      view = openPreview({
        root: d.root, surfaces: d.surfaces, count: to.rows.length, mount: d.mount, finish,
        letter: (n) => fillDocument(d.document(), to.fields, to.rows[n]!, n),
        onClose: () => {
          view = undefined;
          clearTimeout(waiting);
          focusEditor();
        },
      });
    },
    finish,
    changed: () => {
      if (!view) return;
      clearTimeout(waiting);
      waiting = window.setTimeout(() => view?.refresh(), 400);
    },
  };
}
