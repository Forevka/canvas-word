// Makes the letters: one file, or one for each recipient.

import { letterNames, mergeFieldLabel, mergeFieldsOf, mergeKey, suggestedNamePattern, type Document } from "@cw/shared";
import type { ExportFormat, LettersJob } from "../export/types";
import type { SurfaceManager } from "../ui/surfaceManager";
import { button, input, make, openDialog, select } from "./dom";
import { say } from "../texts/en/mailMerge";
import { textLocale } from "../texts/texts";

const letter = (n: number): string => say("mailMerge.letterNumber", { n });

export interface FinishDialogDeps {
  surfaces: SurfaceManager;
  doc: Document;
  fields: string[];
  /** Those who get a letter. */
  rows: string[][];
  /** What the document is called. */
  name: string;
  run(format: ExportFormat, job: LettersJob, signal: AbortSignal, onLetter: (done: number) => void): Promise<Uint8Array>;
  save(file: Blob, name: string): void;
  onClose(): void;
}

/** What should be known before: fields that stay as they are. */
export function remarks(doc: Document, fields: readonly string[]): string[] {
  const { names, composed } = mergeFieldsOf(doc);
  const list = new Intl.ListFormat(textLocale(), { type: "conjunction" });
  const known = new Set(fields.map(mergeKey));
  const missing = names.filter((n) => !known.has(mergeKey(n)));
  return [
    ...(names.length === 0 && !composed ? [say("mailMerge.thereAreNoFieldsInThe")] : []),
    ...(missing.length > 0 ? [say("mailMerge.listLacks", { n: missing.length, fields: list.format(missing.map(mergeFieldLabel)) })] : []),
    ...(composed ? [say("mailMerge.theAddressBlockOrGreetingLine")] : []),
  ];
}

export function openFinishDialog(d: FinishDialogDeps): void {
  const stop = new AbortController();
  const shell = openDialog(d.surfaces, say("mailMerge.finishLetters"), () => {
    stop.abort();
    d.onClose();
  });
  const total = d.rows.length;
  const radio = (name: string, value: string, text: string, checked: boolean): [HTMLInputElement, HTMLLabelElement] => {
    const r = input("radio", "", value);
    r.name = name;
    r.checked = checked;
    return [r, make("label", "", r, text)];
  };
  const [together, togetherLabel] = radio("cw-mm-files", "one", say("mailMerge.oneFileWithAllLetters"), true);
  const [, apartLabel] = radio("cw-mm-files", "many", say("mailMerge.fileForEach"), false);
  const format = select<ExportFormat>(say("mailMerge.kindOfFile"), [["docx", "Word (.docx)"], ["pdf", "PDF"]], "docx");
  const from = input("number", say("mailMerge.firstLetter"), "1");
  const to = input("number", say("mailMerge.lastLetter"), String(total));
  for (const i of [from, to]) {
    i.min = "1";
    i.max = String(total);
    i.style.width = "76px";
  }
  const pattern = input("text", "", suggestedNamePattern(d.name, d.fields, d.rows));
  const sample = make("p", "cw-mm-note");
  const add = select(say("mailMerge.addAFieldToTheName"), [["", say("mailMerge.addAField")], ...d.fields.map((f) => [f, f] as const)], "");
  add.addEventListener("change", () => {
    pattern.value = `${pattern.value.trimEnd()} {${add.value}}`.trimStart();
    add.value = "";
    update();
    pattern.focus();
  });
  const naming = make("div", "cw-mm-stack", make("label", "cw-mm-stack", say("mailMerge.nameOfTheFiles"), pattern), make("div", "cw-mm-row", add as HTMLSelectElement), sample);
  const range = (): string[][] | undefined => {
    const [a, b] = [Number(from.value), Number(to.value)];
    return Number.isInteger(a) && Number.isInteger(b) && a >= 1 && b <= total && a <= b ? d.rows.slice(a - 1, b) : undefined;
  };
  const error = make("p", "cw-mm-error");
  error.setAttribute("role", "alert");
  const update = (): void => {
    const rows = range();
    naming.hidden = together.checked;
    naming.style.display = together.checked ? "none" : "";
    sample.textContent = rows ? say("mailMerge.theFirstOneIs", { name: letterNames(pattern.value, d.fields, rows.slice(0, 1), format.value, letter)[0]! }) : "";
    error.textContent = rows ? "" : say("mailMerge.chooseLettersFrom1To", { all: total });
    go.disabled = !rows;
    go.textContent = rows ? say("mailMerge.makeCount", { n: rows.length }) : say("mailMerge.makeLetters");
  };
  const go = button("", () => void start(), "primary");
  const kind = make("fieldset", "", make("legend", "", say("mailMerge.files")), togetherLabel, apartLabel);
  for (const e of [kind, format as HTMLSelectElement, from, to, pattern]) e.addEventListener("input", update);
  shell.body.replaceChildren(
    ...remarks(d.doc, d.fields).map((text) => {
      const p = make("p", "cw-mm-error", text);
      p.setAttribute("role", "note");
      return p;
    }),
    kind,
    make("div", "cw-mm-row", make("label", "", say("mailMerge.kindOfFile"), format as HTMLSelectElement)),
    naming,
    make("div", "cw-mm-row", make("label", "", say("mailMerge.lettersFrom"), from), make("label", "", say("mailMerge.lettersTo"), to)),
    error,
  );
  shell.foot.replaceChildren(button(say("common.cancel"), shell.close), go);
  update();
  go.focus();

  async function start(): Promise<void> {
    const rows = range();
    if (!rows) return;
    const type = format.value;
    const names = together.checked ? undefined : letterNames(pattern.value, d.fields, rows, type, letter);
    const status = make("p");
    status.setAttribute("role", "status");
    const done = make("div");
    const reached = (n: number): void => {
      done.style.width = `${(100 * n) / rows.length}%`;
      status.textContent = n === 0 || n === rows.length ? say("mailMerge.makingTheLetters") : say("mailMerge.letterOf", { at: n, all: rows.length });
    };
    reached(0);
    shell.body.replaceChildren(status, make("div", "cw-mm-bar", done));
    const cancel = button(say("common.cancel"), shell.close);
    shell.foot.replaceChildren(cancel);
    cancel.focus();
    try {
      const bytes = await d.run(type, { fields: d.fields, rows, ...(names ? { names } : {}) }, stop.signal, reached);
      stop.signal.throwIfAborted();
      const mime = names ? "application/zip" : type === "pdf" ? "application/pdf" : "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
      d.save(new Blob([bytes as BlobPart], { type: mime }), say("mailMerge.text", { name: d.name, type: names ? "zip" : type }));
      shell.close();
    } catch (e) {
      if (stop.signal.aborted) return;
      const text = make("p", "cw-mm-error", say("mailMerge.couldNotMakeTheLetters", { why: e instanceof Error ? e.message : String(e) }));
      text.setAttribute("role", "alert");
      shell.body.replaceChildren(text);
      cancel.textContent = say("common.close");
    }
  }
}
