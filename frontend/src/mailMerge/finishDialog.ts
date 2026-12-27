// Makes the letters: one file, or one for each recipient.

import { letterNames, mergeFieldLabel, mergeFieldsOf, mergeKey, suggestedNamePattern, type Document } from "@cw/shared";
import type { ExportFormat, LettersJob } from "../export/types";
import type { SurfaceManager } from "../ui/surfaceManager";
import { button, input, make, openDialog, select } from "./dom";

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

const list = new Intl.ListFormat("en", { type: "conjunction" });

/** What should be known before: fields that stay as they are. */
export function remarks(doc: Document, fields: readonly string[]): string[] {
  const { names, composed } = mergeFieldsOf(doc);
  const known = new Set(fields.map(mergeKey));
  const missing = names.filter((n) => !known.has(mergeKey(n)));
  return [
    ...(names.length === 0 && !composed ? ["There are no fields in the document, so all letters will be the same."] : []),
    ...(missing.length > 0 ? [`Your list has no ${list.format(missing.map(mergeFieldLabel))}. ${missing.length === 1 ? "It stays" : "They stay"} in the letters as ${missing.length === 1 ? "it is" : "they are"}.`] : []),
    ...(composed ? ["The address block or greeting line that was made in Word can't be filled in here. Put in the fields one by one instead."] : []),
  ];
}

export function openFinishDialog(d: FinishDialogDeps): void {
  const stop = new AbortController();
  const shell = openDialog(d.surfaces, "Finish letters", () => {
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
  const [together, togetherLabel] = radio("cw-mm-files", "one", "One file with all letters", true);
  const [, apartLabel] = radio("cw-mm-files", "many", "A file for each letter, in a zip", false);
  const format = select<ExportFormat>("Kind of file", [["docx", "Word (.docx)"], ["pdf", "PDF"]], "docx");
  const from = input("number", "First letter", "1");
  const to = input("number", "Last letter", String(total));
  for (const i of [from, to]) {
    i.min = "1";
    i.max = String(total);
    i.style.width = "76px";
  }
  const pattern = input("text", "", suggestedNamePattern(d.name, d.fields, d.rows));
  const sample = make("p", "cw-mm-note");
  const add = select("Add a field to the name", [["", "Add a field…"], ...d.fields.map((f) => [f, f] as const)], "");
  add.addEventListener("change", () => {
    pattern.value = `${pattern.value.trimEnd()} {${add.value}}`.trimStart();
    add.value = "";
    update();
    pattern.focus();
  });
  const naming = make("div", "cw-mm-stack", make("label", "cw-mm-stack", "Name of the files", pattern), make("div", "cw-mm-row", add as HTMLSelectElement), sample);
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
    sample.textContent = rows ? `The first one is “${letterNames(pattern.value, d.fields, rows.slice(0, 1), format.value)[0]}”.` : "";
    error.textContent = rows ? "" : `Choose letters from 1 to ${total}.`;
    go.disabled = !rows;
    go.textContent = rows ? `Make ${rows.length} ${rows.length === 1 ? "letter" : "letters"}` : "Make letters";
  };
  const go = button("", () => void start(), "primary");
  const kind = make("fieldset", "", make("legend", "", "Files"), togetherLabel, apartLabel);
  for (const e of [kind, format as HTMLSelectElement, from, to, pattern]) e.addEventListener("input", update);
  shell.body.replaceChildren(
    ...remarks(d.doc, d.fields).map((text) => {
      const p = make("p", "cw-mm-error", text);
      p.setAttribute("role", "note");
      return p;
    }),
    kind,
    make("div", "cw-mm-row", make("label", "", "Kind of file", format as HTMLSelectElement)),
    naming,
    make("div", "cw-mm-row", make("label", "", "Letters from", from), make("label", "", "to", to)),
    error,
  );
  shell.foot.replaceChildren(button("Cancel", shell.close), go);
  update();
  go.focus();

  async function start(): Promise<void> {
    const rows = range();
    if (!rows) return;
    const type = format.value;
    const names = together.checked ? undefined : letterNames(pattern.value, d.fields, rows, type);
    const status = make("p");
    status.setAttribute("role", "status");
    const done = make("div");
    const say = (n: number): void => {
      done.style.width = `${(100 * n) / rows.length}%`;
      status.textContent = n === 0 || n === rows.length ? "Making the letters…" : `Letter ${n} of ${rows.length}`;
    };
    say(0);
    shell.body.replaceChildren(status, make("div", "cw-mm-bar", done));
    const cancel = button("Cancel", shell.close);
    shell.foot.replaceChildren(cancel);
    cancel.focus();
    try {
      const bytes = await d.run(type, { fields: d.fields, rows, ...(names ? { names } : {}) }, stop.signal, say);
      stop.signal.throwIfAborted();
      const mime = names ? "application/zip" : type === "pdf" ? "application/pdf" : "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
      d.save(new Blob([bytes as BlobPart], { type: mime }), `${d.name} (letters).${names ? "zip" : type}`);
      shell.close();
    } catch (e) {
      if (stop.signal.aborted) return;
      const text = make("p", "cw-mm-error", `Could not make the letters: ${e instanceof Error ? e.message : String(e)}`);
      text.setAttribute("role", "alert");
      shell.body.replaceChildren(text);
      cancel.textContent = "Close";
    }
  }
}
