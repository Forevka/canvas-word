// The dialogs of References ▸ Captions: insert a caption, a list of captions, or a
// cross-reference. Loaded when one is first opened. They only choose; what they choose
// is inserted by editor/referenceCommands.ts, which also gives them their previews.

import type { CaptionNumberSeparator, CaptionTitleSeparator, Document, ReferenceKind, ReferenceTarget } from "@cw/shared";
import {
  applyOps, captionLabels, captionsOf, headingNumberingOf, labelKey, referenceTargets, sequenceOf, textOfRuns, usualCaptionSeparators,
} from "@cw/shared";
import {
  captionSuggestion, insertCaptionCmd, insertCaptionListCmd, insertCrossReferenceCmd, referenceForms,
  type CaptionOptions, type ReferenceForm,
} from "../editor/referenceCommands";
import { agreedDocument, type Command, type EditorState } from "../editor/state";
import { createDialogShell, type DialogShell } from "./dialogShell";
import type { SurfaceManager } from "./surfaceManager";
import { say } from "../texts/en/references";

export interface ReferenceDialogHost {
  surfaces: SurfaceManager;
  state(): EditorState;
  dispatch(cmd: Command): void;
  /** Give the keyboard back to the document. */
  focus(): void;
  pageOf(blockId: string): string | undefined;
}

const CSS = `
.cw-ref-backdrop{position:fixed;inset:0;z-index:1100;background:rgba(20,22,26,.32);}
.cw-ref-modal{position:fixed;width:min(94vw,440px);max-height:92vh;background:#fff;border:1px solid #d0d5dd;border-radius:10px;
  box-shadow:0 12px 40px rgba(0,0,0,.22);font:13px/1.4 system-ui,Segoe UI,Arial,sans-serif;color:#1a1a2e;display:flex;flex-direction:column;overflow:hidden;box-sizing:border-box;}
.cw-ref-head{display:flex;align-items:center;justify-content:space-between;padding:12px 14px 8px;cursor:move;}
.cw-ref-head h2{margin:0;font-size:14px;font-weight:600;color:#201f1e;}
.cw-ref-x{border:none;background:transparent;font-size:20px;line-height:1;cursor:pointer;color:#605e5c;padding:0 2px;}
.cw-ref-body{padding:2px 14px 6px;display:flex;flex-direction:column;gap:10px;overflow:auto;}
.cw-ref-row{display:flex;flex-wrap:wrap;gap:10px;}
.cw-ref-field{display:flex;flex-direction:column;gap:4px;flex:1 1 150px;min-width:0;}
.cw-ref-body>.cw-ref-field{flex:none;}
.cw-ref-field label{font-size:12px;color:#605e5c;}
.cw-ref-field input,.cw-ref-field select{box-sizing:border-box;width:100%;min-height:30px;border:1px solid #c8c6c4;border-radius:6px;padding:0 9px;font:inherit;color:#201f1e;background:#fff;}
.cw-ref-field select[size]{padding:4px;height:172px;}
.cw-ref-field select[size] option{padding:3px 5px;border-radius:4px;overflow:hidden;text-overflow:ellipsis;}
.cw-ref-body :focus-visible{outline:none;border-color:#2b579a;box-shadow:0 0 0 1px #2b579a;}
.cw-ref-check{display:flex;align-items:baseline;gap:7px;}
.cw-ref-check[hidden],.cw-ref-field[hidden]{display:none;}
.cw-ref-note{font-size:12px;color:#605e5c;}
.cw-ref-note:empty{display:none;}
.cw-ref-prev{border:1px solid #e1dfdd;border-radius:6px;background:#faf9f8;padding:8px 10px;min-height:20px;max-height:132px;overflow:auto;white-space:pre-line;overflow-wrap:anywhere;}
.cw-ref-foot{display:flex;justify-content:flex-end;gap:8px;padding:8px 14px 12px;}
.cw-ref-foot button{height:30px;padding:0 14px;border-radius:6px;font:inherit;font-weight:600;cursor:pointer;border:1px solid #c8c6c4;background:#fff;color:#3c4043;}
.cw-ref-foot button.primary{background:#2b579a;border-color:#2b579a;color:#fff;}
.cw-ref-foot button:disabled{opacity:.5;cursor:default;}
:root[data-theme="dark"] .cw-ref-modal{background:#26282c;color:#e6e6e6;border-color:#4a4a4a;}
:root[data-theme="dark"] .cw-ref-head h2{color:#f0f0f0;}
:root[data-theme="dark"] .cw-ref-field label,:root[data-theme="dark"] .cw-ref-note{color:#9aa0a6;}
:root[data-theme="dark"] .cw-ref-field input,:root[data-theme="dark"] .cw-ref-field select{background:#1e1f22;color:#e6e6e6;border-color:#4a4a4a;}
:root[data-theme="dark"] .cw-ref-prev{background:#1e1f22;border-color:#4a4a4a;}
:root[data-theme="dark"] .cw-ref-foot button{background:#2a2c30;color:#e6e6e6;border-color:#4a4a4a;}
:root[data-theme="dark"] .cw-ref-foot button.primary{background:#3d6ba5;border-color:#3d6ba5;color:#fff;}
`;

let fields = 0;

const field = (label: string, control: HTMLElement): HTMLDivElement => {
  const wrap = document.createElement("div");
  wrap.className = "cw-ref-field";
  const l = document.createElement("label");
  l.textContent = label;
  control.id = `cw-ref-field-${fields++}`;
  l.htmlFor = control.id;
  wrap.append(l, control);
  return wrap;
};

const row = (...children: HTMLElement[]): HTMLDivElement => {
  const r = document.createElement("div");
  r.className = "cw-ref-row";
  r.append(...children);
  return r;
};

const select = (options: { value: string; label: string }[], value?: string): HTMLSelectElement => {
  const s = document.createElement("select");
  setOptions(s, options, value);
  return s;
};
const setOptions = (s: HTMLSelectElement, options: { value: string; label: string }[], value?: string): void => {
  s.replaceChildren(...options.map((o) => new Option(o.label, o.value)));
  if (value !== undefined && options.some((o) => o.value === value)) s.value = value;
};

const note = (cls: string): HTMLDivElement => {
  const d = document.createElement("div");
  d.className = cls;
  if (cls === "cw-ref-prev") d.setAttribute("aria-live", "polite");
  return d;
};

/** The dialog with its Cancel and Insert buttons. Enter inserts, from any field. */
function open(host: ReferenceDialogHost, title: string, insert: () => void): { shell: DialogShell; ok: HTMLButtonElement } {
  const shell = createDialogShell({ surfaces: host.surfaces, prefix: "cw-ref", cssId: "cw-ref-styles", css: CSS, title, onClose: () => host.focus() });
  const cancel = document.createElement("button");
  cancel.textContent = say("common.cancel");
  const ok = document.createElement("button");
  ok.className = "primary";
  ok.textContent = say("common.insert");
  shell.foot.append(cancel, ok);
  const submit = (): void => {
    if (ok.disabled) return;
    insert();
    shell.close();
  };
  cancel.addEventListener("click", () => shell.close());
  ok.addEventListener("click", submit);
  shell.modal.addEventListener("keydown", (e) => {
    if (e.key === "Enter" && !(e.target instanceof HTMLButtonElement)) { e.preventDefault(); submit(); }
    if (e.key !== "Escape") e.stopPropagation(); // not for the editor; Escape is the shell's
  });
  return { shell, ok };
}

/** The document as it would be after a command, and the command's ops. */
const tried = (state: EditorState, cmd: Command): { doc: Document; ops: NonNullable<ReturnType<Command>>["ops"] } | null => {
  const t = cmd(state);
  return t && { doc: applyOps(state.doc, t.ops), ops: t.ops };
};

const OWN_LABEL = "\n";

/** `objectId`: the picture, table, shape or equation it is for; else the caret says. */
export function showCaptionDialog(host: ReferenceDialogHost, objectId: string | null): void {
  const start = captionSuggestion(host.state(), objectId);
  if (!start) return;
  const options = (): CaptionOptions => ({
    label: label.value === OWN_LABEL ? own.value : label.value,
    text: text.value,
    ...(start.hasObject ? { position: position.value as "above" | "below" } : {}),
    titleSeparator: title.value as CaptionTitleSeparator,
    ...(chapter.checked ? { chapterLevel: 1, numberSeparator: number.value as CaptionNumberSeparator } : {}),
  });
  const { shell, ok } = open(host, say("references.insertCaption"), () => host.dispatch(insertCaptionCmd(options(), objectId)));

  const label = select([...captionLabels(host.state().doc).map((l) => ({ value: l, label: l })), { value: OWN_LABEL, label: say("references.anotherLabel") }], start.label);
  const own = document.createElement("input");
  own.maxLength = 40;
  own.placeholder = say("references.chart");
  const ownField = field(say("references.newLabel"), own);
  const text = document.createElement("input");
  text.placeholder = say("references.whatItShows");
  const position = select([{ value: "above", label: say("references.above") }, { value: "below", label: say("references.below") }], start.position);
  const chapter = document.createElement("input");
  chapter.type = "checkbox";
  const check = document.createElement("label");
  check.className = "cw-ref-check";
  const example = document.createElement("span");
  check.append(chapter, example);
  const hint = note("cw-ref-note");
  const numbered = headingNumberingOf(host.state().doc) !== "none";
  chapter.disabled = !numbered;
  if (!numbered) hint.textContent = say("references.forChapterNumbersFirstNumberThe");
  const preview = note("cw-ref-prev");

  const title = select([{ value: ": ", label: say("references.colon") }, { value: ". ", label: say("references.fullStop") }, { value: " – ", label: say("references.dash") }]);
  const number = select([{ value: "-", label: say("references.hyphen") }, { value: ".", label: say("references.fullStop") }]);
  // What the document's captions have, until somebody chooses.
  const chosen = new Set<HTMLSelectElement>();
  for (const s of [title, number]) s.addEventListener("change", () => chosen.add(s));
  const suggest = (): void => {
    const usual = usualCaptionSeparators(host.state().doc, options().label);
    if (!chosen.has(title)) title.value = usual.titleSeparator;
    if (!chosen.has(number)) number.value = usual.numberSeparator;
  };

  const numberField = field(say("references.betweenTheNumbers"), number);
  const positionField = field(say("references.position"), position);
  positionField.hidden = !start.hasObject;
  shell.body.append(row(field(say("references.label"), label), ownField, positionField), field(say("references.text"), text), check, row(numberField, field(say("references.beforeTheText"), title)), hint, preview);

  const refresh = (): void => {
    ownField.hidden = label.value !== OWN_LABEL;
    numberField.hidden = !chapter.checked;
    example.textContent = say("references.includeTheChapterNumberAsIn", { label: options().label.trim() || say("references.exampleLabel"), sign: number.value });
    const block = tried(host.state(), insertCaptionCmd(options(), objectId))?.ops.flatMap((op) =>
      op.type === "insertBlock" ? [op.block] : op.type === "setTableRow" ? op.row.cells.flatMap((c) => c.blocks) : []).find((b) => b.kind === "paragraph" && b.style.namedStyle && textOfRuns(b.runs).startsWith(options().label.trim()));
    preview.textContent = block?.kind === "paragraph" ? textOfRuns(block.runs) : "";
    ok.disabled = !block;
  };
  shell.body.addEventListener("input", refresh);
  label.addEventListener("change", () => { suggest(); refresh(); if (!ownField.hidden) own.focus(); });
  suggest();
  refresh();
  setTimeout(() => text.focus(), 0);
}

export function showCaptionListDialog(host: ReferenceDialogHost): void {
  const { shell, ok } = open(host, say("references.listOfFiguresTablesOrEquations"), () => host.dispatch(insertCaptionListCmd(label.value)));
  const { doc } = host.state();
  const labels = captionLabels(doc);
  const counts = new Map(labels.map((l) => [l, captionsOf(doc, sequenceOf(doc, l)).length]));
  const count = (l: string): number => counts.get(l) ?? 0;
  const label = select(labels.map((l) => ({ value: l, label: `${l} (${count(l)})` })), labels.find((l) => count(l) > 0));
  const preview = note("cw-ref-prev");
  const hint = note("cw-ref-note");
  hint.textContent = say("references.itGoesWhereTheCaretIs");
  shell.body.append(field(say("references.listEvery"), label), preview, hint);
  const refresh = (): void => {
    const captions = captionsOf(doc, sequenceOf(doc, label.value));
    preview.textContent = captions.length > 0 ? captions.map((c) => c.text).join("\n") : say("references.nothingHasACaptionWithThis");
    ok.disabled = tried(host.state(), insertCaptionListCmd(label.value)) === null;
  };
  label.addEventListener("change", refresh);
  refresh();
  setTimeout(() => label.focus(), 0);
}

const KINDS = [
  ["heading", "references.heading"], ["numbered", "references.numberedItem"], ["caption", undefined], ["footnote", "references.footnote"], ["endnote", "references.endnote"], ["bookmark", "references.bookmark"],
] as const satisfies readonly (readonly [ReferenceKind, string | undefined])[];

function formLabel(target: ReferenceTarget, form: ReferenceForm): string {
  switch (form) {
    case "labelAndNumber": return say("references.labelAndNumber");
    case "number": return target.kind === "heading" ? say("references.headingNumber") : target.kind === "footnote" || target.kind === "endnote" ? say("references.noteNumber") : say("references.onlyTheNumber");
    case "page": return say("references.pageNumber");
    case "position": return say("references.aboveOrBelow");
    case "text":
      return target.kind === "caption" ? say("references.wholeCaption") : target.kind === "heading" ? say("references.headingText") : target.kind === "bookmark" ? say("references.textOfTheBookmark") : say("references.textOfTheParagraph");
  }
}

export function showCrossReferenceDialog(host: ReferenceDialogHost): void {
  const targets = referenceTargets(host.state().doc, agreedDocument(host.state()));
  const chosen = (): ReferenceTarget | undefined => targets[Number(list.value)];
  const command = (): Command | null => {
    const target = list.value === "" ? undefined : chosen();
    return target ? insertCrossReferenceCmd(target, form.value as ReferenceForm, host.pageOf) : null;
  };
  const { shell, ok } = open(host, say("references.insertCrossReference"), () => { const cmd = command(); if (cmd) host.dispatch(cmd); });

  // One entry for each label, each a kind of its own to the person who chooses.
  const kinds = KINDS.flatMap(([kind, label]) =>
    label ? [{ value: kind as string, label: say(label) }]
    : captionLabels(host.state().doc).map((l) => ({ value: `caption:${labelKey(l)}`, label: l })));
  const kindOf = (t: ReferenceTarget): string => (t.kind === "caption" ? `caption:${labelKey(t.sequence!)}` : t.kind);
  const kind = select(kinds, kinds.find((k) => targets.some((t) => kindOf(t) === k.value))?.value);
  const filter = document.createElement("input");
  filter.type = "search";
  filter.placeholder = say("references.typeToFindIt");
  const list = document.createElement("select");
  list.size = 8;
  const form = document.createElement("select");
  const empty = note("cw-ref-note");
  const preview = note("cw-ref-prev");
  shell.body.append(row(field(say("references.referTo"), kind), field(say("common.find"), filter)), field(say("references.whichOne"), list), empty, field(say("references.show"), form), preview);

  const labelOf = (t: ReferenceTarget): string => {
    const indent = t.kind === "heading" ? "  ".repeat((t.level ?? 1) - 1) : "";
    const number = t.number && t.kind !== "caption" ? `${t.number}  ` : "";
    return indent + number + (t.text || say("references.text2"));
  };
  const refresh = (): void => {
    const cmd = command();
    const last = cmd && tried(host.state(), cmd)?.ops.at(-1);
    preview.textContent = last?.type === "insertRuns" ? textOfRuns(last.runs) : "";
    ok.disabled = !last;
  };
  const showForms = (): void => {
    const target = list.value === "" ? undefined : chosen();
    const before = form.value;
    setOptions(form, target ? referenceForms(target).map((f) => ({ value: f, label: formLabel(target, f) })) : [], before);
    form.disabled = !target;
    refresh();
  };
  const showTargets = (): void => {
    const words = filter.value.toLowerCase().split(/\s+/).filter(Boolean);
    const ofKind = targets.map((t, i) => ({ t, i })).filter(({ t }) => kindOf(t) === kind.value);
    const found = ofKind.filter(({ t }) => words.every((w) => labelOf(t).toLowerCase().includes(w)));
    setOptions(list, found.map(({ t, i }) => ({ value: String(i), label: labelOf(t) })));
    if (found[0]) list.value = String(found[0].i);
    const isCaption = kind.value.startsWith("caption:");
    empty.textContent = found.length > 0 ? "" : ofKind.length > 0 ? say("references.nothingMatches")
      : isCaption ? say("references.thereIsNoWithACaption", { label: kind.selectedOptions[0]?.text ?? "" })
      : say("references.thereAreNoneInThisDocument");
    form.value = ""; // the usual form of this kind
    showForms();
  };
  kind.addEventListener("change", showTargets);
  filter.addEventListener("input", showTargets);
  filter.addEventListener("keydown", (e) => {
    if (e.key === "ArrowDown") { e.preventDefault(); list.focus(); }
  });
  list.addEventListener("change", showForms);
  list.addEventListener("dblclick", () => ok.click());
  form.addEventListener("change", refresh);
  showTargets();
  setTimeout(() => filter.focus(), 0);
}
