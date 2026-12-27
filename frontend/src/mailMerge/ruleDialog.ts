// Words that depend on the recipient: "If First name is empty, then … otherwise …".

import { joinLines, mergeFieldLabel, parseFieldInstruction, splitMergeFields, textOfRuns, wordFieldName, type CharStyle, type FieldSpec, type IfOp } from "@cw/shared";
import type { SurfaceManager } from "../ui/surfaceManager";
import { button, input, make, openDialog, select } from "./dom";

export type Rule = Extract<FieldSpec, { type: "IF" }>;

const TESTS = [["=", "is"], ["<>", "is not"], ["empty", "is empty"], ["filled", "is not empty"], [">", "is more than"], ["<", "is less than"]] as const;
type Test = (typeof TESTS)[number][0];

/** As it is in a rule, and as people see it. */
export const toShown = (text: string): string => splitMergeFields(text).map((part, i) => (i % 2 ? mergeFieldLabel(parseFieldInstruction(part).args[0] ?? "") : part)).join("");
/** A straight quotation mark would end the text. */
export const toStored = (text: string): string => text.replace(/"/g, "”").replace(/«([^«»]+)»/g, (_, name: string) => `{ MERGEFIELD ${wordFieldName(name)} }`);

/** Whether the dialog can show it: one field, compared with a text. */
export const isRule = (spec: FieldSpec | undefined): spec is Rule =>
  spec?.type === "IF" && /^«[^«»]+»$/.test(toShown(spec.operandA)) && toShown(spec.operandB) === spec.operandB && TESTS.some(([t]) => t === spec.op);

export interface RuleDialogDeps {
  surfaces: SurfaceManager;
  fields: string[];
  /** One that is there already, to be changed. */
  rule?: Rule | undefined;
  /** What its words look like. */
  style: CharStyle;
  onApply(rule: Rule): void;
  onClose(): void;
}

export function openRuleDialog(d: RuleDialogDeps): void {
  const shell = openDialog(d.surfaces, d.rule ? "Change the rule" : "Words that depend on the recipient", d.onClose);
  const own = d.rule && toShown(d.rule.operandA).slice(1, -1);
  const same = own && d.fields.find((f) => mergeFieldLabel(wordFieldName(f)) === mergeFieldLabel(own));
  const fields = own && !same ? [own, ...d.fields] : d.fields;
  const field = select("Field", fields.map((f) => [f, f] as const), same ?? own ?? fields[0]!);
  const empty = d.rule?.operandB === "";
  const test = select<Test>("Condition", TESTS, !d.rule ? "=" : empty && d.rule.op === "=" ? "empty" : empty && d.rule.op === "<>" ? "filled" : (d.rule.op as Test));
  const value = input("text", "Value", d.rule?.operandB ?? "");
  value.className = "cw-mm-grow";
  const text = (label: string, content: string): [HTMLTextAreaElement, HTMLElement] => {
    const area = make("textarea");
    area.rows = 2;
    area.value = toShown(content);
    area.setAttribute("aria-label", label);
    const add = select(`Add a field to: ${label}`, [["", "Add a field…"], ...fields.map((f) => [f, f] as const)], "");
    add.addEventListener("change", () => {
      area.setRangeText(`«${add.value}»`, area.selectionStart, area.selectionEnd, "end");
      add.value = "";
      area.focus();
    });
    return [area, make("div", "cw-mm-stack", make("div", "cw-mm-row", make("span", "cw-mm-grow", label), add as HTMLSelectElement), area)];
  };
  const [yes, yesRow] = text("then write", d.rule ? textOfRuns(d.rule.trueRuns) : "");
  const [no, noRow] = text("otherwise write", d.rule ? textOfRuns(d.rule.falseRuns) : "");
  const update = (): void => {
    value.style.display = test.value === "empty" || test.value === "filled" ? "none" : "";
  };
  test.addEventListener("change", update);
  update();
  const error = make("p", "cw-mm-error");
  error.setAttribute("role", "alert");
  const apply = (): void => {
    if (!yes.value.trim() && !no.value.trim()) {
      error.textContent = "Say what to write.";
      yes.focus();
      return;
    }
    const [op, operandB]: [IfOp, string] = test.value === "empty" ? ["=", ""] : test.value === "filled" ? ["<>", ""] : [test.value, value.value.trim().replace(/"/g, "”")];
    const runs = (area: HTMLTextAreaElement): Rule["trueRuns"] => {
      const text = toStored(joinLines(area.value, " "));
      return text ? [{ text, style: { ...d.style } }] : [];
    };
    d.onApply({ type: "IF", operandA: `{ MERGEFIELD ${wordFieldName(field.value)} }`, op, operandB, trueRuns: runs(yes), falseRuns: runs(no) });
    shell.close();
  };
  shell.body.replaceChildren(
    make("div", "cw-mm-row", make("span", "", "If"), field as HTMLSelectElement, test as HTMLSelectElement, value),
    yesRow, noRow, error,
    make("p", "cw-mm-note", "For example: if First name is empty, then write “Dear Sir or Madam”, otherwise write “Dear «First name»”."),
  );
  shell.foot.replaceChildren(button("Cancel", shell.close), button(d.rule ? "Change" : "Insert", apply, "primary"));
  field.focus();
}
