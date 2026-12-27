// Form fields of Word's older kind: FORMCHECKBOX, FORMTEXT, FORMDROPDOWN. What they are is in the
// w:ffData of their beginning. Here each is a content control, which can be ticked, chosen from and
// filled in, and `carried` keeps the field for the .docx (export/docx/formFields.ts).
import { FORM_BLANK, type SdtType } from "@cw/shared";
import { carry, CARRY } from "./carry";
import type { IRSdtProps } from "./types";
import { attr, el, els, numAttr, onOff, type XmlNode } from "./xml";

const KINDS: Record<string, SdtType> = { CHECKBOX: "checkbox", TEXT: "plainText", DROPDOWN: "dropDown" };

export const formKind = (instruction: string): SdtType | undefined => KINDS[/^\s*FORM(CHECKBOX|TEXT|DROPDOWN)(?![^\s\\])/i.exec(instruction)?.[1]?.toUpperCase() ?? ""];

/** What a list shows for one of its entries, which can be empty. */
export const shownEntry = (entry: string): string => entry || FORM_BLANK;
export const TICKED = "\u2612";
export const UNTICKED = "\u2610";

/** What a field that begins like this says about itself. */
export function formState(begin: XmlNode): { enabled: boolean; ticked: boolean; entries: string[]; chosen: number } {
  const data = el(begin, "w:ffData");
  const box = data && el(data, "w:checkBox");
  const list = data && el(data, "w:ddList");
  const entries = list ? els(list, "w:listEntry").map((e) => attr(e, "w:val") ?? "") : [];
  const chosen = (list && (numAttr(el(list, "w:result"), "w:val") ?? numAttr(el(list, "w:default"), "w:val"))) ?? 0;
  return {
    enabled: (data && onOff(el(data, "w:enabled"))) ?? true,
    ticked: (box && (onOff(el(box, "w:checked")) ?? onOff(el(box, "w:default")))) ?? false,
    entries,
    chosen: entries[chosen] === undefined ? 0 : chosen,
  };
}

/** The control for a field, and what it shows. Word shows its own box and the chosen entry,
 *  whatever the file has there as text. */
export function formField(begin: XmlNode, instruction: string): { props: IRSdtProps; shows?: string } | undefined {
  const type = formKind(instruction);
  if (!type) return undefined;
  const { enabled, ticked, entries, chosen } = formState(begin);
  const props: IRSdtProps = { type };
  const instr: XmlNode = { tagName: "w:instrText", attributes: { "xml:space": "preserve" }, children: [instruction] };
  const carried = carry({ tagName: "w:r", attributes: {}, children: [begin, instr] }, CARRY.formField);
  // Without its beginning it can't be written as a field, and is a control in the file, too.
  if (carried?.["w:fldChar"]) props.carried = carried;
  if (!enabled) props.lockContent = true;
  if (type === "plainText") return { props };
  if (type === "checkbox") return { props: { ...props, checked: ticked }, shows: ticked ? TICKED : UNTICKED };
  props.listItems = [...new Set(entries)].map((value) => ({ display: shownEntry(value), value }));
  return { props, shows: shownEntry(entries[chosen] ?? "") };
}
