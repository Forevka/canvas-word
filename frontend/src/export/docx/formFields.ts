// Controls that are form fields of Word's older kind (import/docx/formFields.ts) are written as
// those fields again, with what is ticked, chosen or filled in now.
import { isFormField, splitRunsAt, textOfRuns, type Block, type CharStyle, type Paragraph, type SdtProps } from "@cw/shared";
import { PLAIN, xmlOf } from "../../import/docx/carry";
import { formKind, formState, shownEntry, TICKED } from "../../import/docx/formFields";
import { el, parseXml, textOf, type XmlNode } from "../../import/docx/xml";
import { carriedXml } from "./carry";

export interface Form {
  type: SdtProps["type"];
  begin: XmlNode;
  /** The w:instrText. */
  instruction: string;
}
/** A field, or a part of one, of a paragraph. */
interface Part {
  p: Paragraph;
  index: number;
  id: string;
  from: number;
  to: number;
  style: CharStyle;
  controls: string[];
}
/** Where something of a field is written: `says`, how much of the text is said by it. */
export interface FormEdge {
  offset: number;
  xml: string;
  end?: boolean;
  /** The end of a form field. */
  ofForm?: boolean;
  /** The content controls that a form field is in. */
  controls?: string[];
  says?: number;
}

/** The control as a field, or undefined if it isn't one: anybody may have written what it carries. */
export function formOf(props: SdtProps | undefined): Form | undefined {
  if (!props || !isFormField(props)) return undefined;
  const [first, instruction] = carriedXml(props.carried, "formField");
  if (!first?.startsWith("<w:fldChar") || !instruction) return undefined;
  const begin = parseXml(first, "document.xml")[0]!;
  if (formKind(textOf(parseXml(instruction, "document.xml")[0]!)) !== props.type) return undefined;
  begin.attributes["w:fldCharType"] = "begin";
  return { type: props.type, begin, instruction };
}

const node = (tagName: string, attributes: Record<string, string> = {}, children: XmlNode[] = []): XmlNode => ({ tagName, attributes, children });

/** What a field begins with, once its box is ticked or not, or this entry is chosen. */
function changed({ begin }: Form, state: { ticked: boolean } | { chosen: number }): XmlNode {
  const now = formState(begin);
  if ("ticked" in state ? state.ticked === now.ticked : state.chosen === now.chosen) return begin;
  const [kind, name] = "ticked" in state ? (["w:checkBox", "w:checked"] as const) : (["w:ddList", "w:result"] as const);
  const data = el(begin, "w:ffData") ?? node("w:ffData", {}, [node("w:name", { "w:val": "" }), node("w:enabled"), node("w:calcOnExit", { "w:val": "0" }), node("w:checkBox", {}, [node("w:sizeAuto"), node("w:default", { "w:val": "0" })])]);
  const what = el(data, kind);
  if (!what) return begin;
  const rest = what.children.filter((c) => typeof c === "string" || (c as XmlNode).tagName !== name);
  const children = "ticked" in state ? [...rest, node(name, state.ticked ? {} : { "w:val": "0" })] : [node(name, { "w:val": String(state.chosen) }), ...rest];
  const others = begin.children.filter((c) => c !== data);
  return { ...begin, children: [...others, { ...data, children: data.children.includes(what) ? data.children.map((c) => (c === what ? { ...what, children } : c)) : data.children }] };
}

const run = (rPr: string, inner: string): string => `<w:r>${rPr}${inner}</w:r>`;
const mark = (type: "separate" | "end"): string => `<w:fldChar w:fldCharType="${type}"/>`;
/** Word doesn't open a file with an empty entry in a list. A blank keeps the numbers of the others. */
const beginXml = (begin: XmlNode): string => xmlOf(begin, PLAIN)?.replace(/<w:listEntry(?: w:val="")?\/>/g, '<w:listEntry w:val=" "/>') ?? '<w:fldChar w:fldCharType="begin"/>';
const start = (begin: XmlNode, form: Form, rPr: string): string => run(rPr, beginXml(begin)) + run(rPr, form.instruction) + run(rPr, mark("separate"));

/** Text as a sequence of these, or undefined if it is anything else. While a choice is only
 *  suggested, the control has what was chosen before as well. */
function sequence(text: string, entries: readonly string[]): string[] | undefined {
  if (!text) return [];
  for (const e of entries) {
    const rest = e && text.startsWith(e) ? sequence(text.slice(e.length), entries) : undefined;
    if (rest) return [e, ...rest];
  }
  return undefined;
}

/** The form fields among blocks that follow each other, by the paragraphs they are in. */
export function formEdges(blocks: readonly Block[], forms: (id: string) => Form | undefined, rPrXml: (style: CharStyle) => string, lost: (text: string) => void): Map<Block, FormEdge[]> {
  const out = new Map<Block, FormEdge[]>();
  const put = (b: Block, edge: FormEdge): void => void (out.get(b)?.push(edge) ?? out.set(b, [edge]));
  const parts: Part[] = [];
  blocks.forEach((p, index) => {
    if (p.kind !== "paragraph" || p.style.tocEntry) return;
    let at = 0;
    let last: Part | undefined;
    for (const r of p.runs) {
      const from = at;
      at += r.text.length;
      const id = r.text ? r.style.sdtPath?.find(forms) : undefined;
      if (id !== undefined && last?.id === id && last.to === from) last.to = at;
      else if (id !== undefined) parts.push((last = { p, index, id, from, to: at, style: r.style, controls: r.style.sdtPath!.slice(0, r.style.sdtPath!.indexOf(id)) }));
    }
  });
  const lengthOf = (p: Paragraph): number => textOfRuns(p.runs).length;
  const passed = (b: Block): boolean => (b.kind === "paragraph" ? lengthOf(b) === 0 && !b.style.tocEntry : b.kind !== "table" && b.kind !== "custom");
  /** Whether a text field that ends a paragraph goes on in the next one with text. */
  const goesOn = (a: Part, b: Part | undefined): boolean =>
    !!b && b.id === a.id && b.index > a.index && b.from === 0 && a.to === lengthOf(a.p) && (a.p.sdtPath ?? []).join() === (b.p.sdtPath ?? []).join() && blocks.slice(a.index + 1, b.index).every(passed);
  for (let i = 0; i < parts.length; i++) {
    const a = parts[i]!;
    const form = forms(a.id)!;
    const rPr = rPrXml(a.style);
    if (form.type === "plainText") {
      put(a.p, { offset: a.from, xml: start(form.begin, form, rPr), controls: a.controls });
      while (goesOn(parts[i]!, parts[i + 1])) i++;
      const z = parts[i]!;
      put(z.p, { offset: z.to, xml: run(rPrXml(z.style), mark("end")), end: true, ofForm: true, controls: z.controls });
      continue;
    }
    const [, tail] = splitRunsAt(a.p.runs, a.from);
    const text = textOfRuns(splitRunsAt(tail, a.to - a.from)[0]);
    const { entries, chosen } = formState(form.begin);
    const said = form.type === "checkbox" ? (text.match(/[\u2610\u2612]/g) ?? undefined) : sequence(text, entries.map(shownEntry));
    if (!said) {
      lost(text);
      continue;
    }
    let from = 0;
    for (const s of said) {
      const at = text.indexOf(s, from);
      from = at + s.length;
      const begin = changed(form, form.type === "checkbox" ? { ticked: s === TICKED } : { chosen: shownEntry(entries[chosen] ?? "") === s ? chosen : entries.findIndex((e) => shownEntry(e) === s) });
      put(a.p, { offset: a.from + at, xml: start(begin, form, rPr) + run(rPr, mark("end")), says: s.length });
    }
  }
  return out;
}
