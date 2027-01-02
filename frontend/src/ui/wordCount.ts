// Word count (the status bar's word item, and Review ▸ Proofing). Not in the editor's first
// chunk: editorApp loads it when it is asked for.

import { leftOut, type CountOptions, type Document, type Paragraph, type TextCounts } from "@cw/shared";
import type { LayoutTree, PlacedBlock } from "../layout/layoutTree";
import { createDialogShell } from "./dialogShell";
import type { SurfaceManager } from "./surfaceManager";
import { say } from "../texts/en/wordCount";
import { formatNumber } from "../texts/texts";

const CSS = `
.cw-wc-backdrop{position:fixed;inset:0;z-index:1100;background:rgba(20,22,26,.30);}
.cw-wc-modal{position:fixed;width:min(380px,94vw);max-height:88vh;display:flex;flex-direction:column;background:#fff;
  border:1px solid #d0d5dd;border-radius:10px;box-shadow:0 18px 56px rgba(0,0,0,.30);
  font:13px/1.5 system-ui,"Segoe UI",Arial,sans-serif;color:#1a1a2e;overflow:hidden;}
.cw-wc-head{display:flex;align-items:center;justify-content:space-between;padding:12px 16px;border-bottom:1px solid #e6e8eb;cursor:move;}
.cw-wc-head h2{margin:0;font-size:15px;font-weight:600;color:#201f1e;}
.cw-wc-x{border:none;background:transparent;font-size:20px;line-height:1;cursor:pointer;color:#605e5c;width:28px;height:28px;border-radius:6px;}
.cw-wc-x:hover{background:#e8eaed;color:#201f1e;}
.cw-wc-body{padding:10px 16px 14px;overflow:auto;display:flex;flex-direction:column;gap:12px;}
.cw-wc-body table{border-collapse:collapse;width:100%;}
.cw-wc-body th{font-weight:600;text-align:right;color:#5f6368;padding:2px 0 4px 12px;}
.cw-wc-body tbody th{text-align:left;font-weight:400;color:inherit;padding-left:0;}
.cw-wc-body td{text-align:right;font-variant-numeric:tabular-nums;padding:3px 0 3px 12px;}
.cw-wc-body tbody tr{border-top:1px solid #eef0f2;}
.cw-wc-body fieldset{border:none;margin:0;padding:0;display:flex;flex-direction:column;gap:4px;}
.cw-wc-body legend{padding:0 0 4px;font-weight:600;color:#3c4043;}
.cw-wc-body label{display:flex;align-items:center;gap:8px;}
.cw-wc-body input[type=number]{width:96px;height:28px;border:1px solid #c8c6c4;border-radius:6px;padding:0 8px;font:inherit;color:inherit;background:transparent;}
.cw-wc-goal{font-weight:600;color:#3c4043;}
.cw-wc-foot{display:flex;justify-content:flex-end;padding:10px 16px;border-top:1px solid #e6e8eb;}
.cw-wc-foot button{height:30px;padding:0 16px;border-radius:6px;font:inherit;font-weight:600;cursor:pointer;border:1px solid #2b579a;background:#2b579a;color:#fff;}
:root[data-theme="dark"] .cw-wc-modal{background:#26282c;color:#e6e6e6;border-color:#4a4a4a;}
:root[data-theme="dark"] .cw-wc-head,:root[data-theme="dark"] .cw-wc-foot,:root[data-theme="dark"] .cw-wc-body tbody tr{border-color:#34373c;}
:root[data-theme="dark"] .cw-wc-head h2,:root[data-theme="dark"] .cw-wc-body legend,:root[data-theme="dark"] .cw-wc-goal{color:#f0f0f0;}
:root[data-theme="dark"] .cw-wc-body th{color:#9aa0a6;}
:root[data-theme="dark"] .cw-wc-body tbody th{color:inherit;}
`;

export interface SelectedRange {
  para: Paragraph;
  start: number;
  end: number;
}

/** Lines with text on them, and on how many pages they are. */
export function countLines(tree: LayoutTree, doc: Document, options: CountOptions, selected?: SelectedRange[]): { lines: number; pages: number } {
  const without = selected ? new Set<string>() : leftOut(doc, options);
  const wanted = selected && new Map(selected.map((r) => [r.para.id, r]));
  let [lines, pages] = [0, 0];
  const count = (blocks: PlacedBlock[] | undefined): void => {
    for (const b of blocks ?? []) {
      if (without.has(b.blockId)) continue;
      for (const row of b.table?.rows ?? []) for (const cell of row.cells) count(cell.blocks);
      const range = wanted?.get(b.blockId);
      if (wanted && !range) continue;
      for (const { fragments } of b.lines) {
        const [first, last] = [fragments[0], fragments.at(-1)];
        if (first && last && (!range || (first.startOffset < range.end && last.endOffset > range.start))) lines++;
      }
    }
  };
  for (const page of tree.pages) {
    const before = lines;
    count(page.blocks);
    if (options.headersFooters || selected) for (const band of [page.header, page.footer]) count(band);
    if (lines > before) pages++;
  }
  return { lines, pages: selected ? pages : tree.pages.length };
}

export interface WordCountDialogOptions {
  surfaces: SurfaceManager;
  counts(): { document: TextCounts & { lines: number; pages: number }; selection: (TextCounts & { lines: number; pages: number }) | null };
  /** What the document has that can be left out. */
  parts: Record<keyof CountOptions, boolean>;
  options: CountOptions;
  onOptions(options: CountOptions): void;
  goal(): number | undefined;
  /** Absent when the user may not change the document. */
  setGoal?: ((words: number | null) => void) | undefined;
  onClose(): void;
}

type Counts = TextCounts & { lines: number; pages: number };
const ROWS = [
  ["wordCount.pages", (n) => n.pages],
  ["wordCount.words", (n) => n.words],
  ["wordCount.charsNoSpaces", (n) => n.charsNoSpaces],
  ["wordCount.chars", (n) => n.chars],
  ["wordCount.paragraphs", (n) => n.paragraphs],
  ["wordCount.lines", (n) => n.lines],
] as const satisfies readonly (readonly [string, (n: Counts) => number])[];
const PARTS = [
  ["notes", "wordCount.notes", false],
  ["headersFooters", "wordCount.headersFooters", false],
  ["tables", "wordCount.tables", true],
  ["captions", "wordCount.captions", true],
  ["bibliography", "wordCount.bibliography", true],
] as const satisfies readonly (readonly [keyof CountOptions, string, boolean])[];

export function showWordCount(o: WordCountDialogOptions): { refresh(): void; close(): void } {
  const shell = createDialogShell({ surfaces: o.surfaces, prefix: "cw-wc", cssId: "cw-wc-styles", css: CSS, title: say("wordCount.wordCount"), onClose: o.onClose });
  shell.modal.addEventListener("keydown", (e) => e.stopPropagation()); // typing here isn't typing in the document
  const table = document.createElement("table");
  shell.body.append(table);

  const refresh = (): void => {
    const { document: all, selection } = o.counts();
    const cell = (tag: "th" | "td", text: string, scope?: string): HTMLElement => {
      const c = document.createElement(tag);
      c.textContent = text;
      if (scope) c.setAttribute("scope", scope);
      return c;
    };
    const rows = ROWS.map(([label, of]) => {
      const tr = document.createElement("tr");
      tr.append(cell("th", say(label), "row"), ...(selection ? [cell("td", formatNumber(of(selection)))] : []), cell("td", formatNumber(of(all))));
      return tr;
    });
    const body = document.createElement("tbody");
    body.append(...rows);
    if (selection) {
      const head = document.createElement("thead");
      const tr = document.createElement("tr");
      tr.append(document.createElement("td"), cell("th", say("wordCount.selection"), "col"), cell("th", say("wordCount.document"), "col"));
      head.append(tr);
      table.replaceChildren(head, body);
    } else table.replaceChildren(body);
  };

  const options = { ...o.options };
  const offered = PARTS.filter(([key]) => o.parts[key]);
  if (offered.length > 0) {
    const set = document.createElement("fieldset");
    const legend = document.createElement("legend");
    legend.textContent = say("wordCount.countAlso");
    set.append(legend);
    for (const [key, text, byDefault] of offered) {
      const label = document.createElement("label");
      const box = document.createElement("input");
      box.type = "checkbox";
      box.checked = options[key] ?? byDefault;
      box.addEventListener("change", () => {
        options[key] = box.checked;
        o.onOptions({ ...options });
        refresh();
      });
      label.append(box, say(text));
      set.append(label);
    }
    shell.body.append(set);
  }

  const setGoal = o.setGoal;
  if (setGoal) {
    const label = document.createElement("label");
    const text = document.createElement("span");
    text.className = "cw-wc-goal";
    text.textContent = say("wordCount.goal");
    const input = document.createElement("input");
    input.type = "number";
    input.min = "1";
    input.step = "100";
    input.placeholder = say("common.none");
    input.setAttribute("aria-label", say("wordCount.goalInWords"));
    input.value = String(o.goal() ?? "");
    const apply = (): void => {
      const words = Math.round(Number(input.value));
      const next = Number.isFinite(words) && words > 0 ? words : null;
      if (next !== (o.goal() ?? null)) setGoal(next);
    };
    input.addEventListener("change", apply);
    input.addEventListener("keydown", (e) => {
      if (e.key === "Enter") shell.close();
    });
    label.append(text, input, say("wordCount.goalUnit"));
    shell.body.append(label);
  }

  const done = document.createElement("button");
  done.type = "button";
  done.textContent = say("common.close");
  done.addEventListener("click", () => shell.close());
  shell.foot.append(done);
  refresh();
  setTimeout(() => done.focus(), 0);
  return { refresh, close: () => shell.close() };
}
