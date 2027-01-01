// Who the letters go to: from a file, from copied cells, or typed in.

import { parseDelimited, type TextEncoding } from "@cw/shared";
import type { SurfaceManager } from "../ui/surfaceManager";
import { button, input, make, openDialog, select } from "./dom";
import { pasteCells, readFile, readPasted, readText, tidy, type RecipientList } from "./list";
import { say } from "../texts/en/mailMerge";

/** Rows that are there at once; the rest comes with a button, below them or above. */
const PAGE = 100;

const encodings = (): [TextEncoding, string][] => [
  ["utf-8", "Unicode (UTF-8)"], ["windows-1252", say("mailMerge.westernEuropean")], ["windows-1251", say("mailMerge.cyrillic")], ["utf-16le", "Unicode (UTF-16)"], ["utf-16be", "Unicode (UTF-16, big-endian)"],
];

const blank = (): RecipientList => ({ fields: [say("mailMerge.firstName"), say("mailMerge.lastName"), say("mailMerge.address")], rows: Array.from({ length: 5 }, () => ["", "", ""]), on: Array.from({ length: 5 }, () => true) });

export interface RecipientsDialogDeps {
  surfaces: SurfaceManager;
  list: RecipientList | undefined;
  /** Said at every change and when it closes. */
  onChange(list: RecipientList | undefined): void;
  onClose(): void;
}

export function openRecipientsDialog(d: RecipientsDialogDeps): void {
  let list = d.list && { ...d.list, fields: [...d.list.fields], rows: d.list.rows.map((r) => [...r]), on: [...d.list.on] };
  const shell = openDialog(d.surfaces, say("mailMerge.recipients"), () => {
    d.onChange(list && tidy(list));
    d.onClose();
  });
  shell.modal.classList.add("wide");
  shell.modal.style.left = `${Math.max(4, (window.innerWidth - shell.modal.offsetWidth) / 2)}px`; // it was placed as a narrow one
  const error = make("p", "cw-mm-error");
  error.setAttribute("role", "alert");
  const privacy = make("p", "cw-mm-note", say("mailMerge.theListStaysOnThisPage"));
  const load = async (read: () => RecipientList | Promise<RecipientList>): Promise<void> => {
    error.textContent = "";
    try {
      const next = await read();
      if (shell.signal.aborted) return;
      list = next;
      showList();
    } catch (e) {
      error.textContent = e instanceof Error ? e.message : String(e);
    }
  };

  const showStart = (): void => {
    error.textContent = "";
    const pick = input("file");
    pick.accept = ".csv,.tsv,.txt,.xlsx,.xlsm";
    pick.hidden = true;
    pick.addEventListener("change", () => {
      const file = pick.files?.[0];
      pick.value = "";
      if (file) void load(async () => readFile(new Uint8Array(await file.arrayBuffer())));
    });
    const open = button(say("mailMerge.openAFile"), () => pick.click(), "primary");
    const paste = make("textarea");
    paste.rows = 4;
    paste.placeholder = say("mailMerge.copyTheCellsInExcelOr");
    paste.setAttribute("aria-label", say("mailMerge.pasteCopiedCellsHere"));
    paste.addEventListener("paste", (e) => {
      const text = e.clipboardData?.getData("text/plain") ?? "";
      e.preventDefault();
      void load(() => readPasted(text));
    });
    shell.body.replaceChildren(
      make("p", "", say("mailMerge.theFirstRowHasTheNames")),
      make("div", "cw-mm-row", open, pick, make("span", "cw-mm-note", say("mailMerge.anExcelWorkbookOrAList"))),
      paste,
      make("div", "cw-mm-row", button(say("mailMerge.typeThemIn"), () => {
        list = blank();
        showList();
        shell.body.querySelector<HTMLInputElement>("tbody input[type=text]")?.focus();
      }), ...(list ? [button(say("mailMerge.backToTheList"), () => showList())] : [])),
      error, privacy,
    );
    shell.foot.replaceChildren(button(say("common.close"), shell.close));
    open.focus();
  };

  const showList = (): void => {
    const l = list!;
    error.textContent = "";
    let filter = "";
    let [first, limit] = [0, PAGE];
    const count = make("span");
    count.setAttribute("aria-live", "polite");
    const all = input("checkbox", say("mailMerge.letterForAll"));
    const head = make("tr");
    const rows = make("tbody");
    const more = button("", () => {
      limit += PAGE * 5;
      draw();
    });
    const earlier = button("", () => {
      const from = Math.max(0, first - PAGE * 5);
      limit += first - from;
      first = from;
      // The rows that were there stay where they are.
      const below = grid.scrollHeight - grid.scrollTop;
      draw();
      grid.scrollTop = grid.scrollHeight - below;
    });
    const matching = (): number[] => l.rows.flatMap((row, i) => (!filter || row.some((c) => c.toLowerCase().includes(filter)) ? [i] : []));
    const changed = (): void => {
      const filled = l.rows.flatMap((row, i) => (row.some((c) => c.trim()) ? [i] : []));
      const on = filled.filter((i) => l.on[i]).length;
      count.textContent = filled.length === 0 ? say("mailMerge.noRecipientsYet") : on === filled.length ? say("mailMerge.recipientCount", { n: on }) : say("mailMerge.recipientsOf", { on, all: filled.length });
      const shown = matching();
      const ticked = shown.filter((i) => l.on[i]).length;
      all.checked = ticked > 0 && ticked === shown.length;
      all.indeterminate = ticked > 0 && ticked < shown.length;
      d.onChange(tidy(l));
    };
    const cell = (label: string, value: string, row: number, column: number, set: (v: string) => void): HTMLInputElement => {
      // An input has no line breaks, and an address in one cell has; it only changes when it is typed in.
      const i = input("text", label, value.replace(/\n/g, ", "));
      if (value.includes("\n")) i.title = value;
      i.addEventListener("input", () => set(i.value));
      i.addEventListener("change", changed);
      i.addEventListener("paste", (e) => {
        const text = e.clipboardData?.getData("text/plain") ?? "";
        if (!/[\t\n]./.test(text)) return;
        e.preventDefault();
        pasteCells(l, parseDelimited(text, "\t"), row, column);
        draw();
      });
      i.addEventListener("keydown", (e) => {
        if (e.key !== "Enter" || e.isComposing) return;
        e.preventDefault();
        if (row === l.rows.length - 1) addRow();
        [...rows.rows].find((tr) => Number(tr.dataset["row"]) > row)?.querySelectorAll<HTMLInputElement>("input[type=text]")[column]?.focus();
      });
      return i;
    };
    const draw = (): void => {
      head.replaceChildren(make("th", "", all), ...l.fields.map((name, c) => make("th", "", cell(say("mailMerge.nameOfField", { number: c + 1 }), name, -1, c, (v) => (l.fields[c] = v)))));
      const shown = matching();
      rows.replaceChildren(...shown.slice(first, first + limit).map((r) => {
        const tick = input("checkbox", say("mailMerge.letterForOne", { number: r + 1 }));
        tick.checked = l.on[r]!;
        const tr = make("tr", l.on[r] ? "" : "off", make("td", "", tick), ...l.fields.map((name, c) => make("td", "", cell(say("mailMerge.recipientCell", { field: name || say("mailMerge.fieldNumber", { number: c + 1 }), number: r + 1 }), l.rows[r]![c] ?? "", r, c, (v) => (l.rows[r]![c] = v)))));
        tr.dataset["row"] = String(r);
        tick.addEventListener("change", () => {
          l.on[r] = tick.checked;
          tr.classList.toggle("off", !tick.checked);
          changed();
        });
        return tr;
      }));
      more.hidden = shown.length <= first + limit;
      more.textContent = say("mailMerge.showMore", { count: shown.length - first - limit });
      earlier.hidden = first === 0;
      earlier.textContent = say("mailMerge.showEarlierOnes", { count: first });
      changed();
    };
    const addRow = (): void => {
      l.rows.push(l.fields.map(() => ""));
      l.on.push(true);
      if (filter) search.value = filter = "";
      // The end of a long list, not all of it.
      if (l.rows.length > first + limit + 1) [first, limit] = [l.rows.length - PAGE, PAGE];
      else limit = Math.max(limit, l.rows.length - first);
      draw();
    };
    all.addEventListener("change", () => {
      for (const i of matching()) l.on[i] = all.checked;
      draw();
    });
    const search = input("search", say("mailMerge.findInTheList"));
    search.placeholder = say("mailMerge.findInTheList");
    search.className = "cw-mm-grow";
    search.addEventListener("input", () => {
      filter = search.value.trim().toLowerCase();
      [first, limit] = [0, PAGE];
      draw();
    });
    const grid = make("div", "cw-mm-grid", earlier, make("table", "", make("thead", "", head), rows), more);
    const encoding = l.file && select(say("mailMerge.lettersLookWrongReadTheFile"), encodings(), l.file.encoding);
    encoding?.addEventListener("change", () => void load(() => readText(l.file!.bytes, encoding.value)));
    shell.body.replaceChildren(
      make("div", "cw-mm-row", search, count),
      grid,
      make("div", "cw-mm-row",
        button(say("mailMerge.addARow"), () => {
          addRow();
          rows.lastElementChild?.querySelector<HTMLInputElement>("input[type=text]")?.focus();
        }),
        button(say("mailMerge.addAField2"), () => {
          l.fields.push("");
          for (const r of l.rows) r.push("");
          draw();
          head.lastElementChild?.querySelector("input")?.focus();
        }),
        ...(encoding ? [make("label", "", say("mailMerge.lettersLookWrongReadTheFile"), encoding as HTMLSelectElement)] : [])),
      error, privacy,
    );
    shell.foot.replaceChildren(button(say("mailMerge.anotherList"), showStart, "", say("mailMerge.takeTheRecipientsFromAnotherPlace")), button(say("common.done"), shell.close, "primary"));
    draw();
    shell.foot.querySelector<HTMLButtonElement>(".primary")!.focus();
  };

  if (list) showList();
  else showStart();
}
