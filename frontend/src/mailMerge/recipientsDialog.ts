// Who the letters go to: from a file, from copied cells, or typed in.

import { parseDelimited, type TextEncoding } from "@cw/shared";
import type { SurfaceManager } from "../ui/surfaceManager";
import { button, input, make, openDialog, select } from "./dom";
import { pasteCells, readFile, readPasted, readText, tidy, type RecipientList } from "./list";

/** Rows that are there at once; the rest comes with a button, below them or above. */
const PAGE = 100;

const ENCODINGS: [TextEncoding, string][] = [
  ["utf-8", "Unicode (UTF-8)"], ["windows-1252", "Western European (Windows)"], ["windows-1251", "Cyrillic (Windows)"], ["utf-16le", "Unicode (UTF-16)"], ["utf-16be", "Unicode (UTF-16, big-endian)"],
];

const blank = (): RecipientList => ({ fields: ["First name", "Last name", "Address"], rows: Array.from({ length: 5 }, () => ["", "", ""]), on: Array.from({ length: 5 }, () => true) });

export interface RecipientsDialogDeps {
  surfaces: SurfaceManager;
  list: RecipientList | undefined;
  /** Said at every change and when it closes. */
  onChange(list: RecipientList | undefined): void;
  onClose(): void;
}

export function openRecipientsDialog(d: RecipientsDialogDeps): void {
  let list = d.list && { ...d.list, fields: [...d.list.fields], rows: d.list.rows.map((r) => [...r]), on: [...d.list.on] };
  const shell = openDialog(d.surfaces, "Recipients", () => {
    d.onChange(list && tidy(list));
    d.onClose();
  });
  shell.modal.classList.add("wide");
  shell.modal.style.left = `${Math.max(4, (window.innerWidth - shell.modal.offsetWidth) / 2)}px`; // it was placed as a narrow one
  const error = make("p", "cw-mm-error");
  error.setAttribute("role", "alert");
  const privacy = make("p", "cw-mm-note", "The list stays on this page and is gone when you close it. It is not saved in the document, so nobody you share the document with can see it.");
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
    const open = button("Open a file…", () => pick.click(), "primary");
    const paste = make("textarea");
    paste.rows = 4;
    paste.placeholder = "Copy the cells in Excel or Google Sheets, click here and paste.";
    paste.setAttribute("aria-label", "Paste copied cells here");
    paste.addEventListener("paste", (e) => {
      const text = e.clipboardData?.getData("text/plain") ?? "";
      e.preventDefault();
      void load(() => readPasted(text));
    });
    shell.body.replaceChildren(
      make("p", "", "The first row has the names of the fields, such as Name or Company. Each row below it is a recipient."),
      make("div", "cw-mm-row", open, pick, make("span", "cw-mm-note", "An Excel workbook (.xlsx) or a list with commas, semicolons or tabs (.csv)")),
      paste,
      make("div", "cw-mm-row", button("Type them in", () => {
        list = blank();
        showList();
        shell.body.querySelector<HTMLInputElement>("tbody input[type=text]")?.focus();
      }), ...(list ? [button("Back to the list", () => showList())] : [])),
      error, privacy,
    );
    shell.foot.replaceChildren(button("Close", shell.close));
    open.focus();
  };

  const showList = (): void => {
    const l = list!;
    error.textContent = "";
    let filter = "";
    let [first, limit] = [0, PAGE];
    const count = make("span");
    count.setAttribute("aria-live", "polite");
    const all = input("checkbox", "A letter for all in the list");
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
      count.textContent = filled.length === 0 ? "No recipients yet" : on === filled.length ? `${on} ${on === 1 ? "recipient" : "recipients"}` : `${on} of ${filled.length} recipients`;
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
      head.replaceChildren(make("th", "", all), ...l.fields.map((name, c) => make("th", "", cell(`Name of field ${c + 1}`, name, -1, c, (v) => (l.fields[c] = v)))));
      const shown = matching();
      rows.replaceChildren(...shown.slice(first, first + limit).map((r) => {
        const tick = input("checkbox", `A letter for recipient ${r + 1}`);
        tick.checked = l.on[r]!;
        const tr = make("tr", l.on[r] ? "" : "off", make("td", "", tick), ...l.fields.map((name, c) => make("td", "", cell(`${name || `Field ${c + 1}`}, recipient ${r + 1}`, l.rows[r]![c] ?? "", r, c, (v) => (l.rows[r]![c] = v)))));
        tr.dataset["row"] = String(r);
        tick.addEventListener("change", () => {
          l.on[r] = tick.checked;
          tr.classList.toggle("off", !tick.checked);
          changed();
        });
        return tr;
      }));
      more.hidden = shown.length <= first + limit;
      more.textContent = `Show more (${shown.length - first - limit})`;
      earlier.hidden = first === 0;
      earlier.textContent = `Show earlier ones (${first})`;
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
    const search = input("search", "Find in the list");
    search.placeholder = "Find in the list";
    search.className = "cw-mm-grow";
    search.addEventListener("input", () => {
      filter = search.value.trim().toLowerCase();
      [first, limit] = [0, PAGE];
      draw();
    });
    const grid = make("div", "cw-mm-grid", earlier, make("table", "", make("thead", "", head), rows), more);
    const encoding = l.file && select("Letters look wrong? Read the file as", ENCODINGS, l.file.encoding);
    encoding?.addEventListener("change", () => void load(() => readText(l.file!.bytes, encoding.value)));
    shell.body.replaceChildren(
      make("div", "cw-mm-row", search, count),
      grid,
      make("div", "cw-mm-row",
        button("Add a row", () => {
          addRow();
          rows.lastElementChild?.querySelector<HTMLInputElement>("input[type=text]")?.focus();
        }),
        button("Add a field", () => {
          l.fields.push("");
          for (const r of l.rows) r.push("");
          draw();
          head.lastElementChild?.querySelector("input")?.focus();
        }),
        ...(encoding ? [make("label", "", "Letters look wrong? Read the file as", encoding as HTMLSelectElement)] : [])),
      error, privacy,
    );
    shell.foot.replaceChildren(button("Another list…", showStart, "", "Take the recipients from another place"), button("Done", shell.close, "primary"));
    draw();
    shell.foot.querySelector<HTMLButtonElement>(".primary")!.focus();
  };

  if (list) showList();
  else showStart();
}
