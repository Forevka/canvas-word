// The form for one source: the fields that its type has, and how it will be listed.
import { formatBibliography, plainText, sentenceCase, SOURCE_TYPES, type CitationStyleId, type Source, type SourceName, type SourceType } from "@cw/shared";
import { cleanSources, type CitationsOptions } from "./host";
import { button, check, el, field, link } from "./parts";

const TYPES: Record<SourceType, string> = {
  book: "Book", chapter: "Chapter of a book", article: "Journal or newspaper article", conference: "Conference paper", thesis: "Thesis or dissertation",
  report: "Report", webpage: "Web page", standard: "Standard", law: "Law or regulation", other: "Something else",
};

type TextKey = "title" | "containerTitle" | "publisher" | "publisherPlace" | "volume" | "issue" | "pages" | "edition" | "DOI" | "ISBN" | "URL" | "number" | "genre" | "language";
type Key = TextKey | "author" | "editor" | "translator" | "date" | "accessed";

const LABELS: Record<Exclude<Key, "date" | "accessed">, string> = {
  title: "Title", author: "Authors", editor: "Editors", translator: "Translators", containerTitle: "Part of", publisher: "Publisher", publisherPlace: "Place", volume: "Volume", issue: "Issue",
  pages: "Pages", edition: "Edition", DOI: "DOI", ISBN: "ISBN", URL: "Web address", number: "Number", genre: "Kind", language: "Language (such as en or uk)",
};
const OF_TYPE: Partial<Record<SourceType, Partial<typeof LABELS>>> = {
  book: { pages: "Number of pages" },
  chapter: { title: "Chapter title", containerTitle: "Book title", editor: "Editors of the book" },
  article: { title: "Article title", containerTitle: "Journal or newspaper", number: "Article number" },
  conference: { title: "Paper title", containerTitle: "Conference or proceedings" },
  thesis: { publisher: "University", genre: "Kind (such as PhD thesis)" },
  report: { publisher: "Organisation", genre: "Kind (such as White paper)", number: "Report number" },
  webpage: { title: "Page title", containerTitle: "Website", publisher: "Published by" },
  standard: { publisher: "Organisation", genre: "Kind (such as National standard)", number: "Number of the standard" },
  law: { publisher: "Issued by", genre: "Kind (such as Act or Decree)", number: "Number of the law" },
};
const SHOWN: Record<SourceType, Key[]> = {
  book: ["title", "author", "date", "edition", "publisher", "publisherPlace", "ISBN"],
  chapter: ["title", "author", "containerTitle", "editor", "date", "pages", "publisher", "publisherPlace"],
  article: ["title", "author", "containerTitle", "date", "volume", "issue", "pages", "DOI"],
  conference: ["title", "author", "containerTitle", "date", "pages", "publisher", "publisherPlace", "DOI"],
  thesis: ["title", "author", "publisher", "date", "genre", "URL"],
  report: ["title", "author", "publisher", "date", "number", "genre", "URL"],
  webpage: ["title", "author", "containerTitle", "date", "URL", "accessed"],
  standard: ["title", "number", "publisher", "date", "genre", "URL"],
  law: ["title", "number", "genre", "publisher", "date", "URL"],
  other: ["title", "author", "containerTitle", "publisher", "date", "pages", "URL"],
};
/** Under "More fields". */
const MORE: Record<SourceType, Key[]> = {
  book: ["editor", "translator", "volume", "pages", "DOI", "URL", "accessed", "language"],
  chapter: ["translator", "edition", "volume", "ISBN", "DOI", "URL", "accessed", "language"],
  article: ["number", "URL", "accessed", "publisher", "language"],
  conference: ["editor", "volume", "ISBN", "URL", "accessed", "language"],
  thesis: ["publisherPlace", "pages", "number", "DOI", "accessed", "language"],
  report: ["publisherPlace", "pages", "DOI", "accessed", "language"],
  webpage: ["publisher", "language"],
  standard: ["author", "publisherPlace", "accessed", "language"],
  law: ["author", "containerTitle", "publisherPlace", "volume", "issue", "pages", "accessed", "language"],
  other: ["editor", "translator", "publisherPlace", "volume", "issue", "number", "edition", "genre", "ISBN", "DOI", "accessed", "language"],
};
const WIDE: Key[] = ["title", "author", "editor", "translator", "containerTitle", "URL", "date", "accessed"];
const SMALL: Key[] = ["volume", "issue", "pages"];
const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];

export interface SourceFormOptions {
  /** What to start with; a new source without it. */
  source?: Source;
  style: CitationStyleId;
  language?: string;
  host: CitationsOptions;
  /** The label of the button that keeps it. */
  saveLabel: string;
  /** Offers to keep it in the library as well. */
  toLibrary: boolean;
  onSave(source: Source, toLibrary: boolean): void;
  onBack(): void;
}

/** Fills `body` and `foot`. `signal` ends it. */
export function showSourceForm(body: HTMLElement, foot: HTMLElement, o: SourceFormOptions, signal: AbortSignal): void {
  let draft: Source = structuredClone(o.source ?? { tag: "", type: "article" });
  const set = <K extends keyof Source>(key: K, value: Source[K] | undefined): void => {
    if (value === undefined || value === "") delete draft[key];
    else draft[key] = value;
    says();
  };

  const type = el("select");
  for (const t of SOURCE_TYPES) type.append(new Option(TYPES[t], t));
  const fields = el("div", "cw-cite-grid");
  const more = el("div", "cw-cite-grid");
  const details = el("details", undefined, el("summary", undefined, "More fields"), more);
  const preview = el("div");
  const error = el("div", "cw-cite-error");
  error.setAttribute("role", "alert");
  const keep = check("Also keep it in my library", false);
  keep.row.hidden = !o.toLibrary;

  const text = (key: TextKey, label: string): HTMLElement => {
    const input = el("input");
    input.type = key === "URL" ? "url" : "text";
    input.value = draft[key] ?? "";
    input.addEventListener("input", () => set(key, input.value.trim()));
    const f = field(label, input, WIDE.includes(key) ? "" : SMALL.includes(key) ? "third" : "half");
    if (key === "title") {
      const lower = link("Use sentence case", () => {
        input.value = sentenceCase(input.value);
        set("title", input.value.trim());
        input.focus();
      });
      lower.title = "Only the first word of the title in capitals, as APA, Harvard, Vancouver and IEEE write it";
      f.firstElementChild!.append(lower);
      input.setAttribute("aria-label", label);
    }
    return f;
  };

  const people = (key: "author" | "editor" | "translator", label: string): HTMLElement => {
    const rows = el("div", "cw-cite-people");
    const one = label.replace(/s( of the book)?$/, "").toLowerCase();
    let list: SourceName[] = draft[key]?.map((n) => ({ ...n })) ?? [];
    const store = (): void => {
      const named = list.filter((n) => n.family || n.given || n.literal);
      set(key, named.length ? named : undefined);
    };
    const draw = (focusLast = false): void => {
      rows.replaceChildren();
      list.forEach((n, i) => {
        const part = (at: "family" | "given" | "literal", hint: string): HTMLInputElement => {
          const input = el("input");
          input.placeholder = hint;
          input.setAttribute("aria-label", `${hint}, ${one} ${i + 1}`);
          input.value = n[at] ?? "";
          input.addEventListener("input", () => {
            if (input.value.trim()) n[at] = input.value.trim();
            else delete n[at];
            store();
          });
          return input;
        };
        const remove = button("×", () => {
          list.splice(i, 1);
          store();
          draw();
        }, "cw-cite-x");
        remove.title = `Remove ${one} ${i + 1}`;
        remove.setAttribute("aria-label", remove.title);
        const whole = n.literal !== undefined;
        rows.append(el("div", "person", ...(whole ? [part("literal", "Organisation")] : [part("family", "Last name"), part("given", "First name")]), remove));
      });
      const add = (n: SourceName): void => {
        list.push(n);
        draw(true);
      };
      rows.append(el("div", "add", link(`Add ${/^[aeiou]/.test(one) ? "an" : "a"} ${one}`, () => add({})), link("Add an organisation", () => add({ literal: "" }))));
      if (focusLast) rows.querySelectorAll<HTMLElement>(".person")[list.length - 1]?.querySelector("input")?.focus();
    };
    if (list.length === 0 && key === "author") list = [{}];
    draw();
    const group = el("div", "cw-cite-field", el("div", "label", label), rows);
    group.setAttribute("role", "group");
    group.setAttribute("aria-label", label);
    return group;
  };

  const date = (label: string, value: { year?: string; month?: number; day?: number }, store: (d: { year?: string; month?: number; day?: number }) => void, today = false): HTMLElement[] => {
    const now: { year?: string; month?: number; day?: number } = { ...value };
    const year = el("input");
    year.value = now.year ?? "";
    const month = el("select");
    month.append(new Option("–", ""), ...MONTHS.map((m, i) => new Option(m, String(i + 1))));
    month.value = String(now.month ?? "");
    const day = el("input");
    day.inputMode = "numeric";
    day.value = String(now.day ?? "");
    const read = (): void => {
      const d = Number(day.value);
      store({
        ...(year.value.trim() ? { year: year.value.trim() } : {}), ...(month.value ? { month: Number(month.value) } : {}),
        ...(month.value && Number.isInteger(d) && d >= 1 && d <= 31 ? { day: d } : {}),
      });
    };
    for (const c of [year, month, day]) c.addEventListener("input", read);
    const out = [field(`${label}year`, year, "third"), field(`${label}month`, month, "third"), field(`${label}day`, day, "third")];
    if (today) {
      year.setAttribute("aria-label", `${label}year`);
      out[0]!.firstElementChild!.append(link("Today", () => {
        const t = new Date();
        year.value = String(t.getFullYear());
        month.value = String(t.getMonth() + 1);
        day.value = String(t.getDate());
        read();
      }));
    }
    for (const f of out) f.firstElementChild!.firstChild!.textContent = f.firstElementChild!.firstChild!.textContent!.replace(/^./, (c) => c.toUpperCase());
    return out;
  };

  const draw = (): void => {
    type.value = draft.type;
    const build = (key: Key): HTMLElement[] => {
      if (key === "date") {
        return date("", draft, (d) => {
          for (const k of ["year", "month", "day"] as const) set(k, d[k]);
        });
      }
      if (key === "accessed") return date("Seen in ", draft.accessed ?? {}, (d) => set("accessed", d.year ? d : undefined), true);
      const label = OF_TYPE[draft.type]?.[key] ?? LABELS[key];
      return [key === "author" || key === "editor" || key === "translator" ? people(key, label) : text(key, label)];
    };
    fields.replaceChildren(...SHOWN[draft.type].flatMap(build));
    more.replaceChildren(...MORE[draft.type].flatMap(build));
    says();
  };

  const says = (): void => {
    const [entry] = formatBibliography({ [draft.tag]: draft }, { style: o.style, ...(o.language ? { language: o.language } : {}) });
    const said = entry ? plainText(entry.text).trim() : "";
    preview.textContent = draft.title || draft.author || draft.URL ? said : "Fill in the title to see it.";
  };

  type.addEventListener("change", () => {
    draft.type = type.value as SourceType;
    draw();
  });

  const top: HTMLElement[] = [];
  if (o.host.lookup) {
    const find = el("input");
    find.placeholder = "DOI, ISBN, web address or title";
    const status = el("div", "cw-cite-note");
    status.setAttribute("role", "status");
    const go = button("Fill in", () => void fill());
    const fill = async (): Promise<void> => {
      const query = find.value.trim();
      if (!query || go.disabled) return;
      go.disabled = true;
      status.textContent = "Looking it up…";
      try {
        const [found] = cleanSources(await o.host.lookup!(query));
        if (signal.aborted) return;
        if (found) {
          draft = { ...draft, ...found, tag: draft.tag };
          draw();
        }
        status.textContent = found ? "Filled in. Please check it." : "Nothing was found. You can fill it in yourself.";
      } catch {
        status.textContent = "It couldn't be looked up right now. You can fill it in yourself.";
      } finally {
        go.disabled = false;
      }
    };
    find.addEventListener("keydown", (e) => {
      if (e.key !== "Enter") return;
      e.preventDefault();
      void fill();
    });
    const f = field("Look it up", find);
    f.append(el("div", "cw-cite-with", find, go));
    top.push(f, status);
  }
  body.replaceChildren(...top, field("Type of source", type), fields, details, el("div", "cw-cite-says", el("span", "cw-cite-note", "In the list of sources"), preview), keep.row, error);
  body.scrollTop = 0;

  const save = (): void => {
    if (!draft.title && !draft.author && !draft.URL) {
      error.textContent = "Give at least a title, an author or a web address.";
      return;
    }
    if (draft.URL && !/^[a-z][a-z0-9+.-]*:/i.test(draft.URL)) draft.URL = `https://${draft.URL}`;
    leave();
    o.onSave(draft, keep.input.checked);
  };
  const leave = (): void => void (body.onkeydown = null);
  const back = (): void => {
    leave();
    o.onBack();
  };
  foot.replaceChildren(button("Back", back), el("div", "spacer"), button(o.saveLabel, save, "cw-cite-btn primary"));
  body.onkeydown = (e) => {
    if (e.key !== "Enter" || !(e.target instanceof HTMLInputElement) || e.defaultPrevented) return;
    e.preventDefault();
    save();
  };
  signal.addEventListener("abort", leave, { once: true });
  draw();
  (o.source ? fields.querySelector("input") : top.length ? body.querySelector("input") : type)?.focus();
}
