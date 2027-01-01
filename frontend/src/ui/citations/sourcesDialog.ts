// "Sources": everything the document can cite, to search, correct, merge, import and export.
import { byAlphabet, CITATION_STYLES, deriveCitations, duplicateSources, findSource, matchesSource, mergeSources, readSources, sourcesOf, toBibtex, Works, type CitationOrder, type CitationStyleId, type Source } from "@cw/shared";
import { addSourceOps, addSourcesCmd, citationCounts, citeInsteadCmd, editSourceCmd, mergeSourcesCmd, missingSources, removeSourcesCmd, setCitationOrderCmd, setCitationStyleCmd } from "../../editor/citations";
import { createDialogShell } from "../dialogShell";
import { cleanSources, stylesFor, type CitationEnv } from "./host";
import { button, CSS, el, field, link, shortName, sourceRow } from "./parts";
import { showSourceForm } from "./sourceForm";

const times = (n: number): string => (n === 0 ? "not cited" : n === 1 ? "cited once" : `cited ${n} times`);
const count = (n: number): string => (n === 1 ? "1 source" : `${n} sources`);

/** `tag`: opens this source to edit. */
export function showSources(env: CitationEnv, tag?: string): void {
  const doc = (): ReturnType<CitationEnv["state"]>["doc"] => env.state().doc;
  const sources = (): Source[] => [...sourcesOf(doc()).values()];
  const shell = createDialogShell({ surfaces: env.surfaces, prefix: "cw-cite", cssId: "cw-cite-styles", css: CSS, title: "Sources", onClose: env.focus });
  const { body, foot, titleEl, signal, modal } = shell;
  const wasWide = modal.offsetWidth;
  modal.classList.add("wide");
  // It is placed by its right edge.
  modal.style.left = `${Math.max(8, modal.offsetLeft - (modal.offsetWidth - wasWide))}px`;

  const search = el("input");
  search.type = "search";
  search.placeholder = "Search the sources";
  search.setAttribute("aria-label", "Search the sources");
  const style = el("select");
  style.setAttribute("aria-label", "Citation style");
  style.title = "Citation style";
  const order = el("select");
  order.setAttribute("aria-label", "Order of the numbers");
  order.title = "Order of the numbers";
  order.append(new Option("Numbered as cited", "cited"), new Option("Numbered by the alphabet", "alphabet"));
  const doubles = el("div", "cw-cite-warn");
  const missing = el("div", "cw-cite-list");
  let drawn: unknown;
  const list = el("div", "cw-cite-list");
  const status = el("div", "cw-cite-note");
  status.setAttribute("role", "status");
  /** The source that is asked about before it is deleted. */
  let asked: string | null = null;
  /** The view that is shown, when the document changes under it. */
  let redraw: (() => void) | null = null;

  const drawMissing = (all: Source[]): void => {
    const lost = missingSources(doc());
    missing.hidden = lost.length === 0;
    missing.replaceChildren(...lost.slice(0, 8).map(({ tag, count: n, became }) => {
      const use = (s: string): void => {
        env.dispatch(citeInsteadCmd(tag, s));
        status.textContent = "The citation has a source again.";
      };
      const other = el("select");
      other.setAttribute("aria-label", `Source for ${tag}`);
      other.append(new Option(all.length ? "Choose a source…" : "There are no sources yet", ""), ...all.map((s) => new Option(`${shortName(s)} ${s.title ?? ""}`.slice(0, 90), s.tag)));
      other.addEventListener("change", () => other.value && use(other.value));
      return el("div", "cw-cite-warn", el("span", undefined, `“${tag}” is ${times(n)}, but it isn’t among the sources${became ? ` any more. It was merged into ${shortName(became)}` : ""}.`),
        ...(became ? [button(`Cite ${shortName(became)}`, () => use(became.tag))] : []), el("div", undefined, other));
    }));
    if (lost.length > 8) missing.append(el("div", "cw-cite-note", `${lost.length - 8} more cited sources are missing.`));
  };
  const draw = (): void => {
    const all = sources();
    const counts = citationCounts(doc());
    const { style: current, order: now } = deriveCitations(doc());
    const { numbered } = CITATION_STYLES.find((s) => s.id === current)!;
    const found = all.filter((s) => matchesSource(s, search.value));
    // As in the document's own list, if that goes by the alphabet.
    const shown = numbered && now === "alphabet" ? byAlphabet(found, current) : found.sort((a, b) => shortName(a).localeCompare(shortName(b)));
    const groups = duplicateSources(all);
    doubles.hidden = groups.length === 0;
    doubles.replaceChildren(
      el("span", undefined, groups.length === 1 ? `“${groups[0]![0]!.title ?? shortName(groups[0]![0]!)}” is here more than once.` : `${groups.length} sources are here more than once.`),
      button("Merge duplicates", () => {
        // The one that is cited most is likely the best kept.
        const sorted = groups.map((g) => [...g].sort((a, b) => (counts.get(b.tag) ?? 0) - (counts.get(a.tag) ?? 0)));
        env.dispatch(mergeSourcesCmd(sorted.map((g) => g.map((s) => s.tag)), sorted.map((g) => mergeSources(g))));
        status.textContent = "Merged. The citations point to the source that was kept.";
      }),
    );
    if (doc() !== drawn) drawMissing(all);
    drawn = doc();
    style.replaceChildren(...stylesFor(env.host, doc()).map((s) => new Option(s.name, s.id)));
    style.value = current;
    order.hidden = !numbered;
    order.value = now;
    list.replaceChildren(...shown.map((s) => {
      const cited = counts.get(s.tag) ?? 0;
      if (asked === s.tag) {
        const box = el("div", "cw-cite-warn", el("span", undefined, `Delete “${s.title ?? shortName(s)}”? ${cited ? `It is ${times(cited)}. Its citations keep their text, but no longer follow the style, and are marked until you choose another source for them.` : ""}`));
        const no = button("Keep", () => {
          asked = null;
          draw();
          list.querySelector<HTMLElement>(`[data-tag="${window.CSS.escape(s.tag)}"] button`)?.focus();
        });
        box.append(button("Delete", () => {
          asked = null;
          env.dispatch(removeSourcesCmd([s.tag]));
          status.textContent = "Deleted. Undo brings it back.";
          search.focus();
        }, "cw-cite-btn danger"), no);
        return box;
      }
      const row = sourceRow(s, times(cited));
      row.dataset["tag"] = s.tag;
      const act = (label: string, run: () => void, danger = false): HTMLButtonElement => {
        const b = link(label, run, danger);
        b.setAttribute("aria-label", `${label} ${shortName(s)}`);
        return b;
      };
      const acts = el("div", "acts", act("Edit", () => edit(s)));
      if (env.host.library) {
        const save = act("Save to library", () => {
          save.disabled = true;
          const { withCitation: _, formerTags: __, ...work } = s;
          env.host.library!.add(work).then(
            () => { status.textContent = `${shortName(s)} is in your library now.`; },
            () => { status.textContent = "Your library couldn't be opened right now."; save.disabled = false; },
          );
        });
        acts.append(save);
      }
      acts.append(act("Delete", () => {
        asked = s.tag;
        draw();
        list.querySelector<HTMLElement>(".cw-cite-warn button")?.focus();
      }, true));
      row.append(acts);
      return row;
    }));
    if (shown.length === 0) {
      list.append(el("div", "cw-cite-note", all.length ? "No source matches." : "There are no sources yet. Add one, or import the list that you keep in Zotero, Mendeley, EndNote or another program."));
    }
    exportBtn.disabled = all.length === 0;
  };

  const main = (note = ""): void => {
    titleEl.textContent = "Sources";
    status.textContent = note;
    body.replaceChildren(el("div", "cw-cite-bar", el("div", "grow", search), style, order), missing, doubles, list, status);
    foot.replaceChildren(
      button("Add a source", () => edit()), button("Import…", importView), ...(env.host.library ? [button("My library…", libraryView)] : []), exportBtn,
      el("div", "spacer"), button("Close", shell.close, "cw-cite-btn primary"),
    );
    redraw = draw;
    draw();
    search.focus();
  };

  const edit = (s?: Source): void => {
    redraw = null;
    titleEl.textContent = s ? "Edit source" : "New source";
    const { style: current, language } = deriveCitations(doc());
    showSourceForm(body, foot, {
      ...(s ? { source: s } : {}), style: current, ...(language ? { language } : {}), host: env.host, saveLabel: s ? "Save" : "Add", toLibrary: !s && !!env.host.library, onBack: () => main(),
      onSave: (next, toLibrary) => {
        if (toLibrary) env.host.library!.add(next).catch((e: unknown) => console.warn("[wordcanvas] the library didn't take a source:", e));
        const had = !s && findSource(sources(), next);
        env.dispatch(s ? editSourceCmd(s.tag, next, s) : addSourcesCmd([next]));
        main(had ? `${shortName(had)} is in the document already.` : s ? "Saved. The citations and the list of sources follow." : "Added.");
      },
    }, signal);
  };

  const importView = (): void => {
    redraw = null;
    titleEl.textContent = "Import sources";
    const text = el("textarea");
    text.placeholder = "Paste the text of a list of sources here";
    text.spellcheck = false;
    const file = el("input");
    file.type = "file";
    file.accept = ".bib,.bibtex,.ris,.json,.txt";
    file.hidden = true;
    const note = el("div", "cw-cite-note");
    note.setAttribute("role", "status");
    const go = button("Import", () => {
      const { added } = addSourceOps(doc(), read);
      env.dispatch(addSourcesCmd(read));
      main(`${count(added)} added.`);
    }, "cw-cite-btn primary");
    let read: Source[] = [];
    const parse = (): void => {
      const { sources: found, skipped } = readSources(text.value);
      read = found;
      const { added } = addSourceOps(doc(), read);
      go.disabled = added === 0;
      const same = read.length - added;
      note.textContent = !text.value.trim() ? "" : read.length === 0 && skipped ? "Nothing in this list has a title, an author or an address, so there is nothing to import."
        : read.length === 0 ? "No sources were found in this text. It has to be BibTeX, RIS or CSL-JSON, which every reference manager can export."
        : `${count(read.length)} found${same ? `, ${same} of them listed already` : ""}.${skipped ? ` ${skipped} more ${skipped > 1 ? "have" : "has"} no title, author or address, and can't be used.` : ""}`;
    };
    const load = async (f: File | undefined): Promise<void> => {
      if (!f) return;
      text.value = await f.text();
      parse();
    };
    text.addEventListener("input", parse);
    text.addEventListener("dragover", (e) => e.preventDefault());
    text.addEventListener("drop", (e) => {
      if (!e.dataTransfer?.files.length) return;
      e.preventDefault();
      void load(e.dataTransfer.files[0]);
    });
    file.addEventListener("change", () => void load(file.files?.[0]));
    body.replaceChildren(
      el("div", undefined, "Choose a file from Zotero, Mendeley, EndNote or a library's website (.bib, .ris or .json), or paste its text."),
      el("div", undefined, button("Choose a file…", () => file.click()), file), field("Or paste it", text), note,
    );
    foot.replaceChildren(button("Back", () => main()), el("div", "spacer"), go);
    parse();
    text.focus();
  };

  const libraryView = (): void => {
    redraw = null;
    titleEl.textContent = "My library";
    const query = el("input");
    query.type = "search";
    query.placeholder = "Search my library";
    query.setAttribute("aria-label", "Search my library");
    const rows = el("div", "cw-cite-list");
    let round = 0;
    const load = async (): Promise<void> => {
      const mine = ++round;
      try {
        const found = cleanSources(await env.host.library!.list(query.value.trim() || undefined));
        if (mine !== round || signal.aborted) return;
        const works = new Works<Source>();
        for (const s of sources()) works.add(s, s);
        rows.replaceChildren(...found.slice(0, 200).map((s) => {
          const row = sourceRow(s);
          const here = !!works.find(s);
          const add = link(here ? "In the document" : "Add", () => {
            env.dispatch(addSourcesCmd([s]));
            add.textContent = "In the document";
            add.disabled = true;
          });
          add.disabled = here;
          row.append(el("div", "acts", add));
          return row;
        }));
        if (found.length === 0) rows.append(el("div", "cw-cite-note", query.value.trim() ? "No source matches." : "Your library is empty."));
      } catch {
        if (mine === round) rows.replaceChildren(el("div", "cw-cite-note", "Your library couldn't be opened right now."));
      }
    };
    let timer = 0;
    query.addEventListener("input", () => {
      clearTimeout(timer);
      timer = window.setTimeout(() => void load(), 180);
    });
    body.replaceChildren(query, rows);
    foot.replaceChildren(button("Back", () => main()));
    void load();
    query.focus();
  };

  const exportBtn = button("Export", () => {
    const a = el("a");
    a.href = URL.createObjectURL(new Blob([toBibtex(sources())], { type: "application/x-bibtex;charset=utf-8" }));
    a.download = "sources.bib";
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 1000);
    status.textContent = `${count(sources().length)} saved as sources.bib.`;
  });
  exportBtn.title = "Save the sources as a BibTeX file, which other programs can import";

  search.addEventListener("input", draw);
  style.addEventListener("change", () => env.dispatch(setCitationStyleCmd(style.value as CitationStyleId)));
  order.addEventListener("change", () => env.dispatch(setCitationOrderCmd(order.value as CitationOrder)));
  // Drawing anew takes the focus from a button and closes an open list, so not when somebody types.
  const shows = (): string => JSON.stringify([sources(), [...citationCounts(doc())], missingSources(doc()), deriveCitations(doc()).style, deriveCitations(doc()).order]);
  let shown = shows();
  env.watch(() => {
    if (shown === (shown = shows())) return;
    redraw?.();
  }, signal);
  const first = tag ? sourcesOf(doc()).get(tag) : undefined;
  if (first) edit(first);
  else main();
}
