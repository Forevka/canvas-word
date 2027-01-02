// "Sources": everything the document can cite, to search, correct, merge, import and export.
import { byAlphabet, CITATION_STYLES, deriveCitations, duplicateSources, findSource, matchesSource, mergeSources, readSources, sourcesOf, toBibtex, Works, type CitationOrder, type CitationStyleId, type Source } from "@cw/shared";
import { addSourceOps, addSourcesCmd, citationCounts, citeInsteadCmd, editSourceCmd, mergeSourcesCmd, missingSources, removeSourcesCmd, setCitationOrderCmd, setCitationStyleCmd } from "../../editor/citations";
import { createDialogShell } from "../dialogShell";
import { cleanSources, stylesFor, type CitationEnv } from "./host";
import { button, CSS, el, field, link, shortName, sourceRow } from "./parts";
import { showSourceForm } from "./sourceForm";
import { say } from "../../texts/en/sources";

const times = (n: number): string => (n === 0 ? say("sources.notCited") : say("sources.citedTimes", { n }));

/** `tag`: opens this source to edit. */
export function showSources(env: CitationEnv, tag?: string): void {
  const doc = (): ReturnType<CitationEnv["state"]>["doc"] => env.state().doc;
  const sources = (): Source[] => [...sourcesOf(doc()).values()];
  const shell = createDialogShell({ surfaces: env.surfaces, prefix: "cw-cite", cssId: "cw-cite-styles", css: CSS, title: say("sources.sources"), onClose: env.focus });
  const { body, foot, titleEl, signal, modal } = shell;
  const wasWide = modal.offsetWidth;
  modal.classList.add("wide");
  // It is placed by its right edge.
  modal.style.left = `${Math.max(8, modal.offsetLeft - (modal.offsetWidth - wasWide))}px`;

  const search = el("input");
  search.type = "search";
  search.placeholder = say("sources.searchTheSources");
  search.setAttribute("aria-label", say("sources.searchTheSources"));
  const style = el("select");
  style.setAttribute("aria-label", say("sources.citationStyle"));
  style.title = say("sources.citationStyle");
  const order = el("select");
  order.setAttribute("aria-label", say("sources.orderOfTheNumbers"));
  order.title = say("sources.orderOfTheNumbers");
  order.append(new Option(say("sources.numberedAsCited"), "cited"), new Option(say("sources.numberedByTheAlphabet"), "alphabet"));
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
        status.textContent = say("sources.theCitationHasASourceAgain");
      };
      const other = el("select");
      other.setAttribute("aria-label", say("sources.sourceFor", { tag }));
      other.append(new Option(all.length ? say("sources.chooseASource") : say("sources.thereAreNoSourcesYet"), ""), ...all.map((s) => new Option(`${shortName(s)} ${s.title ?? ""}`.slice(0, 90), s.tag)));
      other.addEventListener("change", () => other.value && use(other.value));
      return el("div", "cw-cite-warn", el("span", undefined, became ? say("sources.missingMerged", { tag, n, name: shortName(became) }) : say("sources.missing", { tag, n })),
        ...(became ? [button(say("sources.cite", { name: shortName(became) }), () => use(became.tag))] : []), el("div", undefined, other));
    }));
    if (lost.length > 8) missing.append(el("div", "cw-cite-note", say("sources.moreMissing", { n: lost.length - 8 })));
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
      el("span", undefined, groups.length === 1 ? say("sources.isHereMoreThanOnce", { name: groups[0]![0]!.title ?? shortName(groups[0]![0]!) }) : say("sources.severalTwice", { n: groups.length })),
      button(say("sources.mergeDuplicates"), () => {
        // The one that is cited most is likely the best kept.
        const sorted = groups.map((g) => [...g].sort((a, b) => (counts.get(b.tag) ?? 0) - (counts.get(a.tag) ?? 0)));
        env.dispatch(mergeSourcesCmd(sorted.map((g) => g.map((s) => s.tag)), sorted.map((g) => mergeSources(g))));
        status.textContent = say("sources.mergedTheCitationsPointToThe");
      }),
    );
    if (doc() !== drawn) drawMissing(all);
    drawn = doc();
    style.replaceChildren(...stylesFor(env.host, doc()).map((s) => new Option(say(`common.style.${s.id}`), s.id)));
    style.value = current;
    order.hidden = !numbered;
    order.value = now;
    list.replaceChildren(...shown.map((s) => {
      const cited = counts.get(s.tag) ?? 0;
      if (asked === s.tag) {
        const box = el("div", "cw-cite-warn", el("span", undefined, [say("sources.deleteAsk", { name: s.title ?? shortName(s) }), ...(cited ? [say("sources.deleteCited", { n: cited })] : [])].join(" ")));
        const no = button(say("sources.keep"), () => {
          asked = null;
          draw();
          list.querySelector<HTMLElement>(`[data-tag="${window.CSS.escape(s.tag)}"] button`)?.focus();
        });
        box.append(button(say("common.delete"), () => {
          asked = null;
          env.dispatch(removeSourcesCmd([s.tag]));
          status.textContent = say("sources.deletedUndoBringsItBack");
          search.focus();
        }, "cw-cite-btn danger"), no);
        return box;
      }
      const row = sourceRow(s, times(cited));
      row.dataset["tag"] = s.tag;
      const act = (label: string, run: () => void, danger = false): HTMLButtonElement => {
        const b = link(label, run, danger);
        b.setAttribute("aria-label", say("sources.actionFor", { action: label, name: shortName(s) }));
        return b;
      };
      const acts = el("div", "acts", act(say("common.edit"), () => edit(s)));
      if (env.host.library) {
        const save = act(say("sources.saveToLibrary"), () => {
          save.disabled = true;
          const { withCitation: _, formerTags: __, ...work } = s;
          env.host.library!.add(work).then(
            () => { status.textContent = say("sources.isInYourLibraryNow", { name: shortName(s) }); },
            () => { status.textContent = say("sources.yourLibraryCouldntBeOpenedRight"); save.disabled = false; },
          );
        });
        acts.append(save);
      }
      acts.append(act(say("common.delete"), () => {
        asked = s.tag;
        draw();
        list.querySelector<HTMLElement>(".cw-cite-warn button")?.focus();
      }, true));
      row.append(acts);
      return row;
    }));
    if (shown.length === 0) {
      list.append(el("div", "cw-cite-note", all.length ? say("sources.noSourceMatches") : say("sources.thereAreNoSourcesYetAdd")));
    }
    exportBtn.disabled = all.length === 0;
  };

  const main = (note = ""): void => {
    titleEl.textContent = say("sources.sources");
    status.textContent = note;
    body.replaceChildren(el("div", "cw-cite-bar", el("div", "grow", search), style, order), missing, doubles, list, status);
    foot.replaceChildren(
      button(say("sources.addASource"), () => edit()), button(say("sources.import"), importView), ...(env.host.library ? [button(say("sources.myLibraryOpen"), libraryView)] : []), exportBtn,
      el("div", "spacer"), button(say("common.close"), shell.close, "cw-cite-btn primary"),
    );
    redraw = draw;
    draw();
    search.focus();
  };

  const edit = (s?: Source): void => {
    redraw = null;
    titleEl.textContent = s ? say("sources.editSource") : say("sources.newSource");
    const { style: current, language } = deriveCitations(doc());
    showSourceForm(body, foot, {
      ...(s ? { source: s } : {}), style: current, ...(language ? { language } : {}), host: env.host, saveLabel: s ? say("common.save") : say("common.add"), toLibrary: !s && !!env.host.library, onBack: () => main(),
      onSave: (next, toLibrary) => {
        if (toLibrary) env.host.library!.add(next).catch((e: unknown) => console.warn("[wordcanvas] the library didn't take a source:", e));
        const had = !s && findSource(sources(), next);
        env.dispatch(s ? editSourceCmd(s.tag, next, s) : addSourcesCmd([next]));
        main(had ? say("sources.isInTheDocumentAlready", { name: shortName(had) }) : s ? say("sources.savedTheCitationsAndTheList") : say("sources.added"));
      },
    }, signal);
  };

  const importView = (): void => {
    redraw = null;
    titleEl.textContent = say("sources.importSources");
    const text = el("textarea");
    text.placeholder = say("sources.pasteTheTextOfAList");
    text.spellcheck = false;
    const file = el("input");
    file.type = "file";
    file.accept = ".bib,.bibtex,.ris,.json,.txt";
    file.hidden = true;
    const note = el("div", "cw-cite-note");
    note.setAttribute("role", "status");
    const go = button(say("sources.import2"), () => {
      const { added } = addSourceOps(doc(), read);
      env.dispatch(addSourcesCmd(read));
      main(say("sources.addedCount", { n: added }));
    }, "cw-cite-btn primary");
    let read: Source[] = [];
    const parse = (): void => {
      const { sources: found, skipped } = readSources(text.value);
      read = found;
      const { added } = addSourceOps(doc(), read);
      go.disabled = added === 0;
      const same = read.length - added;
      note.textContent = !text.value.trim() ? "" : read.length === 0 && skipped ? say("sources.nothingInThisListHasA")
        : read.length === 0 ? say("sources.noSourcesWereFoundInThis")
        : [same ? say("sources.foundSome", { n: read.length, same }) : say("sources.foundCount", { n: read.length }), ...(skipped ? [say("sources.skipped", { n: skipped })] : [])].join(" ");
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
      el("div", undefined, say("sources.chooseAFileFromZoteroMendeley")),
      el("div", undefined, button(say("sources.chooseAFile"), () => file.click()), file), field(say("sources.orPasteIt"), text), note,
    );
    foot.replaceChildren(button(say("common.back"), () => main()), el("div", "spacer"), go);
    parse();
    text.focus();
  };

  const libraryView = (): void => {
    redraw = null;
    titleEl.textContent = say("sources.myLibrary");
    const query = el("input");
    query.type = "search";
    query.placeholder = say("sources.searchMyLibrary");
    query.setAttribute("aria-label", say("sources.searchMyLibrary"));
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
          const add = link(here ? say("sources.inTheDocument") : say("common.add"), () => {
            env.dispatch(addSourcesCmd([s]));
            add.textContent = say("sources.inTheDocument");
            add.disabled = true;
          });
          add.disabled = here;
          row.append(el("div", "acts", add));
          return row;
        }));
        if (found.length === 0) rows.append(el("div", "cw-cite-note", query.value.trim() ? say("sources.noSourceMatches") : say("sources.yourLibraryIsEmpty")));
      } catch {
        if (mine === round) rows.replaceChildren(el("div", "cw-cite-note", say("sources.yourLibraryCouldntBeOpenedRight")));
      }
    };
    let timer = 0;
    query.addEventListener("input", () => {
      clearTimeout(timer);
      timer = window.setTimeout(() => void load(), 180);
    });
    body.replaceChildren(query, rows);
    foot.replaceChildren(button(say("common.back"), () => main()));
    void load();
    query.focus();
  };

  const exportBtn = button(say("sources.export"), () => {
    const a = el("a");
    a.href = URL.createObjectURL(new Blob([toBibtex(sources())], { type: "application/x-bibtex;charset=utf-8" }));
    a.download = "sources.bib";
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 1000);
    status.textContent = say("sources.savedCount", { n: sources().length });
  });
  exportBtn.title = say("sources.saveTheSourcesAsABibtex");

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
