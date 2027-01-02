// "Insert citation": find a source by a word or two, Enter to take it, Enter again to insert.
// Pages and words around it are optional.
import { CITATION_STYLES, citationItems, deriveCitations, findSource, makeTag, matchesSource, sourcesOf, Works, type CitationItem, type Source } from "@cw/shared";
import { editCitationCmd, insertCitationCmd, previewCitation, suggestCitationCmd } from "../../editor/citations";
import { createDialogShell } from "../dialogShell";
import { cleanSources, type CitationEnv } from "./host";
import { button, check, CSS, el, field, keepCheck, link, shortName, sourceRow } from "./parts";
import { showSourceForm } from "./sourceForm";
import { say } from "../../texts/en/sources";

/** `fieldId`: the citation to edit; a new one without it. `adding`: to put another source into it. */
export function showCitationBox(env: CitationEnv, fieldId?: string, adding = false): void {
  const doc = (): ReturnType<CitationEnv["state"]>["doc"] => env.state().doc;
  const items: CitationItem[] = fieldId ? (citationItems(doc(), fieldId) ?? []).map((it) => ({ ...it })) : [];
  /** Chosen, but not in the document yet. */
  const coming = new Map<string, Source>();
  /** Those of them that were looked up or typed in, and may be new to the library. */
  const fresh = new Set<string>();
  const sourceOf = (tag: string): Source | undefined => coming.get(tag) ?? sourcesOf(doc()).get(tag);

  const shell = createDialogShell({ surfaces: env.surfaces, prefix: "cw-cite", cssId: "cw-cite-styles", css: CSS, title: "", onClose: env.focus });
  const { body, foot, titleEl, signal } = shell;
  const title = adding ? say("sources.addToThisCitation") : fieldId ? say("sources.editCitation") : say("sources.insertCitation");

  const chosen = el("div");
  chosen.style.cssText = "display:flex;flex-direction:column;gap:8px;";
  const search = el("input");
  search.type = "search";
  search.placeholder = say("sources.searchByAuthorTitleOrYear");
  search.setAttribute("role", "combobox");
  search.setAttribute("aria-expanded", "true");
  search.autocomplete = "off";
  const list = el("div", "cw-cite-list");
  list.setAttribute("role", "listbox");
  list.setAttribute("aria-label", say("sources.sources"));
  list.id = `${titleEl.id}-list`;
  search.setAttribute("aria-controls", list.id);
  const says = el("div");
  const preview = el("div", "cw-cite-says", el("span", "cw-cite-note", say("sources.inTheText")), says);
  preview.setAttribute("aria-live", "polite");
  const searchField = field(say("sources.source"), search);
  const keep = keepCheck();

  const ok = button(fieldId ? say("common.save") : say("common.insert"), () => apply(), "cw-cite-btn primary");
  const apply = (): void => {
    if (ok.disabled) return;
    const used = items.map(trimmed);
    const sources = [...coming.values()].filter((s) => used.some((it) => it.tag === s.tag));
    if (fieldId) env.dispatch((env.suggesting() ? suggestCitationCmd : editCitationCmd)(fieldId, used, sources));
    else env.insert(insertCitationCmd(used, sources));
    if (!keep.row.hidden && keep.input.checked) {
      for (const s of sources) if (fresh.has(s.tag)) env.host.library!.add(s).catch((e: unknown) => console.warn("[wordcanvas] the library didn't take a source:", e));
    }
    shell.close();
  };
  const trimmed = (it: CitationItem): CitationItem => {
    const out = { ...it };
    for (const k of ["locator", "prefix", "suffix"] as const) {
      const t = out[k]?.trim();
      if (t) out[k] = t;
      else delete out[k];
    }
    if (!out.suppressAuthor) delete out.suppressAuthor;
    return out;
  };

  const refresh = (): void => {
    const text = items.length ? previewCitation(env.state(), fieldId, items.map(trimmed), [...coming.values()]) : "";
    preview.hidden = items.length === 0;
    says.textContent = text ?? say("sources.clickInTheTextWhereThe");
    ok.disabled = !text;
    keep.row.hidden = !env.host.library || !items.some((it) => fresh.has(it.tag));
  };

  /** Which chosen sources show their options. */
  const open = new Set<CitationItem>();
  const drawChosen = (): void => {
    const numbered = CITATION_STYLES.find((s) => s.id === deriveCitations(doc()).style)!.numbered;
    chosen.replaceChildren(...items.map((it, i) => {
      const s = sourceOf(it.tag);
      const name = s ? shortName(s) : say("sources.text", { tag: it.tag });
      const input = (key: "locator" | "prefix" | "suffix", label: string, hint: string, size: string): HTMLElement => {
        const box = el("input");
        box.placeholder = hint;
        box.value = it[key] ?? "";
        box.addEventListener("input", () => {
          it[key] = box.value;
          refresh();
        });
        return field(label, box, size);
      };
      const out = check(say("sources.leaveOutTheAuthorBecauseThe"), !!it.suppressAuthor);
      out.input.addEventListener("change", () => {
        it.suppressAuthor = out.input.checked;
        delete it.suppressTitle; // Word's "nothing in the author's place"
        refresh();
      });
      const options = el("div", "cw-cite-grid", input("locator", say("sources.pages"), "12–15", "third"), input("prefix", say("sources.textBefore"), say("sources.seeExample"), "third"), input("suffix", say("sources.textAfter"), "", "third"));
      if (!numbered) options.append(el("div", "cw-cite-field", out.row));
      options.hidden = !open.has(it);
      const toggle = link(open.has(it) ? say("sources.fewerOptions") : say("sources.pagesAndMore"), () => {
        if (!open.delete(it)) open.add(it);
        drawChosen();
        if (open.has(it)) chosen.children[i]?.querySelector("input")?.focus();
      });
      toggle.setAttribute("aria-expanded", String(open.has(it)));
      const remove = button("×", () => {
        items.splice(i, 1);
        drawChosen();
        search.focus();
      }, "cw-cite-x");
      remove.title = say("sources.remove", { name });
      remove.setAttribute("aria-label", remove.title);
      const label = el("div", "name", name);
      label.title = s?.title ?? name;
      return el("div", "cw-cite-chosen", el("div", "top", label, toggle, remove), options);
    }));
    searchField.querySelector("label")!.textContent = say(items.length ? "sources.addAnother" : "sources.source");
    refresh();
  };

  const take = (s: Source, isFresh = false): void => {
    const known = findSource([...sourcesOf(doc()).values(), ...coming.values()], s);
    const tag = known?.tag ?? makeTag(s, { has: (t) => !!sourceOf(t) }, s.tag);
    if (!known) {
      coming.set(tag, { ...s, tag });
      if (isFresh) fresh.add(tag);
    }
    if (!items.some((it) => it.tag === tag)) {
      const it: CitationItem = { tag };
      items.push(it);
      open.clear();
      open.add(it);
    }
    search.value = "";
    found = null;
    drawChosen();
    void drawList();
    search.focus();
  };

  // What can be picked: the document's sources, the user's library, and what a lookup found.
  let picks: { row: HTMLElement; run: () => void }[] = [];
  let at = 0;
  let found: { sources: Source[]; note: string } | null = null;
  let round = 0;
  const mark = (to: number): void => {
    at = Math.max(0, Math.min(picks.length - 1, to));
    picks.forEach((p, i) => {
      p.row.classList.toggle("sel", i === at);
      p.row.setAttribute("aria-selected", String(i === at));
    });
    const row = picks[at]?.row;
    if (row) search.setAttribute("aria-activedescendant", row.id);
    else search.removeAttribute("aria-activedescendant");
    row?.scrollIntoView({ block: "nearest" });
  };
  const drawList = async (): Promise<void> => {
    const mine = ++round;
    const query = search.value.trim();
    const own = [...sourcesOf(doc()).values()].filter((s) => !items.some((it) => it.tag === s.tag) && matchesSource(s, query)).sort((a, b) => shortName(a).localeCompare(shortName(b)));
    const draw = (library: Source[], note = ""): void => {
      picks = [];
      list.replaceChildren();
      const pick = (row: HTMLElement, run: () => void): void => {
        const i = picks.length;
        row.classList.add("pick");
        row.id = `${list.id}-${i}`;
        row.setAttribute("role", "option");
        row.addEventListener("mousedown", (e) => e.preventDefault());
        row.addEventListener("click", run);
        picks.push({ row, run });
        list.append(row);
      };
      const section = (head: string, sources: Source[], isFresh = false): void => {
        if (sources.length === 0) return;
        list.append(el("h3", undefined, head));
        for (const s of sources.slice(0, 30)) pick(sourceRow(s), () => take(s, isFresh));
        if (sources.length > 30) list.append(el("div", "cw-cite-note", say("sources.moreTypeAWordToNarrow", { count: sources.length - 30 })));
      };
      if (found) {
        section(say("sources.found"), found.sources, true);
        if (found.note) list.append(el("div", "cw-cite-note", found.note));
      }
      section(say("sources.inThisDocument"), own);
      const listed = new Works<Source>();
      for (const s of [...own, ...items.flatMap((it) => sourceOf(it.tag) ?? [])]) listed.add(s, s);
      section(say("sources.myLibrary"), library.filter((s) => !listed.find(s)));
      if (note) list.append(el("div", "cw-cite-note", note));
      if (query && env.host.lookup && !found) pick(el("div", "cw-cite-row", el("div", "what", say("sources.lookUp", { query }))), () => void lookUp(query));
      if (picks.length === 0 && !note && items.length === 0) {
        list.append(el("div", "cw-cite-note", query ? say("sources.noSourceMatchesYouCanAdd") : say("sources.thisDocumentHasNoSourcesYet")));
      }
      mark(0);
    };
    draw([]);
    if (!env.host.library) return;
    try {
      await new Promise((r) => setTimeout(r, query ? 180 : 0));
      if (mine !== round || signal.aborted) return;
      const library = cleanSources(await env.host.library.list(query || undefined));
      if (mine === round && !signal.aborted) draw(library);
    } catch {
      if (mine === round && !signal.aborted) draw([], say("sources.yourLibraryCouldntBeOpenedRight"));
    }
  };
  const lookUp = async (query: string): Promise<void> => {
    found = { sources: [], note: say("sources.lookingItUp") };
    void drawList();
    let next: NonNullable<typeof found>;
    try {
      const sources = cleanSources(await env.host.lookup!(query));
      next = { sources, note: sources.length ? "" : say("sources.nothingWasFound") };
    } catch {
      next = { sources: [], note: say("sources.itCouldntBeLookedUpRight") };
    }
    if (signal.aborted || search.value.trim() !== query) return;
    found = next;
    void drawList();
  };
  search.addEventListener("input", () => {
    found = null;
    void drawList();
  });
  search.addEventListener("keydown", (e) => {
    if (e.key === "ArrowDown" || e.key === "ArrowUp") mark(at + (e.key === "ArrowDown" ? 1 : -1));
    else if (e.key === "Enter" && !e.ctrlKey && !e.metaKey && (search.value.trim() || items.length === 0)) picks[at]?.run();
    else if (e.key === "Backspace" && search.value === "" && items.length && !e.repeat) {
      items.pop();
      drawChosen();
      void drawList();
    } else return;
    e.preventDefault();
    e.stopPropagation();
  });

  const main = (): void => {
    titleEl.textContent = title;
    body.replaceChildren(chosen, preview, keep.row, searchField, list);
    foot.replaceChildren(
      link(say("sources.addANewSource"), () => {
        titleEl.textContent = say("sources.newSource");
        const { style, language } = deriveCitations(doc());
        showSourceForm(body, foot, {
          style, ...(language ? { language } : {}), host: env.host, saveLabel: say("sources.useThisSource"), toLibrary: false, onBack: main,
          onSave: (s) => {
            main();
            take(s, true);
          },
        }, signal);
      }),
      el("div", "spacer"), button(say("common.cancel"), shell.close), ok,
    );
    drawChosen();
    void drawList();
    search.focus();
  };
  shell.modal.addEventListener("keydown", (e) => {
    if (e.key !== "Enter" || !body.contains(search) || e.defaultPrevented) return;
    if (!(e.target instanceof HTMLInputElement) || e.target.type === "checkbox") return;
    e.preventDefault();
    apply();
  });
  env.watch(() => {
    if (!body.contains(search)) return;
    // Someone else can have taken it away meanwhile.
    if (fieldId && !doc().fields?.[fieldId]) shell.close();
    else refresh();
  }, signal);
  if (items.length === 1 && !adding) open.add(items[0]!);
  main();
  if (fieldId && !adding) chosen.querySelector("input")?.focus();
}
