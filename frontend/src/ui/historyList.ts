// The list in the version history: by day, and within it a row for what people did in one go. A row
// opens the document as it was at its end, and its arrow the single edits. Loaded with the panel.

import { sittingsOf, type EditAmounts, type HistoryEdit, type Sitting } from "@cw/shared";
import { amountOf, editText, hasName, headOf, namesOf, personName, saneTime, shownTimes, spanOf, withFirst, type Page, type Shown } from "./historyText";
import { injectCssOnce } from "./styles";
import { sameDay, timesIn } from "./when";
import { say } from "../texts/en/history";
import { ENGLISH, textLocale } from "../texts/texts";

const CSS = `
.cw-hist{flex:1 1 auto;overflow-y:auto;overflow-x:hidden;padding:0 0 8px;}
.cw-hist h3{position:sticky;top:0;z-index:1;margin:0;padding:10px 12px 4px;background:#fff;font-size:12px;font-weight:600;color:#605e5c;}
.cw-hist button{border:none;background:transparent;font:inherit;color:inherit;text-align:left;cursor:pointer;}
.cw-hist button:hover{background:#eef3fb;}
.cw-hist button:focus-visible{outline:2px solid #2b579a;outline-offset:-2px;}
.cw-hist [hidden]{display:none;}
.cw-hist-row{display:flex;flex-wrap:wrap;align-items:stretch;}
.cw-hist-row>.open{flex:1 1 0;min-width:0;padding:6px 4px 6px 12px;overflow-wrap:anywhere;}
.cw-hist-row>.more{flex:0 0 32px;text-align:center;color:#605e5c;}
.cw-hist-row>.more>span{display:inline-block;}
.cw-hist-row>.more[aria-expanded=true]>span{transform:rotate(90deg);}
.cw-hist-row span{display:block;}
.cw-hist-row .who{color:#323130;}
.cw-hist-row .what{color:#605e5c;font-size:12px;}
.cw-hist-row .name{color:#1a3e72;font-size:12px;font-weight:600;}
.cw-hist-row>.edits{box-sizing:border-box;flex:0 0 calc(100% - 20px);margin:0 0 4px 20px;border-left:2px solid #e1dfdd;}
.cw-hist-row>.edits button{display:block;width:100%;padding:3px 8px;font-size:12px;color:#605e5c;}
.cw-hist .cw-hist-line{padding:10px 12px;color:#605e5c;}
.cw-hist .cw-hist-earlier{display:block;width:100%;padding:10px 12px;color:#1a3e72;font-weight:600;}
:root[data-theme="dark"] .cw-hist h3{background:#1e1f22;}
:root[data-theme="dark"] .cw-hist button:hover{background:#33363b;}
:root[data-theme="dark"] .cw-hist-row .who{color:#e6e6e6;}
:root[data-theme="dark"] .cw-hist :is(h3,.what,.more,.edits button,.cw-hist-line){color:#aab3c0;}
:root[data-theme="dark"] .cw-hist :is(.name,.cw-hist-earlier){color:#8ab4f8;}
:root[data-theme="dark"] .cw-hist-row>.edits{border-color:#4a4a4a;}`;

const ROWS = 30;
const EDITS = 200;

type Edit = HistoryEdit & { amounts?: EditAmounts };

/** What the server answers. An older one knows only `entries`, and sends all of them. */
export interface Activity {
  createdBy?: string | null;
  creatorFirstName?: string;
  creatorLastName?: string;
  createdAt?: number;
  sittings?: Sitting[];
  entries?: Edit[];
  next?: number | null;
  now?: number;
}

export interface HistoryListDeps {
  /** Ask the server for the document's activity. */
  load(query: string): Promise<Activity>;
  /** The open document's id, or null when it isn't on the server. */
  docId(): string | null;
  /** The newest version the editor knows of. */
  version(): number;
  /** How many characters there are to a word in the document. */
  perWord(): number;
  /** The name somebody gave this version. */
  named(version: number): string | undefined;
  /** Show the document as it was at `version`, called `title` and, in a sentence, `the`. With
   *  `since`, what was changed since that version is marked. */
  open(version: number, title: string, o: { ask: string; since?: number }): void;
  onError(message: string): void;
}

export interface HistoryList {
  el: HTMLElement;
  /** Ask for what is new, if there is anything. */
  refresh(): Promise<void>;
  /** The names of versions may be others now. */
  redraw(): void;
}

interface Row {
  el: HTMLElement;
  open: HTMLButtonElement;
  who: HTMLElement;
  what: HTMLElement;
  name: HTMLElement;
  more: HTMLButtonElement;
  edits: HTMLElement;
  sitting: Sitting;
  shown: Shown;
  /** The newest of the single edits that are listed, and what is before the oldest. */
  listed?: number;
  next: number | null;
  loading: boolean;
}

let lists = 0;

export function createHistoryList(d: HistoryListDeps): HistoryList {
  injectCssOnce("cw-hist-css", CSS);
  const make = <K extends keyof HTMLElementTagNameMap>(tag: K, cls = "", text = ""): HTMLElementTagNameMap[K] => {
    const e = document.createElement(tag);
    if (cls) e.className = cls;
    if (text) e.textContent = text;
    return e;
  };
  const button = (cls: string, text: string, onClick: () => void): HTMLButtonElement => {
    const b = make("button", cls, text);
    b.type = "button";
    b.addEventListener("click", onClick);
    return b;
  };
  const el = make("div", "cw-hist");
  el.lang = textLocale() === ENGLISH ? "en" : textLocale();
  const [id, times] = [++lists, timesIn()];
  const line = make("div", "cw-hist-line");
  const earlier = button("cw-hist-earlier", say("history.showEarlier"), () => void loadEarlier());

  let docId: string | null = null;
  let about: Activity | undefined;
  let version = -1;
  let day = "";
  let busy = false;
  let loadingEarlier = false;
  let shown: Page = { sittings: [], next: null };
  /** All edits, from an older server. */
  let all: Edit[] | undefined;
  /** How far the server's clock is ahead of this one. */
  let ahead = 0;
  const rows = new Map<number, Row>();
  const headings = new Map<string, HTMLElement>();
  const now = (): number => Date.now() + ahead;

  /** Puts these there, in this order. What was there already isn't touched, so it keeps the focus. */
  const put = (children: HTMLElement[]): void => {
    const wanted = new Set<Element>(children);
    for (const child of [...el.children]) if (!wanted.has(child)) child.remove();
    children.forEach((child, i) => {
      if (el.children[i] !== child) el.insertBefore(child, el.children[i] ?? null);
    });
  };
  const only = (text: string): void => {
    line.textContent = text;
    put([line]);
  };

  const pageBefore = async (before?: number): Promise<{ page: Page; answer?: Activity }> => {
    if (before !== undefined && all) return { page: sittingsOf(all.filter((e) => e.seq < before), ROWS, true) };
    const answer = await d.load(`?sittings=${ROWS}${before === undefined ? "" : `&before=${before}`}`);
    if (answer.sittings) return { page: { sittings: answer.sittings, next: answer.next ?? null }, answer };
    return { page: sittingsOf(answer.entries ?? [], ROWS, true), answer };
  };

  const refresh = async (): Promise<void> => {
    const open = d.docId();
    if (open !== docId) {
      [docId, about, all, shown] = [open, undefined, undefined, { sittings: [], next: null }];
      rows.clear();
      el.replaceChildren();
    }
    if (!open) return only(say("history.shareToTrack"));
    const [newest, today] = [d.version(), new Date().toDateString()];
    if (busy || (about && version === newest && day === today)) return;
    busy = true;
    try {
      const { page, answer } = await pageBefore();
      if (d.docId() !== open) return;
      about = answer!;
      all = about.sittings ? undefined : (about.entries ?? []);
      ahead = about.now === undefined ? 0 : about.now - Date.now();
      [version, day] = [newest, today];
      shown = withFirst(shown, page);
      redraw();
    } catch {
      if (!about && d.docId() === open) only(say("history.notLoaded"));
    } finally {
      busy = false;
    }
  };

  const loadEarlier = async (): Promise<void> => {
    const [open, before] = [docId, shown.next];
    if (before === null || loadingEarlier) return;
    loadingEarlier = true;
    try {
      const { page } = await pageBefore(before);
      if (docId !== open || shown.next !== before) return; // began again meanwhile
      shown = { sittings: [...shown.sittings, ...page.sittings], next: page.next };
      const hadFocus = document.activeElement === earlier;
      redraw();
      if (hadFocus && page.sittings[0]) rows.get(page.sittings[0].from)?.open.focus();
    } catch {
      d.onError(say("history.earlierNotLoaded"));
    } finally {
      loadingEarlier = false;
    }
  };

  const redraw = (): void => {
    if (!about) return;
    const [at, perWord] = [shownTimes(shown.sittings, now()), d.perWord()];
    const children: HTMLElement[] = [];
    const kept = new Set<number>();
    let heading = "";
    shown.sittings.forEach((s, i) => {
      const today = times.day(at[i]!.end, now());
      if (today !== heading) {
        heading = today;
        if (!headings.has(today)) headings.set(today, make("h3", "", today));
        children.push(headings.get(today)!);
      }
      let row = rows.get(s.from);
      if (!row) rows.set(s.from, (row = newRow(s, at[i]!)));
      update(row, s, at[i]!, perWord);
      kept.add(s.from);
      children.push(row.el);
    });
    for (const from of [...rows.keys()]) if (!kept.has(from)) rows.delete(from);
    if (shown.next !== null) children.push(earlier);
    else {
      const when = about.createdAt === undefined ? "" : `${times.date(about.createdAt)}, ${times.time(about.createdAt)}`;
      const name = about.createdBy ? personName({ firstName: about.creatorFirstName ?? "", lastName: about.creatorLastName ?? "" }) : "";
      const created = name ? (when ? say("history.createdByAt", { name, when }) : say("history.createdBy", { name })) : when ? say("history.createdAt", { when }) : say("history.created");
      line.textContent = shown.sittings.length === 0 ? `${say("history.noEditsYet")} ${created}` : created;
      children.push(line);
    }
    put(children);
  };

  const newRow = (sitting: Sitting, at: Shown): Row => {
    const [who, what, name] = [make("span", "who"), make("span", "what"), make("span", "name")];
    const open = button("open", "", () => {
      const { sitting: s, shown: t } = row;
      const when = `${times.date(t.end)}, ${times.time(t.end)}`;
      d.open(s.to + 1, `${headOf(s)} · ${spanOf(t, times, true)}`, { ask: say("history.goBackToTime", { when }), since: s.from });
    });
    open.title = say("history.seeThen");
    open.append(who, what, name);
    const more = button("more", "", () => {
      const opened = edits.hidden;
      edits.hidden = !opened;
      more.setAttribute("aria-expanded", String(opened));
      if (opened) void list(row);
    });
    more.append(make("span", "", "\u25b8"));
    const edits = make("div", "edits");
    edits.hidden = true;
    edits.id = `cw-hist-${id}-${sitting.from}`;
    more.setAttribute("aria-expanded", "false");
    more.setAttribute("aria-controls", edits.id);
    const box = make("div", "cw-hist-row");
    box.append(open, more, edits);
    const row: Row = { el: box, open, who, what, name, more, edits, sitting, shown: at, next: null, loading: false };
    return row;
  };

  const update = (row: Row, s: Sitting, at: Shown, perWord: number): void => {
    [row.sitting, row.shown] = [s, at];
    const span = spanOf(at, times);
    const said = namesOf(s.people.filter((p) => !s.whole || hasName(p))); // a server sent the file
    const texts: [HTMLElement, string][] = [
      [row.who, headOf(s)],
      [row.what, s.whole ? [said, span].filter(Boolean).join(" · ") : `${span} · ${amountOf(s, perWord)}`],
      [row.name, d.named(s.to + 1) ?? ""],
    ];
    for (const [e, text] of texts) if (e.textContent !== text) e.textContent = text;
    row.name.hidden = !row.name.textContent;
    row.more.hidden = s.edits === 1; // which is what the row opens
    row.more.setAttribute("aria-label", say("history.singleEdits", { who: headOf(s), span }));
    row.more.title = say("history.showSingle");
    if (!row.edits.hidden && row.listed !== undefined && row.listed < s.to) void list(row);
  };

  const editsOf = async (from: number, before: number): Promise<{ entries: Edit[]; next: number | null }> => {
    if (all) {
      const there = all.filter((e) => e.seq >= from && e.seq < before);
      const entries = there.slice(0, EDITS);
      return { entries, next: there.length > EDITS ? entries.at(-1)!.seq : null };
    }
    const { entries = [], next = null } = await d.load(`?entries=${EDITS}&from=${from}&before=${before}`);
    return { entries, next };
  };

  /** List the single edits of a row: the newest, those that came since, or with `on` the ones before. */
  const list = async (row: Row, on = false): Promise<void> => {
    if (row.loading) return;
    row.loading = true;
    const { from, to } = row.sitting;
    try {
      const { entries, next } = await editsOf(on || row.listed === undefined ? from : row.listed + 1, on ? row.next! : to + 1);
      const items = entries.map((e) => {
        const at = saneTime(e.ts, now());
        const when = `${times.date(sameDay(at, row.shown.start) ? row.shown.start : row.shown.end)}, ${times.time(at, true)}`;
        const b = button("", `${times.time(at, true)} · ${personName(e)} · ${editText(e.amounts)}`, () =>
          d.open(e.seq + 1, say("history.afterEdit", { name: personName(e), when }), { ask: say("history.goBackToTime", { when }) }));
        b.title = say("history.seeAfterEdit");
        return b;
      });
      const more = row.edits.querySelector(".cw-hist-earlier");
      if (on) more?.remove();
      // More new ones than fit in a page: begin again from the top.
      if (!on && next !== null) row.edits.replaceChildren();
      if (on || next !== null || row.listed === undefined) {
        row.next = next;
        row.edits.append(...items);
        if (next !== null) row.edits.append(button("cw-hist-earlier", say("history.showEarlierEdits"), () => void list(row, true)));
      } else row.edits.prepend(...items);
      if (on) items[0]?.focus();
      else row.listed = to;
    } catch {
      d.onError(say("history.editsNotLoaded"));
      if (row.listed === undefined) {
        row.edits.hidden = true;
        row.more.setAttribute("aria-expanded", "false");
      }
    } finally {
      row.loading = false;
    }
  };

  return { el, refresh, redraw };
}
