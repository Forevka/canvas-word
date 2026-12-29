// Version history for a document on the server: name the current version, look at an
// old one, and restore it. Restoring adds a change on top, so it can itself be undone
// by restoring what came before. Lives in the Activity panel.

import { bakeReview, emptyReview, type Document, type ReviewLayer, type Suggestion } from "@cw/shared";
import type { Backend } from "../sync/backend";
import { createDialogShell } from "./dialogShell";
import { restoreText } from "./historyText";
import { showInputDialog } from "./inputDialog";
import { injectCssOnce } from "./styles";
import type { SurfaceManager } from "./surfaceManager";
import { timesIn } from "./when";

const PANEL_CSS = `
.cw-versions{flex:0 0 auto;max-height:40%;overflow-y:auto;border-bottom:1px solid #f0eeee;padding:8px 12px;}
.cw-versions-head{display:flex;align-items:center;justify-content:space-between;font-weight:600;color:#323130;margin-bottom:4px;}
.cw-versions button{border:1px solid #d0d4d9;border-radius:6px;background:#fff;cursor:pointer;font:inherit;font-size:12px;padding:3px 8px;color:#1a3e72;}
.cw-versions .cw-versions-row{display:flex;justify-content:space-between;gap:8px;width:100%;border:none;border-radius:4px;padding:6px 4px;text-align:left;color:#323130;}
.cw-versions .cw-versions-row:hover,.cw-versions .cw-versions-row:focus-visible{background:#eef3fb;}
.cw-versions-row .when,.cw-versions .none{color:#6b7280;}`;

const DIALOG_CSS = `
.cw-ver-backdrop{position:fixed;inset:0;display:flex;align-items:flex-start;justify-content:center;padding-top:6vh;pointer-events:none;}
.cw-ver-modal{pointer-events:auto;width:min(900px,94vw);height:min(80vh,900px);display:flex;flex-direction:column;background:#fff;border-radius:10px;box-shadow:0 18px 60px rgba(0,0,0,.3);font:13px/1.4 system-ui,"Segoe UI",Arial,sans-serif;color:#201f1e;}
.cw-ver-head{display:flex;align-items:center;gap:8px;padding:12px 16px;border-bottom:1px solid #ececec;cursor:move;}
.cw-ver-head h2{flex:1;margin:0;font-size:15px;}
.cw-ver-x{border:none;background:transparent;font-size:20px;cursor:pointer;color:#605e5c;}
.cw-ver-body{flex:1;min-height:0;position:relative;overflow:auto;background:#e8eaed;}
.cw-ver-foot{display:flex;align-items:center;justify-content:flex-end;gap:8px;padding:10px 16px;border-top:1px solid #ececec;}
.cw-ver-note{flex:1;color:#8a4b00;}
.cw-ver-marks{flex:1;display:flex;flex-wrap:wrap;align-items:center;gap:4px 12px;}
.cw-ver-marks label{display:flex;align-items:center;gap:6px;}
.cw-ver-marks span{color:#605e5c;}
.cw-ver-foot{flex-wrap:wrap;}
.cw-ver-ask{padding:12px 16px 0;border-top:1px solid #ececec;}
.cw-ver-ask h3{margin:0 0 4px;font-size:14px;}
.cw-ver-ask p{margin:0 0 4px;}
.cw-ver-ask .cw-ver-foot{padding:10px 0;border:none;}
.cw-ver-foot button:focus-visible{outline:2px solid #2b579a;outline-offset:1px;}
:root[data-theme="dark"] .cw-ver-marks span{color:#aab3c0;}
.cw-ver-foot button{height:30px;padding:0 14px;border:1px solid #d0d4d9;border-radius:6px;background:#fff;cursor:pointer;font:inherit;}
.cw-ver-foot button.primary{border-color:#1a73e8;background:#1a73e8;color:#fff;}
.cw-ver-foot button:disabled{opacity:.5;cursor:default;}`;

interface Version {
  id: string;
  version: number;
  name: string;
  firstName: string;
  lastName: string;
  createdAt: number;
}

export interface VersionHistoryDeps {
  surfaces: SurfaceManager;
  backend: Backend;
  /** The open document's id, or null when it isn't on the server. */
  docId(): string | null;
  /** Whether the user may name and restore versions. */
  canWrite(): boolean;
  /** Whether the server can name a version other than the newest. An older one would name that one instead. */
  canNameOlder(): boolean;
  /** Show a document read-only in `host`, with these suggestions. Returns a function that
   *  removes it. */
  mountPreview(host: HTMLElement, doc: Document, review: ReviewLayer): () => void;
  /** What was changed between two documents: how many places, and a function that shows them in the text. */
  changes(before: Document, after: Document, signal: AbortSignal): Promise<{ count: number; mount(host: HTMLElement): () => void }>;
  /** What the open document has now, for the question before a restore. */
  hasNow(): { suggestions: boolean; comments: boolean };
  /** Who else has the document open. */
  others(): string[];
  /** The list of named versions is another one. */
  onNames(): void;
  /** The server has made this newest version, for this user, from an old one. */
  restored(version: number, takeBack: (changed: boolean) => void): void;
  /** Show what is different between an old version and the document as it is. */
  compareWithNow(old: Document, title: string): void;
  /** Whether to offer that. */
  canCompare(): boolean;
  /** Get the images of an old version, which the current one may no longer have. */
  loadImages(doc: Document): Promise<void>;
  onError(message: string): void;
  /** Aborted when the editor is destroyed. */
  signal: AbortSignal;
}

export interface VersionHistory {
  el: HTMLElement;
  refresh(): Promise<void>;
  /** Open the document as it was after `version` changes, or when somebody named it (`named`, an id).
   *  `the` is what it is called in a sentence. With `since`, what was changed since that version is marked. */
  preview(version: number, title: string, o: { the: string; named?: string; since?: number }): Promise<void>;
  /** The name somebody gave this version. */
  nameOf(version: number): string | undefined;
  /** Close an open preview: its document is no longer the one in the editor. */
  closePreview(): void;
}

export function createVersionHistory(d: VersionHistoryDeps): VersionHistory {
  injectCssOnce("cw-versions-css", PANEL_CSS);
  const el = document.createElement("div");
  el.className = "cw-versions";
  const head = document.createElement("div");
  head.className = "cw-versions-head";
  head.append("Versions");
  const nameBtn = document.createElement("button");
  nameBtn.textContent = "Name this version";
  head.append(nameBtn);
  const list = document.createElement("div");
  el.append(head, list);

  const request = async <T>(path: string, init?: RequestInit, docId = d.docId()): Promise<T> => {
    if (!docId) throw new Error("the document is not on the server");
    return (await (await d.backend.request(docId, `/docs/${encodeURIComponent(docId)}${path}`, init, { loads: "document" })).json()) as T;
  };
  const report = (what: string, e: unknown): void => d.onError(`${what}: ${e instanceof Error ? e.message : String(e)}`);

  /** Without `version`, the newest. */
  const nameVersion = (version?: number): void =>
    showInputDialog({
      surfaces: d.surfaces,
      title: "Name this version",
      label: "Name",
      placeholder: "e.g. Sent to the client",
      okLabel: "Save",
      validate: (v) => (v.trim() === "" ? "Enter a name." : null),
      onSubmit: (name) => {
        void request("/versions", {
          method: "POST",
          headers: { "content-type": "application/json" },
          body: JSON.stringify({ name: name.trim(), ...(version === undefined ? {} : { version }) }),
        }).then(refresh, (e: unknown) => report("Could not name this version", e));
      },
    });
  nameBtn.addEventListener("click", () => nameVersion());

  const times = timesIn();
  let versions: Version[] = [];
  const refresh = async (): Promise<void> => {
    el.style.display = d.docId() ? "" : "none";
    versions = [];
    if (!d.docId()) return;
    nameBtn.style.display = d.canWrite() ? "" : "none";
    try {
      ({ versions } = await request<{ versions: Version[] }>("/versions"));
    } catch {
      el.style.display = "none"; // a server that predates versions, or no connection
      return;
    }
    list.replaceChildren(
      ...versions.map((v) => {
        const row = document.createElement("button");
        row.className = "cw-versions-row";
        const name = document.createElement("span");
        name.textContent = v.name;
        const when = document.createElement("span");
        when.className = "when";
        when.textContent = `${`${v.firstName} ${v.lastName}`.trim()} ${times.short(Math.min(v.createdAt, Date.now()), Date.now())}`.trim();
        row.append(name, when);
        row.addEventListener("click", () => void preview(v.version, v.name, { the: `\u201c${v.name}\u201d`, named: v.id }));
        return row;
      }),
    );
    if (versions.length === 0) {
      const none = document.createElement("div");
      none.className = "none";
      none.textContent = "No named versions yet.";
      list.append(none);
    }
    d.onNames();
  };

  let open: { close(): void } | null = null;
  const closePreview = (): void => open?.close();
  d.signal.addEventListener("abort", closePreview, { once: true });

  const restoreVersion = async (path: string, docId: string | null): Promise<void> => {
    const { version, before } = await request<{ version: number; before?: string }>(path, { method: "POST" }, docId);
    void refresh(); // what there was before is one of them now
    d.restored(version, (changed) => {
      if (changed) return d.onError("Others have edited the document since you restored that version. To go back, open an earlier one in the history.");
      const which = before ? `?named=${encodeURIComponent(before)}` : "";
      request(`/versions/${version - 1}/restore${which}`, { method: "POST" }, docId).then(refresh, (e: unknown) => report("Could not undo this", e));
    });
  };

  /** A tick box in `foot` that shows in `host` what was changed since the version `since`, or `plain`. */
  const offerChanges = (host: HTMLElement, foot: HTMLElement, plain: () => () => void, show: (mount: () => () => void) => void, find: () => ReturnType<VersionHistoryDeps["changes"]>, signal: AbortSignal, accepted: boolean): void => {
    const marks = document.createElement("div");
    marks.className = "cw-ver-marks";
    const [label, box, says] = [document.createElement("label"), document.createElement("input"), document.createElement("span")];
    box.type = "checkbox";
    box.checked = true;
    box.disabled = true;
    label.append(box, "Show changes");
    says.setAttribute("role", "status");
    says.textContent = "Looking for what was changed\u2026";
    marks.append(label, says);
    foot.append(marks);
    find().then(
      ({ count, mount }) => {
        if (signal.aborted) return;
        says.textContent = count === 0 ? "Nothing that can be seen was changed" : `${count === 1 ? "1 change" : `${count} changes`}${accepted ? ". Suggestions are shown as if they were accepted" : ""}`;
        if (count === 0) return void (box.checked = false);
        box.disabled = false;
        const changed = (): void => {
          const top = host.scrollTop;
          show(box.checked ? () => mount(host) : plain);
          if (top > 0) host.scrollTop = top; // where they were reading, rather than at the first change
        };
        box.addEventListener("change", changed);
        changed();
      },
      (e: unknown) => {
        if (signal.aborted) return;
        console.warn("[wordcanvas] comparing versions failed", e);
        box.checked = false;
        says.textContent = "What was changed couldn't be shown";
      },
    );
  };

  const preview = async (version: number, title: string, { the, named, since }: { the: string; named?: string; since?: number }): Promise<void> => {
    // What is previewed is what gets restored, even if the editor moves on.
    const docId = d.docId();
    const current = (): boolean => !d.signal.aborted && d.docId() === docId;
    const which = named ? `?named=${encodeURIComponent(named)}` : "";
    /** `suggestions`: a 0.13 server doesn't say. */
    const at = async (v: number, query = ""): Promise<{ doc: Document; suggestions?: Suggestion[] }> => {
      const then = await request<{ doc: Document; suggestions?: Suggestion[] }>(`/versions/${v}/document${query}`, undefined, docId);
      await d.loadImages(then.doc);
      return then;
    };
    let then: Awaited<ReturnType<typeof at>>;
    try {
      then = await at(version, which);
    } catch (e) {
      if (current()) report("Could not open this version", e);
      return;
    }
    if (!current()) return;
    const { doc, suggestions } = then;
    let unmount = (): void => {};
    const shell = createDialogShell({
      surfaces: d.surfaces,
      prefix: "cw-ver",
      cssId: "cw-ver-css",
      css: DIALOG_CSS,
      title,
      onClose: () => {
        open = null;
        unmount();
      },
    });
    open = shell;
    const withReview = (of: Suggestion[] | undefined): ReviewLayer => ({ ...emptyReview(docId ?? ""), suggestions: of ?? [] });
    const review = withReview(suggestions);
    const plain = (): (() => void) => d.mountPreview(shell.body, doc, review);
    unmount = plain();
    if (!suggestions) {
      const note = document.createElement("div");
      note.className = "cw-ver-note";
      note.textContent = "This server doesn't tell what was only suggested. If there were suggestions, the text has both the old and the new words, also when you restore it.";
      shell.foot.append(note);
    } else if (since !== undefined && d.canCompare()) {
      const find = async (): ReturnType<VersionHistoryDeps["changes"]> => {
        const before = await at(since);
        return d.changes(bakeReview(before.doc, withReview(before.suggestions), "accept"), bakeReview(doc, review, "accept"), shell.signal);
      };
      const show = (mount: () => () => void): void => {
        unmount();
        unmount = mount();
      };
      offerChanges(shell.body, shell.foot, plain, show, find, shell.signal, suggestions.length > 0);
    }
    const action = (text: string, hint: string, onClick: () => void, cls = ""): HTMLButtonElement => {
      const b = document.createElement("button");
      b.type = "button";
      b.className = cls;
      b.textContent = text;
      b.title = hint;
      b.addEventListener("click", onClick);
      return b;
    };
    if (d.canCompare()) {
      shell.foot.append(action("Compare with now", "See what has changed since then", () => {
        shell.close();
        d.compareWithNow(bakeReview(doc, review, "accept"), title);
      }));
    }
    if (!d.canWrite()) return;
    if (!named && d.canNameOlder()) {
      shell.foot.append(action("Name this version", "It is easier to find then", () => {
        shell.close();
        nameVersion(version);
      }));
    }
    const restore = action("Restore this version", "Go back to it. You are asked first", () => {
      const ask = document.createElement("div");
      ask.className = "cw-ver-ask";
      ask.setAttribute("role", "alertdialog");
      const [head, text, foot] = [document.createElement("h3"), document.createElement("div"), document.createElement("div")];
      [head.id, text.id] = [`${shell.titleEl.id}-ask`, `${shell.titleEl.id}-says`];
      ask.setAttribute("aria-labelledby", head.id);
      ask.setAttribute("aria-describedby", text.id);
      head.textContent = `Go back to ${the}?`;
      const now = d.hasNow();
      const lines = restoreText({ suggestions: !!suggestions && (now.suggestions || suggestions.length > 0), comments: now.comments, others: d.others() });
      for (const says of lines) {
        const p = document.createElement("p");
        p.textContent = says;
        text.append(p);
      }
      foot.className = "cw-ver-foot";
      const cancel = action("Cancel", "", () => {
        ask.replaceWith(shell.foot);
        restore.focus();
      });
      const yes = action("Restore", "", () => {
        yes.disabled = true;
        restoreVersion(`/versions/${version}/restore${which}`, docId).then(
          () => shell.close(),
          (e: unknown) => {
            yes.disabled = false;
            report("Could not restore this version", e);
          },
        );
      }, "primary");
      foot.append(cancel, yes);
      ask.append(head, text, foot);
      shell.foot.replaceWith(ask);
      yes.focus();
    }, "primary");
    shell.foot.append(restore);
  };

  const nameOf = (version: number): string | undefined => versions.find((v) => v.version === version && !/^Before (restoring|replacing it with a Word file)/.test(v.name))?.name;

  return { el, refresh, preview, nameOf, closePreview };
}
