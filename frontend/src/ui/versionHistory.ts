// Version history for a document on the server: name the current version, look at an
// old one, and restore it. Restoring adds a change on top, so it can itself be undone
// by restoring what came before. Lives in the Activity panel.

import { bakeReview, emptyReview, type Document, type ReviewLayer, type Suggestion } from "@cw/shared";
import type { Backend } from "../sync/backend";
import { createDialogShell } from "./dialogShell";
import { showInputDialog } from "./inputDialog";
import { injectCssOnce } from "./styles";
import type { SurfaceManager } from "./surfaceManager";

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
  timeAgo(ts: number): string;
  /** Show a document read-only in `host`, with these suggestions. Returns a function that
   *  removes it. */
  mountPreview(host: HTMLElement, doc: Document, review: ReviewLayer): () => void;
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
  /** Open the document as it was after `version` changes, or when somebody named it. */
  preview(version: number, title: string, named?: string): Promise<void>;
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

  nameBtn.addEventListener("click", () =>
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
          body: JSON.stringify({ name: name.trim() }),
        }).then(refresh, (e: unknown) => report("Could not name this version", e));
      },
    }),
  );

  const refresh = async (): Promise<void> => {
    el.style.display = d.docId() ? "" : "none";
    if (!d.docId()) return;
    nameBtn.style.display = d.canWrite() ? "" : "none";
    let versions: Version[];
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
        when.textContent = `${`${v.firstName} ${v.lastName}`.trim()} ${d.timeAgo(v.createdAt)}`.trim();
        row.append(name, when);
        row.addEventListener("click", () => void preview(v.version, v.name, v.id));
        return row;
      }),
    );
    if (versions.length === 0) {
      const none = document.createElement("div");
      none.className = "none";
      none.textContent = "No named versions yet.";
      list.append(none);
    }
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

  const preview = async (version: number, title: string, named?: string): Promise<void> => {
    // What is previewed is what gets restored, even if the editor moves on.
    const docId = d.docId();
    const current = (): boolean => !d.signal.aborted && d.docId() === docId;
    const which = named ? `?named=${encodeURIComponent(named)}` : "";
    let doc: Document;
    let suggestions: Suggestion[] | undefined; // a 0.13 server doesn't say
    try {
      ({ doc, suggestions } = await request<{ doc: Document; suggestions?: Suggestion[] }>(`/versions/${version}/document${which}`, undefined, docId));
      await d.loadImages(doc);
    } catch (e) {
      if (current()) report("Could not open this version", e);
      return;
    }
    if (!current()) return;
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
    const review = { ...emptyReview(docId ?? ""), suggestions: suggestions ?? [] };
    unmount = d.mountPreview(shell.body, doc, review);
    if (!suggestions) {
      const note = document.createElement("div");
      note.className = "cw-ver-note";
      note.textContent = "This server doesn't tell what was only suggested. If there were suggestions, the text has both the old and the new words, also when you restore it.";
      shell.foot.append(note);
    }
    if (d.canCompare()) {
      const compare = document.createElement("button");
      compare.textContent = "Compare with now";
      compare.title = "See what has changed since then";
      compare.addEventListener("click", () => {
        shell.close();
        d.compareWithNow(bakeReview(doc, review, "accept"), title);
      });
      shell.foot.append(compare);
    }
    if (!d.canWrite()) return;
    const restore = document.createElement("button");
    restore.className = "primary";
    restore.textContent = "Restore this version";
    restore.title = "Its suggestions are open again. The current text stays in the history and can be restored too";
    restore.addEventListener("click", () => {
      restore.disabled = true;
      restoreVersion(`/versions/${version}/restore${which}`, docId).then(
        () => shell.close(),
        (e: unknown) => {
          restore.disabled = false;
          report("Could not restore this version", e);
        },
      );
    });
    shell.foot.append(restore);
  };

  return { el, refresh, preview, closePreview };
}
