import { editorsGone, showNotice } from "../app/notice";

const ahead: (() => Promise<unknown>)[] = [];

/** For a dialog that is loaded when it is first asked for. While it loads, asking again does
 *  nothing, so that two quick clicks don't open two. With `early`, `loadDialogsAhead` fetches
 *  it before it is asked for, so that no keystroke falls between the asking and the dialog. */
export function lazyDialog<M>(load: () => Promise<M>, early = false): (use: (module: M) => void) => void {
  let loading = false;
  if (early) ahead.push(load);
  return (use) => {
    if (loading) return;
    loading = true;
    const gone = editorsGone();
    load()
      .then(use, (e: unknown) => {
        console.warn("[wordcanvas] failed to load a dialog:", e);
        // A browser may remember a failed import until the page is loaded again.
        if (gone === editorsGone()) showNotice("This window could not be loaded. Check the connection and try again, or reload the page.");
      })
      .catch((e: unknown) => console.warn("[wordcanvas] failed to open a dialog:", e))
      .finally(() => { loading = false; });
  };
}

/** Fetch the `early` dialogs once the browser has nothing else to do. A failure is left to
 *  the click that needs the dialog to report. */
export function loadDialogsAhead(): void {
  const all = (): void => ahead.forEach((load) => void load().catch(() => {}));
  if (typeof requestIdleCallback === "function") requestIdleCallback(all, { timeout: 5000 });
  else setTimeout(all, 2000);
}
