/** For a dialog that is loaded when it is first asked for. While it loads, asking again does
 *  nothing, so that two quick clicks don't open two. */
export function lazyDialog<M>(load: () => Promise<M>): (use: (module: M) => void) => void {
  let loading = false;
  return (use) => {
    if (loading) return;
    loading = true;
    load()
      .then(use)
      .catch((e: unknown) => console.warn("[wordcanvas] failed to load a dialog:", e))
      .finally(() => { loading = false; });
  };
}
