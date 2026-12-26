/** For dialogs that open rarely, which load when they do instead of with the editor. */
export const whenLoaded = <T>(dialog: Promise<T>, open: (module: T) => void): void => {
  dialog.then(open).catch((e: unknown) => console.warn("[wordcanvas] failed to load the dialog:", e));
};
