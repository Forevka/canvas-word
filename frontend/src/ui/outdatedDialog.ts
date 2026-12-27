// Asks before a PDF or a print whether the contents are to be brought up to date first, and what
// of them to update.

import { button, make, openDialog } from "../mailMerge/dom";
import type { SurfaceManager } from "./surfaceManager";

export interface OutdatedDialogOptions {
  surfaces: SurfaceManager;
  /** What is out of date: "The table of contents is out of date". */
  says: string;
  onUpdate: () => void;
  onLeave: () => void;
}

/** Closing it does neither: nothing is printed or exported then. */
export function openOutdatedDialog(o: OutdatedDialogOptions): void {
  const shell = openDialog(o.surfaces, "Update before the PDF is made?");
  const choose = (then: () => void) => (): void => {
    shell.close();
    then();
  };
  shell.body.append(make("p", "", `${o.says}: the document has changed since.`));
  const update = button("Update", choose(o.onUpdate), "primary");
  shell.foot.append(button("Leave as it is", choose(o.onLeave)), update);
  update.focus();
}

export interface UpdateContentsDialogOptions {
  surfaces: SurfaceManager;
  /** They came with a file, and all of it means that they are listed anew. */
  anew: boolean;
  onEverything: () => void;
  onNumbers: () => void;
}

export function openUpdateContentsDialog(o: UpdateContentsDialogOptions): void {
  const shell = openDialog(o.surfaces, "Update contents");
  const choice = (text: string, then: () => void, first: boolean): HTMLButtonElement => button(text, () => {
    shell.close();
    then();
  }, first ? "primary" : "");
  shell.body.append(make("p", "", o.anew
    ? "These contents came with the file and weren't the same as the headings there. \u201cEverything\u201d makes the list anew: its look may change, and lines that somebody changed by hand are lost."
    : "\u201cEverything\u201d brings in headings and captions that are new or have changed. \u201cPage numbers only\u201d leaves the words as they are."));
  const all = choice("Everything", o.onEverything, !o.anew);
  const numbers = choice("Page numbers only", o.onNumbers, o.anew);
  shell.foot.append(...(o.anew ? [all, numbers] : [numbers, all]));
  (o.anew ? numbers : all).focus();
}
