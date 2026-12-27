// Asks before a PDF or a print whether the contents are to be brought up to date first.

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
