// Asks before a PDF or a print whether the contents are to be brought up to date first, and what
// of them to update.

import { button, make, openDialog } from "../mailMerge/dom";
import type { SurfaceManager } from "./surfaceManager";
import { say } from "../texts/en/outdated";

export interface OutdatedDialogOptions {
  surfaces: SurfaceManager;
  /** What is out of date: "The table of contents is out of date: the document has changed since.". */
  says: string;
  onUpdate: () => void;
  onLeave: () => void;
}

/** Closing it does neither: nothing is printed or exported then. */
export function openOutdatedDialog(o: OutdatedDialogOptions): void {
  const shell = openDialog(o.surfaces, say("outdated.updateBeforeThePdfIsMade"));
  const choose = (then: () => void) => (): void => {
    shell.close();
    then();
  };
  shell.body.append(make("p", "", o.says));
  const update = button(say("common.update"), choose(o.onUpdate), "primary");
  shell.foot.append(button(say("outdated.leaveAsItIs"), choose(o.onLeave)), update);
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
  const shell = openDialog(o.surfaces, say("outdated.updateContents"));
  const choice = (text: string, then: () => void, first: boolean): HTMLButtonElement => button(text, () => {
    shell.close();
    then();
  }, first ? "primary" : "");
  shell.body.append(make("p", "", o.anew
    ? say("outdated.fromFile")
    : say("outdated.whatToUpdate")));
  const all = choice(say("outdated.everything"), o.onEverything, !o.anew);
  const numbers = choice(say("outdated.pageNumbersOnly"), o.onNumbers, o.anew);
  shell.foot.append(...(o.anew ? [all, numbers] : [numbers, all]));
  (o.anew ? numbers : all).focus();
}
