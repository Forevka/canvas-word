// The table of contents and the lists of captions, where they no longer say what the document says.

import { applyOps, contentsOutdated, contentsUpdate, isContentsEntry, locateParagraph, resolveReferences, sinceRead, textOfRuns, type Document } from "@cw/shared";
import { caret, tr, updateTocFieldCmd, updateTocTextCmd } from "./commands";
import { outdatedCaptionList, updateCaptionListCmd } from "./referenceCommands";
import { agreedDocument, type Command } from "./state";

export interface Outdated {
  contents: boolean;
  /** Which lists of captions (keys of `Document.tocs`). */
  lists: string[];
  /** The same as long as nothing changes about it. */
  state: string;
}

/** Which of them are out of date, or null. */
export function outdatedIn(model: Document): Outdated | null {
  const { doc } = resolveReferences(model); // as it is shown: a line goes along with its caption by itself
  const contents = contentsOutdated(doc);
  const lists = Object.keys(doc.tocs ?? {}).flatMap((id) => {
    const now = outdatedCaptionList(doc, id);
    return now === null ? [] : [[id, now] as const];
  });
  if (!contents && lists.length === 0) return null;
  const says = contents ? [contentsUpdate(doc), doc.blocks.filter(isContentsEntry).map((e) => textOfRuns(e.runs))] : [];
  return { contents, lists: lists.map(([id]) => id), state: JSON.stringify([says, lists]) };
}

/** Bring them up to date, in one step. */
export const updateOutdatedCmd = ({ contents, lists }: Outdated): Command => (state) => {
  let { doc } = state;
  const ops: ReturnType<typeof tr>["ops"] = [];
  const run = (command: Command): void => {
    const more = command({ ...state, doc })?.ops ?? [];
    ops.push(...more);
    doc = applyOps(doc, more);
  };
  if (contents) {
    run(updateTocTextCmd());
    // The headings have another order. Contents from a file aren't put in order, or they would lose their look.
    if (sinceRead(doc, undefined).madeHere && contentsOutdated(agreedDocument({ ...state, doc }))) run(updateTocFieldCmd());
  }
  for (const id of lists) run(updateCaptionListCmd(id));
  if (ops.length === 0) return null;
  const [at, left] = [state.selection?.focus.blockId, doc.blocks.find((b) => b.kind === "paragraph")];
  return tr(ops, at !== undefined && locateParagraph(doc, at) ? state.selection : left ? caret(left.id, 0) : null, "command");
};
