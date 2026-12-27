// The table of contents and the lists of captions, where they no longer say what the document says.

import { applyOps, contentsDiffer, contentsOutdated, contentsUpdate, isContentsEntry, locateParagraph, resolveReferences, sinceRead, textOfRuns, type Document } from "@cw/shared";
import { caret, tr, updateTocFieldCmd, updateTocTextCmd } from "./commands";
import { outdatedCaptionList, updateCaptionListCmd, updateCaptionListsCmd } from "./referenceCommands";
import { agreedDocument, type Command, type EditorState } from "./state";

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

/** Several commands in one step, each on what those before have left. */
const inOneStep = (commands: (run: (command: Command) => void, now: () => EditorState) => void): Command => (state) => {
  let { doc } = state;
  const ops: ReturnType<typeof tr>["ops"] = [];
  const run = (command: Command): void => {
    const more = command({ ...state, doc })?.ops ?? [];
    ops.push(...more);
    doc = applyOps(doc, more);
  };
  commands(run, () => ({ ...state, doc }));
  if (ops.length === 0) return null;
  const [at, left] = [state.selection?.focus.blockId, doc.blocks.find((b) => b.kind === "paragraph")];
  return tr(ops, at !== undefined && locateParagraph(doc, at) ? state.selection : left ? caret(left.id, 0) : null, "command");
};

/** Bring them up to date. */
export const updateOutdatedCmd = ({ contents, lists }: Outdated): Command => inOneStep((run, now) => {
  if (contents) {
    run(updateTocTextCmd());
    // The headings have another order. Contents from a file aren't put in order, or they would lose their look.
    if (sinceRead(now().doc, undefined).madeHere && contentsOutdated(agreedDocument(now()))) run(updateTocFieldCmd());
  }
  for (const id of lists) run(updateCaptionListCmd(id));
});

const updateChangedCmd: Command = (state) =>
  updateOutdatedCmd({ contents: true, lists: outdatedIn(agreedDocument(state))?.lists ?? [], state: "" })(state);

const listAnewCmd: Command = inOneStep((run, now) => {
  if (contentsDiffer(agreedDocument(now()))) run(updateTocFieldCmd());
  run(updateCaptionListsCmd());
});

/** Bring in what has changed in headings and captions. Where nothing has, lists that came with a
 *  file and said something else there are listed anew. */
export const updateContentsCmd = (): Command => (state) => updateChangedCmd(state) ?? listAnewCmd(state);

/** Is that second thing what `updateContentsCmd` would do? The look that the file gave them may change. */
export const listsFileAnew = (state: EditorState): boolean => updateChangedCmd(state) === null && listAnewCmd(state) !== null;
