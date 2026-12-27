// What is told to editors that speak version 1 of the protocol, those up to 0.13.

import type { Document } from "./model/document";
import type { Op } from "./model/ops";
import type { Change } from "./change";

/** They pass over these, and would go on with another document than everybody else. */
const LATER = new Set<Op["type"]>(["setStyle", "setDefaultStyle", "setSource", "setCitationSettings", "setTocList", "setWatermark", "setWordGoal"]);

/** Whether an editor that speaks `protocol` can carry out `change`. */
export const isKnownTo = (protocol: number, change: Pick<Change, "ops">): boolean => protocol > 1 || !change.ops.some((op) => LATER.has(op.type));

/** `changes` as such an editor can follow them, ending with the whole document, `doc`, if one of them
 *  has something that it doesn't know. It keeps the edits that it hasn't sent yet on top of that. */
export function forOlderEditors(changes: Change[], doc: Document): Change[] {
  if (changes.every((c) => isKnownTo(1, c))) return changes;
  const known = changes.map((c) => (isKnownTo(1, c) ? c : { ...c, ops: c.ops.filter((op) => !LATER.has(op.type)) }));
  const last = known.pop()!;
  return [...known, { ...last, ops: [...last.ops, { type: "setDocument", doc }] }];
}
