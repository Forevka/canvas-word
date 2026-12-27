// Where the caret goes when somebody else writes right at it.
import { insertedBy, type DocPosition, type DocSelection, type MapPosition, type Op } from "@cw/shared";

const same = (a: DocPosition, b: DocPosition): boolean => a.blockId === b.blockId && a.offset === b.offset;

/** Somebody else's selection. `ahead`: it counts edits of theirs that the server hadn't confirmed when they sent it. */
export type PeerSelection = DocSelection & { ahead?: true };

/** Other people's carets through an edit, of the peer `by` or, without that, of somebody unknown or our own. One that
 *  is ahead of its owner's edits has moved with them already. */
export function peersPast(peers: ReadonlyMap<string, { selection: PeerSelection | null }>, mapPosition: MapPosition, by?: string): void {
  for (const [siteId, peer] of peers) {
    if (!peer.selection || (siteId === by && peer.selection.ahead)) continue;
    const { anchor, focus, ahead } = peer.selection;
    peer.selection = { anchor: mapPosition(anchor), focus: mapPosition(focus), ...(ahead ? { ahead } : {}) };
  }
}

/** The end of a text through somebody else's `op`: what they put right behind it, also an Enter, isn't part of it. */
export function endPast(end: DocPosition, op: Op, mapPosition: MapPosition): DocPosition {
  const at = op.type === "splitParagraph" ? op.at : insertedBy(op)?.at;
  return at && same(at, end) ? end : mapPosition(end);
}

/** A selection through somebody else's `op`. `ownEnd`: where what its owner typed last ends. A caret there
 *  stays there: behind the others' text, two who write at one spot would get their letters mixed. Any
 *  other goes along, or it would be left in the middle of what somebody is writing. A range doesn't grow by
 *  what others put at its end; `backwards`: that is its anchor. */
export function selectionPast(sel: DocSelection, op: Op, mapPosition: MapPosition, ownEnd: DocPosition | null, backwards: boolean): DocSelection {
  const { anchor, focus } = sel;
  if (same(anchor, focus)) {
    const caret = ownEnd && same(ownEnd, focus) ? endPast(focus, op, mapPosition) : mapPosition(focus);
    return { ...sel, anchor: caret, focus: caret };
  }
  const [first, last] = [mapPosition(backwards ? focus : anchor), endPast(backwards ? anchor : focus, op, mapPosition)];
  return { ...sel, anchor: backwards ? last : first, focus: backwards ? first : last };
}
