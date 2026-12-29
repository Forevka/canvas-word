# Track changes + comments — design spec

A **review layer** (tracked insertions/deletions/format changes plus threaded
comments) layered on WordCanvas as an extension. The core document model
(`shared/src/model/`) and the docx import/export stay untouched: no `w:ins` /
`w:del` / `w:rPrChange` / `w:comment*` in the core run stream. The overlay is a
parallel, anchored projection the core knows nothing about. This spec covers the
**data model** and the exact seams it hooks into.

---

## 1. The one design decision everything follows from

Two ways to represent a tracked change:

- **In-stream markers (Word/OOXML).** Wrap runs in `w:ins`/`w:del`; deleted text
  stays in the run list with a "deleted" flag. `CharStyle` would grow
  `trackInsert` / `trackDelete` / `rPrChange`, poisoning `styleEq` /
  `normalizeRuns` and forcing every layout / measure / export pass to be
  review-aware. It is part of the OOXML model. **Rejected by the constraint.**
- **Anchored overlay (this spec).** The core holds *exactly one* concrete text
  state. The review layer is a set of typed, attributed, offset-precise
  **anchors** into it, stored outside `Document` and rebased on every edit by the
  machinery bookmarks already use (`rebaseBookmarks`, `index.ts:637`).

The overlay needs one invariant to make accept/reject trivial:

> **The live core document = "all insertions kept, all deletions still present".**
> The text is the *original* plus every pending insertion, with nothing removed.

Given that, the four operations are bookkeeping:

| Record | Core text today | Accept | Reject |
|---|---|---|---|
| **insertion** | present | drop record | `deleteRange` over anchor + drop record |
| **deletion** | **present** (struck-through, not yet removed) | `deleteRange` over anchor + drop record | drop record |
| **format** | applied | drop record | re-apply inverse patch + drop record |

A tracked deletion removes nothing until accepted: the text stays live and is
only *painted* struck-through. That is what keeps the core review-unaware.

**Cost of this choice:** "deleted" text is still real text, so (a) the
caret/selection can land in it — suggestion-mode input must guard it;
(b) overlapping suggestions need precedence rules; (c) a plain
`serializeDocument` or default docx export contains the *rejected-deletions /
accepted-insertions* state, so callers wanting a clean file must bake first (§7).

---

## 2. Where it lives

```
frontend/src/review/            ← the entire extension; nothing here is imported by core
  model.ts        ReviewLayer types (below)
  intercept.ts    suggestion-mode transaction transformer (pure, headless-testable)
  rebase.ts       rebaseReviewLayer(mapPosition) + GC pass
  resolve.ts      accept/reject → core Transaction + ReviewOp
  decorate.ts     ReviewLayer + LayoutTree → paint decorations
  sync.ts         ReviewSyncClient (separate ws channel / message type)
  persist.ts      serializeReview / parseReview
  ooxml/          Word's w:ins/w:del/w:comment to and from the layer (§7)
```

The review layer is a **sibling of `doc`** in the editor runtime (`index.ts`),
never a field of `Document`:

```ts
// frontend/src/index.ts — runtime state, alongside `let doc: Document`
let review: ReviewLayer = emptyReview(docId);
```

`serializeDocument` is unchanged. The overlay serializes through its own
`serializeReview` on its own endpoint (§6).

---

## 3. Data model

All types live in `frontend/src/review/model.ts` — the `@forevka/wordcanvas`
namespace, **not** `@cw/shared/model`.

```ts
import type { DocPosition, CharStyle, UserInfo } from "@cw/shared";

/** A range into the LIVE document. start/end are (blockId, offset) positions —
 *  identical shape to BookmarkRange — and ride mapPosition on every edit, so the
 *  range tracks its text through inserts/deletes/splits. start===end is a point
 *  (a caret-anchored comment or an empty insertion stub). May span blocks. */
export interface ReviewAnchor {
  start: DocPosition;
  end: DocPosition;
}

export type SuggestionKind = "insert" | "delete" | "format";

export interface Suggestion {
  id: string;                 // client-minted, globally unique (freshId)
  kind: SuggestionKind;
  anchor: ReviewAnchor;       // covers text PRESENT in the doc (see the invariant)
  parts?: ReviewAnchor[];     // where its text is, if there is other text between (§5.1)
  exact?: boolean;            // insert, delete: grows only by text that says it is part of it (§5.1)
  author: UserInfo;           // attribution; embedder owns identity (same as Change.userId)
  createdAt: number;          // wall-clock ms; display/sort only

  /** format only: the patch this suggestion applied, plus its exact inverse so
   *  reject can undo it. Mirrors applyStylePatchToRuns semantics. */
  patch?: Partial<CharStyle>;
  inverse?: Partial<CharStyle>;

  /** Optional: groups several anchors authored by one continuous action (typing
   *  a word = one suggestion that grows) so the reviewer accepts/rejects as a
   *  unit and the change-list reads naturally. */
  groupId?: string;
}

export interface Comment {
  id: string;
  author: UserInfo;
  body: string;               // plain text in V1 (rich = a fragment in V2)
  createdAt: number;
  editedAt?: number;
}

export interface CommentThread {
  id: string;
  anchor: ReviewAnchor;       // highlighted span; start===end ⇒ point comment
  lost?: LostPlaces;          // where its ends were in text that is gone (§5.1)
  status: "open" | "resolved";
  comments: Comment[];        // ordered; comments[0] is the root
}

export interface ReviewLayer {
  docId: string;
  /** The core document version (recorder/SyncClient seq) these anchors were last
   *  rebased to. A late joiner whose doc is newer fast-forwards anchors by
   *  replaying core ops baseVersion..head through mapPosition (§5, §6). */
  baseVersion: number;
  suggestions: Suggestion[];
  threads: CommentThread[];
}
```

**Why anchors and not run flags:** anchors are the only representation the
pipeline already maintains for free. Bookmarks prove a `Record` of `{start,end}`
positions survives arbitrary edits via `mapPosition`; suggestions and threads are
that same shape plus a payload. No new invariant, no core change.

---

## 4. ReviewOp — mutating the overlay

Overlay edits are their own op set (for undo + sync). They target records **by
id** and never carry text offsets overlapping another review op, so any two
ReviewOps commute — OT between them is the identity. Their *anchors* move only
through **core** ops (§5).

```ts
export type ReviewOp =
  | { type: "addSuggestion"; s: Suggestion; moved?: true }   // moved: only if it is still open
  | { type: "removeSuggestion"; id: string }
  | { type: "growSuggestion"; id: string; end: DocPosition }   // typing extends an insert run
  | { type: "addThread"; t: CommentThread }
  | { type: "addComment"; threadId: string; c: Comment }
  | { type: "editComment"; threadId: string; commentId: string; body: string }
  | { type: "resolveThread"; threadId: string; resolved: boolean }
  | { type: "removeThread"; threadId: string };
```

Each applies to `ReviewLayer` and returns an inverse (for the review undo
channel) — same contract as core `applyOp`, but trivial: record-level
upserts/deletes.

On the wire each ReviewOp is wrapped in `{ op, dependsOnSeq, author }`, where
`dependsOnSeq` is the core document version it was authored against; the receiver
uses it for causal delivery and anchor fast-forward (§5.4). Transport-only, not
persisted in the `ReviewLayer` snapshot.

Concurrency stays simple: core ops move text and rebase anchors; review ops mutate
records and never move text. Neither transforms against the other — that is why
this is an extension, not a fork of the OT core.

---

## 5. Integration seams (named, concrete)

### 5.1 Anchor rebasing — mirror `rebaseBookmarks`
`index.ts` already rebases bookmarks through every applied op. Add the twin:

```ts
// frontend/src/index.ts, next to rebaseBookmarks (index.ts:637)
const rebaseReviewLayer = (mapPosition: (p: DocPosition) => DocPosition): void => {
  review = mapReviewAnchors(review, mapPosition);  // pure, in review/rebase.ts
};
```

Call it in the two places `rebaseBookmarks` is already called:
- `runOps` (`index.ts:658`) — local edits.
- `applyRemoteOps` (`index.ts:739`) — collaborator edits.

That makes every anchor track its text through local typing, undo/redo, and
remote OT edits. After rebasing, run the **GC pass** (`review/rebase.ts`): drop
zero-length deletion suggestions (their text got removed by a real edit), and
relocate comment anchors whose block was removed to the neighbor position
`mapPosition` returned (bookmarks collapse this way on `removeBlock`, ops.ts:543).

**A comment returns to its words with the text.** A position alone doesn't know them any more: when its
text is deleted, both ends come together, and with its paragraph it goes to the neighbour. So a
`MapPosition` also says which op it is of and what reverses that (`edit`), and `mapPlace`
(`review/places.ts`) notes in `lost` where an end was: in which paragraph, how far into it or into
what was deleted, and checksums of up to eight characters around, no text. The note is used up when
the same text is put back: by an `insertRuns` with `back`, which only undoing a deletion makes, or by
any op that brings the paragraph. If somebody changed the text on one side of the place meanwhile, the
other side is enough. It doesn't matter who undoes or refuses the deletion, or what was
typed meanwhile. Everybody goes through the same log, so clients, the stored layer and those who
come later get the same. Bookmarks do the same, with `lost` in their range.

- An op that was on its way while others deleted its text on the server before the last checkpoint is
  moved without the text around being known; then the length of what was deleted has to be the same.
- When two people delete overlapping text at the same moment and only one undoes it, a comment
  can be on a part of the words that came back.
- An older editor shows such a comment at a point until it loads the document again.

**Text typed right behind a suggestion, or within it, is no part of it.** Moved like a bookmark, a
suggestion would take it in: delete "30 days", type "60 days" behind it, and accepting the deletion
took both. So `mapSuggestion` leaves the end where it is, and text within divides the suggestion:
`anchor` still goes from its start to its end, `parts` says which stretches are its own. Always read
them with `rangesOf(s)`, not `s.anchor`.

An insertion does grow as its author types on. That can't be told from the position, and must come
out the same for everybody in whatever order things arrive, so the op says it: `suggestion` on an
`insertText` or `insertRuns` is the id of the insertion that the text is part of. `intercept` sets it,
and `unsuggested` does for text that its author puts in the middle of it without suggesting.

- Editors before protocol 2 don't set `suggestion`, and expect their insertions to grow. Records
  that a new editor made have `exact`; one without it still takes in text whose op says nothing, if it is an
  insertion. A deletion never does.
- A range never goes over several paragraphs: dividing one gives each half its own, also for a
  format, so that nothing moved or put in between becomes part of it. Older versions stored one
  range over all of them; `byParagraph` divides it when the review is loaded.
- An older editor moves `anchor` and leaves `parts` as they are. When the two don't fit each other,
  `rangesOf` goes by the anchor.
- Suggestions stored before have grown already. `untangled` takes out of them what somebody suggested
  there later. Text that was typed there without suggesting can't be told apart any more.
- Changes of formatting and comments keep growing, which takes no text away.

Undoing an edit that took text from a suggestion puts the text back, and the suggestion as it was
(`cutBy`), unless somebody else has decided on it meanwhile.

### 5.2 Suggestion mode — a transaction transformer
A pure function wraps `commit`. Mode **off** → identity; mode **on** → rewrites the
transaction so destructive edits become overlay records:

```ts
// frontend/src/review/intercept.ts  (headless-testable, like commands)
export function intercept(
  trn: Transaction,
  review: ReviewLayer,
  doc: Document,
  author: UserInfo,
): { core: Transaction; reviewOps: ReviewOp[] };
```

Per-op rewrite rules:

- **insertText / insertRuns** → applied unchanged; emit `addSuggestion{insert}`
  over the inserted range, or none if it is within or right behind the author's own insertion,
  which it then names (`suggestion`, §5.1) → contiguous typing is one record.
- **deleteRange** → **not** applied as a destructive delete. Partition the range:
  - sub-ranges inside *this author's own pending insertion* → really deleted
    (`deleteRange` kept in `core`) and that insertion record trimmed (you can
    hard-delete what was never original);
  - sub-ranges of original / others' text → **no core op**; emit
    `addSuggestion{delete}` over them. Caret moves to range start; text stays. With Delete
    the caret goes behind it (`selectionIfKept`). Going on with a key makes the record longer
    instead of adding one for each letter.
- **char-style (setRuns over a range)** → applied; emit
  `addSuggestion{format, patch, inverse}` for each stretch that changed in the same way, so
  that mixed text gets the look of each word back. They have one `groupId`.
- **setRuns that only changes case** → the words that change are deleted and written anew in
  front of that, as two suggestions.
- **setSectionProps, and a setParaStyle that changes `sectionBreak`, `pageBreakBefore` or
  `columnBreakBefore`** → applied; emit `addSuggestion{structural}` with that part of the op
  and its inverse (`shared/src/review/pageLayout.ts`). See "Page layout" below.
- **The rest of setParaStyle** (style, alignment, indents, spacing, lists, borders) → the same,
  with a record of its own. None for a paragraph that the author has suggested as well.
- **Everything else** (formatting of tables, objects) → applied and not
  recorded. If nothing of a transaction was recorded, `intercept` returns `untracked`, and
  the editor says so once each time suggesting is switched on.
- **splitParagraph / mergeParagraphs / insertBlock / removeBlock /
  insert·removeTableRow / insert·removeTableColumn** → applied unchanged (doc
  stays live) and emit `addSuggestion{structural, structural:{op, inverse,
  blockId}}`. The exact inverse is harvested from `applyOp` at intercept time.
  Accept drops the record; reject re-applies the stored inverse, at the place where
  its subject is now. For a column, the inverse holds the whole table as it was: reject
  takes only the column from it (`lineTakenBack`). So it is for a row where a merged cell is in the
  way: that is a `setTableStructure` whose `change` names the row (PROTOCOL.md). Merging and
  dividing cells isn't recorded. A deleted row has the ids of the cells above and below it
  (`beside`), so it comes back between them, each cell in its column. The record hangs
  on `blockId` (the created or merged block, the host table, or what is next to a removed
  block, with `was` for the side; `ends` has the paragraphs that got its end since, by being
  divided or joined, so that rejecting puts a break or a paragraph back there). It stays when that block goes, since rejecting another
  suggestion can bring the block back; until then `shownSuggestions` leaves it out. Paint marks
  it with a block-level change-bar (no text range to highlight). A removed block isn't in the
  document, but the page shows it (§5.3); a removed column only has a short line in the margin. `suggestionCards`
  (`review/describe.ts`) gives the Review pane its text from the inverse, a name for each card, and their order. Suggestions
  in the text of a removed block, row or column stay in the layer with their anchors, hidden
  (`shownSuggestions`), and are there again once rejecting or undoing brings the text back. Where one
  also covers text on the page, accept and reject settle that part and leave the rest. Settling ends
  with numbering the notes again, if others are left than before (`renumberedNotes`).

**Moved pages.** Moving a page is one suggestion in the pane, "Page layout" as well. Rejecting it
moves the blocks back with the text they have by then. Where an older editor made the suggestion,
a move is known by the same block going and coming in one step. In general, once structural
changes are undone, a text record only deletes what is still its own text (`settle`).

**Known limits when several people work on a table or page at once.** Text typed into a row or
column at the moment somebody deletes it doesn't come back when that deletion is rejected. When
somebody divides a paragraph on a page whose move was only suggested, rejecting the move leaves
the second half at the new place.

**Known limits of moves.** One rejected move goes back to its place, and so do several, all at once or
from the newest to the oldest. Where they are about the same paragraphs, rejecting them in another
order can leave a paragraph elsewhere: its neighbours then are at their old places, and no longer next
to each other. No text is lost. When a section at the end of the document was moved away, accepting
that in Word leaves an empty paragraph, as Word can't do without the last one.

**Page layout.** Enter at the end of a section divides the paragraph and moves the break to
the second half, so only all of it together makes sense: `settledWith` accepts and rejects
the structural records of such a group as one, and the Review pane shows them as one, "Page
layout". Rejecting takes back, property by property, what the suggestion changed and nobody
has changed since; a colleague's new margins stay. A break is where the end of its paragraph is
now. Rejecting one also takes what it had set out of the later ones (`withoutRejected`), or
rejecting those would bring it back. An editor of an earlier version applies the stored
inverses, newest first, which gives the same as long as nobody changed the section meanwhile.

Rejecting everything gives the document as it was, and so does rejecting one after the other,
the newest first. In another order, single suggestions that build on each other can leave a
paragraph divided elsewhere or a break behind; so can typing between two joins of the
same paragraph that is then deleted. `pageLayout.test.ts` holds the first to random edits.

**One deletion is one suggestion.** Deleting from one paragraph to another makes a record for each
piece of text, each paragraph and each join. `settledWith` accepts and rejects them as one, and the
Review pane shows one card: put back one at a time, the paragraphs could come in another order.
What was typed instead stays a suggestion of its own. Records stored without a `groupId` go
together by author and time. Those read from a .docx don't, since Word's times are too coarse,
so there each paragraph has its card.

**Formatting.** What one step did to the look of a paragraph and of its text, as making it a
heading does, is one change: `settledWith` accepts and rejects the records of a group in one
paragraph together, and the pane shows them as one, "Formatting". As with page layout,
rejecting leaves what somebody has changed since.

**Struck text** is still in the document, but for keys and Find it is gone (`struckIn`): while
suggesting, Delete and Backspace pass over it, and in every mode Find and Replace don't find
it. For the keys, `EditorState.review` is set while suggesting. Commands that would otherwise change text or notes
in a way that can't be suggested (deleting a note, pasting over cells) look at that too.

**Multi-op transactions (paste, cross-paragraph delete)** are decomposed: each op
routes through the SAME per-op logic against a *running* doc + review, and all
records from one transaction share a `groupId`, by which `settledWith` knows what belongs
together (cases in §8). Coordinate drift is handled as the commit
pipeline does: ops apply in sequence, and each already-emitted record's anchor
rebases forward through the later ops' position-mappers. A record is never rebased
through the op that created it — its anchor is already in that op's
post-coordinates. `acceptAll`/`rejectAll` resolve against a running doc too, so a
structural reject that re-merges/re-inserts whole blocks composes with the text
rejects whose anchors live on them.

The runtime applies `core` through the normal `commit` path (undoable, recorded,
synced as today) and applies `reviewOps` to the sidecar + broadcasts them (§5.4).

### 5.3 Paint decorations — mirror the search-rect channel
`afterMutation` already recomputes search highlights into a paint-only rect
channel (`runSearch` / `paintSearch`, `index.ts:670`). Add the same shape:

```ts
// computed in afterMutation, same spot as paintSearch
paint.setReviewDecorations(decorate(review, tree, scope()));
```

`decorate()` (`review/decorate.ts`) walks the layout tree once and emits:
- **insertion** → colored underline on covered fragments (author color);
- **deletion** → colored strikethrough on covered fragments;
- **comment** → highlight band under the span + a margin gutter pin;
- **change bar** → a vertical rule in the margin for any line a suggestion touches;
- **new table or table row** → a bar beside it, its text underlined, and an underlined "¶" in its empty cells.

These are **paint-only** and metric-neutral (underline/strike/highlight don't
change line breaking), so a suggestion triggers repaint, not relayout — like
search highlights. Measurement, pagination, export are untouched.

**Deleted paragraphs, tables, pictures and rows** are not in the document any more, and are shown
struck through where they were, so that nothing moves when they are deleted (`review/deletedView.ts`):
- What comes where is worked out by rejecting the deletions in a copy (`withDeleted`), in small
  groups of blocks that depend on each other. A group is only worked out again when its blocks or
  records change, so typing doesn't pay for it.
- The engine lays out the document with copies of the deleted blocks in it (`LayoutOptions.arrange`), and paragraphs
  that were joined divided again. Then the copies go from `page.blocks` to `page.struck`, and the rest gets
  the ids, offsets and row numbers of the document. So the caret, selection, Find, copying and
  counting never meet a deleted block. Only the painter, `decorate` and `struckAt` (clicking one selects its
  suggestion) read `page.struck`.
- `getLayoutTree()` is what is on the screen. `getDocumentPages()` is the layout without deleted blocks, for page
  numbers in a table of contents, in exports and in Organize pages.
- A deleted list item has the number it had before the suggestions, struck through, as in Word, and those
  after it are numbered as if it were gone. A deleted column isn't shown. Nor are deleted blocks in headers,
  footers, notes and text boxes, and paragraphs that were joined there aren't shown divided.
- Records of other people's changes come one by one, and are drawn together (`review/together.ts`).

### 5.4 Sync — a second, independent channel
Core ops sync via `SyncClient` (Jupiter/ShareDB). ReviewOps ride a parallel
channel — a new WebSocket message `type:"review"` on the same socket, or a small
`ReviewSyncClient`. Because ReviewOps commute (§4), the server totally-orders and
broadcasts them with no transform. Inbound **core** remote ops already rebase local
anchors via `rebaseReviewLayer` in `applyRemoteOps` (§5.1), so a remote insert
shifts everyone's comment pins.

The one non-optional requirement: the two channels are not atomically co-ordered,
so an inbound ReviewOp's *anchor* is causally dependent on the core op it was
authored with. Hence `dependsOnSeq` on each ReviewOp:

- **Causal hold.** Apply an inbound ReviewOp only once the document reaches
  `dependsOnSeq`; otherwise buffer it (a few ms in practice). Prevents an
  `addSuggestion` whose anchor points at not-yet-arrived text.
- **Anchor fast-forward.** When the receiver is *past* `dependsOnSeq` (it applied
  other core ops first), map the inbound anchor forward through core ops
  `dependsOnSeq..head` before inserting the record — the batch form of §5.1, the
  same routine late-join uses (§6). After that the anchor rebases normally.

**Concurrent resolution is convergent.** `removeSuggestion(id)` is id-keyed and
idempotent. Two reviewers accepting the same *deletion* both emit `deleteRange`
over the same range; OT collapses the second to empty (`transformOp` returns `[]`
for a fully-swallowed delete, transform.ts), so the text is removed once. For
**accept vs reject** racing the same record, the server's total order decides:
whichever lands first wins, and the later one finds the record gone and no-ops.
The core text op (if any) is the real authority.

### 5.5 Accept / reject — back to core ops
`review/resolve.ts` turns a reviewer action into a normal core `Transaction`
(undoable, synced, attributed) plus a `ReviewOp`, per the §1 table:

```ts
acceptSuggestion(id):  insert→[removeSuggestion]
                       delete→[core deleteRange(anchor)] + removeSuggestion
                       format→[removeSuggestion]
rejectSuggestion(id):  insert→[core deleteRange(anchor)] + removeSuggestion
                       delete→[removeSuggestion]
                       format→[core applyStylePatch(inverse, anchor)] + removeSuggestion
```

`acceptAll` / `rejectAll` fold **back-to-front by document order** (the discipline
replace-all uses, `ROADMAP.md` find/replace) so earlier anchors stay valid as
later ranges collapse. Anchors auto-rebase after each op, so order affects
determinism, not correctness.

### 5.6 Editing modes — the edit / suggest / view switch
Mode gates three already-existing behaviors. It is **session/UI state, not
document content**: it lives next to `readonly`, is never written to `Document` or
`ReviewLayer`, and is never synced (a local preference, like zoom).

```ts
export type EditMode = "edit" | "suggest" | "view";
// "view" === today's readonly:true. The three are mutually exclusive.
```

| Mode | `commit` (index.ts:685) | `intercept` (§5.2) | Editing chrome |
|---|---|---|---|
| `edit` | applies ops destructively | identity (passthrough) | shown |
| `suggest` | applies the rewritten ops | rewrites to overlay records | shown + a "Suggesting" affordance |
| `view` | **no-op** (drops every mutation) | — | hidden |

Adding `suggest` is a two-line change to the dispatch path: the `readonly` gate
already proves a mode can neutralize `commit`; `suggest` reuses it by routing the
transaction through `intercept` first. Remote ops (`applyRemoteOps`) bypass mode
entirely — a viewer/suggester still receives live peer edits, as readonly does
today.

Switching mid-session needs no migration: `suggest → edit` leaves suggestions
pending (no auto-accept); `edit → suggest` tracks the next edit. Editing over
suggestion-anchored text in `edit` mode is fine — destructive ops rebase anchors
(§5.1) and GC drops any record whose text was consumed. On every switch, clear
`pendingStyle` and any open suggestion-grow run so the next edit starts fresh.

**Per-user, embedder-lockable.** Mode is per *session*, not per document — Alice
can edit while Bob (external reviewer) suggests on the same live doc. Because the
embedder owns auth, expose a lock to *force* a mode and hide the switch:

```ts
new WordCanvas({
  mode?: EditMode,                    // initial mode (default "edit"; "view" === readonly:true)
  allowedModes?: EditMode[],          // omit ⇒ all three; e.g. ["suggest","view"] locks out raw editing
});
```

When `allowedModes` excludes the current `mode`, the picker is hidden and
`setMode` to a disallowed value returns false. This embeds "external collaborators
can only suggest" without trusting the client: the server still authorizes every
change, and the UI won't offer edit mode.

**Presence (optional, cosmetic).** The presence channel may carry each peer's mode
so the roster reads "Alice — editing / Bob — suggesting". Display only.

**UI.** A toolbar mode dropdown (Editing / Suggesting / Viewing), the Google-Docs
pattern. `view` reuses the existing readonly chrome-hiding path.

---

## 6. Persistence & late join

- Stored on its **own** endpoint, e.g. `GET/PUT /docs/:id/review` (snapshot) or an
  append log `POST /docs/:id/review/ops`. **Never** part of the `/docs` document
  snapshot, so `serializeDocument` and the docx pipeline stay clean.
- The backend already reuses the shared model and replays the change log; the
  review store sits beside it. The existing **session-end webhook** can include
  `{ review }` so downstream systems get suggestions + comments.
- **Late join / version skew:** the loader fetches the doc at `head` and the
  review layer at its `baseVersion`. If `review.baseVersion < head`, replay core
  ops `baseVersion..head`, fold each op's `mapPosition` over the anchors (batch
  form of §5.1), then set `baseVersion = head`. Same machinery, run once at load.

---

## 7. The OOXML boundary

- **Untouched:** `shared/src/model/*`, `frontend/src/import/docx/*`,
  `frontend/src/export/docx/writeDocx.ts`. No review concepts enter `CharStyle`,
  `styleEq`, `normalizeRuns`, the importer prop tables, or `writeDocx`.
- **Default export bakes.** Because the live model carries pending deletions as
  real text, `exportDocx()` first produces a clean state — `acceptAll` (or
  `rejectAll`, caller's choice) applied to a *copy* — then runs the existing
  writer. A plain consumer gets a plain document.
- **Word's own markup** goes through an adapter on each side, `frontend/src/review/ooxml/`. The
  importer and the writer don't know about it.
  - *Import* (`importReview.ts`): rewrite `document.xml` and the parts of headers, footers and notes so that inserted and deleted text are both
    ordinary text, with a bookmark around each piece; import that; turn the bookmarks, which the
    importer resolves to exact positions, into suggestions and threads. For a paragraph mark, line
    break or table row that came or went, the operation and its inverse are taken from applying
    them, as in §5.2. `structural.order` keeps the order in which those build on each other.
    Where no edit reaches (`locateParagraph`), such as a table within a table, a paragraph or row that came
    or went is settled as accepted, with a warning.
  - *Export* (`exportReview.ts`): put structural deletions back, since a Word file still has them;
    put bookmarks where the suggestions and comments are; write that; turn the bookmarks into
    `w:ins`, `w:del`, `w:rPrChange` and comments.
    What was moved has the same id at both places, so the copy at the new place gets other ids, and its
    own footnotes, before the old one is put back. It is a `w:moveFrom` and `w:moveTo` only while both
    have the same text: refusing a move in Word keeps what was done to the text at the new place.
    There are no bookmarks at a picture, text box or equation, so a paragraph stands in front of it to
    hold one, in both directions. What Word can't track is written as accepted, with a warning: it must
    never come back into the document without a mark.
    Of paragraphs that become one, Word keeps the format of the last, and the editor that of the first.
    So the last gets the format it should have, and the old one as `w:pPrChange`. Nor can Word remove
    the end of the last paragraph: when that came or went, the end of the one before is marked instead.
    A changed link is written as text that was deleted and added. Never track only the field around it:
    Word removes the text with it when that is refused.
    All of this was tried in Word itself; `word.ts` knows about text only.
  - *Times*: Word takes `w:date` for the time of day where the author was, whatever its Z says. What that
    was in UTC is in `w16du:dateUtc`, and for comments in `commentsExtensible.xml`. We read that first and
    write both, with UTC in both. Without it, as from an older Word, `w:date` is read as UTC.
  - What Word would give for accept-all and reject-all is worked out from the XML alone in
    `word.ts`, and the tests hold both sides to it.

---

## 8. Scope & honest hard cases

- **Structural suggestions** — tracked paragraph split/merge, block add/remove,
  table row/column add/remove (§5.2). A `structural` record carries the applied
  `op` + its exact `inverse` (from `applyOp` at intercept time) + the `blockId` it
  hangs on; accept drops the record, reject re-applies the inverse. It is
  block-keyed (its degenerate point anchor still rides `mapPosition`) and isn't GC'd: where
  its block is gone it isn't shown (`shownSuggestions`, §5.2).
  `acceptAll`/`rejectAll` resolve structural records newest-first (reverse
  application order — a paste's split then insert unwinds correctly; of those with one
  time, as older versions stored them, the later in the list first: `newestFirst`) before the
  positionally-folded text records, against a running doc so structural and text
  rejects compose.
- **Tracked paste & cross-paragraph delete** — decomposed per-op, bundled under
  one `groupId` (§5.2). A multi-block paste emits insert + structural records for
  all pasted content; a cross-paragraph delete becomes tracked delete + merge
  records. Reject reverses the whole action.

**Deferred / called out:**
- **Overlapping suggestions** (a delete inside an insert; a format over a delete).
  V1 precedence: an insertion fully inside a deletion is hard-removed on
  accept-delete; a format over deleted text is dropped when the deletion is
  accepted. Document the table; complex partial overlaps are V2.
- **Editing inside a deletion range** in suggestion mode — guarded: typing splits
  the deletion record around the caret and starts a fresh insertion (Word
  behavior). Worth a dedicated test matrix.
- **Review undo.** Suggestion creation and accept/reject are real core
  transactions (already undoable) paired with ReviewOps; ReviewOps carry inverses
  and join a **separate review undo channel** so Ctrl+Z over a text edit and over
  a "resolve thread" don't interleave confusingly. Revisit if users want unified
  undo.
- **Anchor GC** after block removal — specified in §5.1; needs the same
  neighbor-collapse semantics bookmarks use, plus dropping emptied deletion
  records.

---

## 9. Public API (`@forevka/wordcanvas`)

```ts
new WordCanvas({
  …,
  mode?: EditMode,                   // "edit" (default) | "suggest" | "view"
  allowedModes?: EditMode[],         // lock the picker (§5.6); omit ⇒ all three
  // readonly?: true                 // back-compat alias for mode:"view"
});

ed.setMode(mode: EditMode): boolean;               // false if disallowed (§5.6)
ed.getMode(): EditMode;
// ed.setSuggestionMode(on) — back-compat alias for setMode("suggest"|"edit")

ed.getReview(): ReviewLayer;                       // read-only snapshot
ed.acceptSuggestion(id) / rejectSuggestion(id): void;
ed.acceptAllSuggestions() / rejectAllSuggestions(): void;
ed.addComment(body: string): string;               // anchors to current selection; returns threadId
ed.replyToComment(threadId, body): void;
ed.resolveThread(threadId, resolved = true): void;
ed.showComment(threadId, { caret? }): Promise<boolean>;        // opens the pane at it and scrolls there; false if it isn't there
ed.exportDocx({ tracked?: "reject" | "accept" | "keep" }): Promise<Blob>; // §7; default "reject"
ed.compareWith(other: Document | ArrayBuffer | File): Promise<CompareResult>; // §10
//   → { changes: CompareChange[], exportDocx(): Promise<Blob>, close(): void }

// events (added to WordCanvasEventMap)
ed.on("suggestionAdded",  ({ suggestion }) => …);
ed.on("suggestionResolved", ({ id, action }) => …); // "accept" | "reject"
ed.on("commentAdded",     ({ threadId, comment }) => …);
ed.on("threadResolved",   ({ threadId }) => …);
ed.on("modeChanged",      ({ mode }) => …);         // edit | suggest | view
```

All of it is additive: existing constructor options, events, and the core
document model are unchanged.

---

## 10. Comparing two documents

Review ▸ Compare, "Compare with now" on an old version, and `ed.compareWith(other)` show what is
different between two documents. That has no part in the review layer: the result is a document of
its own, shown read-only over the editor, and nothing in it can be accepted.

- `compareDocuments(before, after)` (`shared/src/compare`) gives one document that has everything of
  both, a list of `changes` as a person would count them, and `marks` that say what in the document
  came or went. The model is Word's: text is there or not, and so is the end of each paragraph. Drop
  what came and the first version is left; drop what went and it is the second. The tests hold it
  to that with random edits.
- Paragraphs, rows and notes are paired first, by equal text and then by how many words they share
  (`align.ts`); then words within a pair (`text.ts`). A paragraph of three words or more that is
  gone in one place and new in another was moved. Fields whose result changes by itself, such as
  page numbers and dates, are compared by what they show, not by the number of the day.
- `frontend/src/compare` runs that in a worker, draws the marks (`draw.ts`), and lists the changes.
- For Word, `review/ooxml/compared.ts` hands the marks to the same bookmark trick as in §7, in
  headers, footers and notes as well, with `w:moveFrom`/`w:moveTo` and `w:pPrChange`.
- What Word has no tracked change for is listed, and left as in the newer version in the file: how a
  table or a picture looks, page setup, a new table of contents. A table whose number of columns
  changed counts as one that went and one that came, and so does one with merged cells and other
  rows. Text in shapes is not compared word by word.
