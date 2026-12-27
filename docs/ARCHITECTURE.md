# canvas-word — Architecture

A Word-like, page-accurate document editor rendered on `<canvas>`, using
[`@chenglou/pretext`](https://github.com/chenglou/pretext) for text measurement and
line-breaking. Same architectural family as post-2021 Google Docs: the browser never lays
out document text — we do.

```
┌─────────────────────────────────────────────────────────────┐
│  Input layer        mouse / keyboard / IME proxy / clipboard │
└───────────────┬─────────────────────────────────────────────┘
                │ commands
┌───────────────▼─────────────────────────────────────────────┐
│  Editor core        EditorState · transactions · undo       │
└───────────────┬─────────────────────────────────────────────┘
                │ ops mutate
┌───────────────▼─────────────────────────────────────────────┐
│  Document model     Document → Block → Paragraph → Run      │
└───────────────┬─────────────────────────────────────────────┘
                │ dirty blocks invalidate
┌───────────────▼─────────────────────────────────────────────┐
│  Layout engine      pretext line-breaking → LineBoxes →     │
│                     pagination → LayoutTree (Pages)         │
└───────────────┬─────────────────────────────────────────────┘
                │ placed fragments (absolute coords)
┌───────────────▼──────────────────────┬──────────────────────┐
│  Paint layer (canvas, virtualized)   │  A11y mirror (DOM)   │
└──────────────────────────────────────┴──────────────────────┘
```

**One-way data flow:** input → command → transaction → new model → incremental layout →
paint (next rAF). Selection and hit-testing *read* the layout tree; nothing writes upward.

---

## 1. Document model (`shared/src/model/`)

Single source of truth: pure data, no DOM/canvas knowledge, serializable. Lives in
`shared` (not `frontend`) so the Node backend reuses the same model, ops, and OT
primitives.

### Tree shape

```
Document
└─ Section            (page size, margins, headers/footers — one to start)
   └─ Block[]
      ├─ Paragraph    { runs: Run[], paraStyle }     ← 95% of blocks
      ├─ Table        { rows → cells → Block[] }     ← phase 4+
      └─ ImageBlock   { src, size, wrap-mode }
Run = { text: string, charStyle: CharStyle }          ← style-homogeneous span
```

- `CharStyle`: font family/size/weight/italic, color, underline, strikethrough,
  letter-spacing. Maps 1:1 onto pretext's `RichInlineItem` font strings.
- `ParaStyle`: alignment, line-height, space before/after, indents, named style ref
  (Heading 1…) resolved through a `Stylesheet` cascade.
- Adjacent equal-styled runs merge on every edit (normalization pass), keeping run count
  low and pretext `prepareRichInline` inputs small.

### Addressing & operations

- `DocPosition = { blockId: string, offset: number }` — offsets are **UTF-16 code unit**
  indices into the paragraph's concatenated run text (the unit pretext/`Intl.Segmenter`
  use, so no conversion layer).
- Blocks get stable string IDs; layout cache and undo reference IDs, never array indices.
- All mutation goes through **operations**: `insertText`, `deleteRange`, `applyCharStyle`,
  `setParaStyle`, `splitParagraph`, `mergeParagraphs`, `insertBlock`, `removeBlock`. Each
  op returns its **inverse op**, so undo is free and OT/CRDT collaboration slots in at this
  seam.
- Ops also report a **position-mapping function** so selection and stored positions survive
  edits (insert 3 chars before offset 10 → offset 13).

## 2. Layout engine (`frontend/src/layout/`)

Turns the model into a `LayoutTree` of absolutely-positioned fragments. The only place
pretext is imported.

### Per-paragraph: pretext does the hard part

```
Paragraph.runs ──► RichInlineItem[] ──► prepareRichInline()      (cached)
                                          │
        maxWidth (content box, per page)  ▼
        ──────────────► layoutNextRichInlineLineRange() loop ──► LineBox[]
```

- **Prepare cache:** `Map<blockId, { revision, prepared: PreparedRichInline }>`.
  `prepareRichInline` runs the expensive measurement once; invalidated only when a
  paragraph's text/styles change (revision counter bumped by ops). Width changes do **not**
  invalidate it — re-running the line-range loop is cheap arithmetic. This is pretext's
  whole value proposition.
- Each `LineBox` records y-offset, ascent/height, and `InlineFragment[]` — runs of
  same-styled text with `x`, `width`, source `{blockId, startOffset, endOffset}`, and
  per-cluster advances (for caret math).
- Justified/centered/right alignment happens here by distributing leftover width. pretext
  gives line content and natural width; alignment is our pass.

### Block flow + pagination

```
for each block:  lines = linesOf(block, contentWidth)
                 fill current page; when page is full → break
```

- A `Page` is `{ index, blocks: PlacedBlock[] }`; `PlacedBlock` holds the block's lines
  with page-relative coordinates.
- Break rules live here: widow/orphan control (never orphan a single line),
  `keep-with-next` for headings, unbreakable blocks (images) push to the next page.
- **Line-level breaking** is what makes this Word-like: a 200-line paragraph spans pages
  mid-paragraph, which contenteditable-based editors struggle to do honestly.

### Citations are worked out, not written

What a citation says ("[7]") and the list of sources depend on the whole document, so neither is stored as text
(`shared/src/citations/derive.ts`). A citation is a field that holds its sources, and the list is one block.
`resolveReferences(doc)` puts in what citations say, as it does with caption numbers and cross-references, and
`displayDocument(doc)` also writes lists of sources out as paragraphs. Layout lays that out and puts the offsets of the
lines back into the model's. Copying, text export and the word count read the same.

Commands never rewrite other citations. If they did, two people citing at the same moment would each rewrite what the
other had, and their texts would end up different or doubled. This way they agree as soon as they have the same
citations, and undo, deleting text and accepting a suggestion need nothing more. The text in a citation's runs is what
it said when it was made. It is shown if its source is missing, and code that reads only text finds it: use
`displayText` or `displayDocument` for what the reader sees.

Read sources with `sourcesOf(doc)` and what a citation cites with `itemsOf(spec)` or `citationItems(doc, fieldId)`, not
from `doc.sources` and `spec.items`: a file or another editor can put anything there. They leave out what is no source and
cut a field at 5,000 characters. What citations, references and further lists of
sources show is bounded by the size of the document (`MIN_WORK`): beyond that a citation shows its stored text, as does one of
more than 20,000 characters, and a list only says that the first has the same.

### Incrementality

- Ops mark blocks dirty. Re-layout starts at the **first dirty block's page** and walks
  forward, stopping early once a block lands at the same `(page, y)` as before (positions
  converged → everything after is unchanged).
- Typical keystroke: 1 paragraph re-broken (cache hit on all others), 0–1 pages repainted.

### Geometry queries (consumed by input + paint)

- `hitTest(pageIndex, x, y) → DocPosition` — line by y, then cluster by x using fragment
  advances.
- `caretRect(pos) → {page, x, y, height}` and `selectionRects(range) → Rect[]` (per-line
  rectangles; handles multi-page selections).

## 3. Paint layer (`frontend/src/paint/`)

Takes the `LayoutTree` + `EditorState`, draws pixels. No measurement happens here — that
would defeat pretext.

- **Page virtualization:** the scroll container holds sized placeholder divs (one per page,
  exact page height known from layout without painting). Only pages intersecting the
  viewport get a real `<canvas>`, plus ~2 pages of overscan. 500-page documents cost ~3
  live canvases.
- **DPR-correct:** canvas backing store = CSS size × `devicePixelRatio`; re-rasterize on
  zoom (zoom = scale transform + crisper re-paint, *not* re-layout — layout stays in CSS
  px).
- **Paint order per page:** page background/shadow → selection highlight rects → text
  fragments (`ctx.fillText` per fragment, one call per same-style run, not per glyph) →
  underline/strikethrough lines → embedded objects.
- **Caret is an overlay** (absolutely-positioned 1px DOM div or tiny top canvas) so blinking
  never triggers page repaints.
- **Damage tracking:** repaint only pages whose content or selection changed; within a page,
  optional dirty-rect clip for the common single-line edit.

## 4. Input layer (`frontend/src/input/`)

The hardest layer to get right, because we threw away contenteditable.

### The IME proxy (critical piece)

A visually-hidden but *focusable* `contenteditable` div (the "proxy"), always focused while
the editor is active and absolutely positioned at the caret's screen location (so native
IME candidate windows pop up in the right place).

- `beforeinput`/`keydown` → translated to commands; the proxy's own content is thrown away.
- **Composition** (`compositionstart/update/end`): during composition the composition string
  renders *inline at the caret* with underline decoration (a transient "phantom run"
  injected at layout time, not a model edit); on `compositionend` it becomes a real
  `insertText` op. The only honest way to do CJK/dead-key input on canvas.
- The proxy doubles as the screen-reader text surface (see a11y).

### Selection controller

- `mousedown → hitTest → anchor`; drag extends `focus`; auto-scroll near viewport edges.
- Double-click = word select (via `Intl.Segmenter` word granularity, the segmentation
  pretext uses, so selections align with line-break opportunities); triple-click =
  paragraph.
- Keyboard movement: arrows (cluster-wise, via fragment advances), Ctrl+arrows (word-wise),
  Home/End (line — needs layout, not just model), PageUp/Down, shift-variants extend.
  Up/Down preserve a "goal X" column across lines.

### Clipboard

- **Copy/cut:** serialize selection to `text/html` + `text/plain` via the async Clipboard
  API (the HTML flavor makes paste into real Word/Docs work).
  It is what is shown: suggestions count as made, and fields, notes and list numbers are
  text. What HTML has no word for (a numbered heading, "1.1", a footnote) is written as Word
  writes it, with the number in the text for everybody else. A formula is MathML, which Word reads too, and LaTeX in the
  plain text; an object of another program is its name.
- **Between our editors** a third type, `application/x-wordcanvas` (`input/ownClip.ts`, loaded when the document gets the focus), carries an
  `Excerpt` (`shared/src/excerpt.ts`): the selected part of the document with its notes, comments,
  suggestions, bookmarks and sources. It is a type of its own, and not in the HTML, so that no other
  program gets a comment or text that somebody suggested to delete. What comes back is untrusted: it goes
  through `soundDocument` and `soundReview`, and picture addresses that the document doesn't have are dropped.
  `editor/pasteExcerpt.ts` gives everything new ids and makes one transaction of it. After a cut in the same
  document, comments and suggestions move and keep their ids. A copied comment stays its author's and says of which it is
  a copy (`copyOf`): the server takes its words from there, and tells nobody. A copied suggestion is the paster's. Fields
  are limited to those the editor makes, those of add-ins and those the document has (`fieldHere`); the export writes none
  that `actsOnOpening`, and nothing that has Word read another file into the text (`w:altChunk`). An object of another program
  (MathType) comes back only where the document has the same one (`embeddedHere`), and is its name anywhere else. Where the
  excerpt can't stand, the HTML is taken.
  `editor/pasteEverything.test.ts` cuts and pastes everything that `everyPlace` has: a new kind of thing is in it by itself.
  Only a copy event can write the type and only a paste or drop event can read it, so the menu's Paste knows
  it just for what was copied on the same page.
  A selected picture is written a second time, with a PNG beside the HTML, which only the asynchronous clipboard can do,
  and that can't have our type. So the HTML of selected objects has an id (`data-cw-copy`), and an editor that is given it
  asks the page or tab that copied it (`recallCopy`, a `BroadcastChannel`, so only of the same site). Without an answer it takes the HTML.
- **Paste:** sanitize incoming HTML → whitelist-map to runs/paragraph styles → insert as a
  model fragment. Plain-text fallback always works. Formulas come from `<math>`, or from the comment in which Word writes
  its own (`input/pasteMath.ts`, loaded only for a clipboard that has one).

### Keymap / commands

Single dispatch table: `Ctrl+B → toggleCharStyle('bold')`, `Ctrl+Z → undo`, `Enter →
splitParagraph`, … Commands are pure `(state) → Transaction | null`, so toolbar buttons and
keys share one code path and the whole editing surface is testable headless.

## 5. Editor core (`frontend/src/editor/`)

```
EditorState = { doc: Document, selection: DocSelection, stylesheet: Stylesheet }
Transaction = { ops: Op[], selectionAfter, inverseOps, origin }
```

- `applyTransaction(state, tr) → state'`, then: invalidate layout for `tr`'s dirty blocks,
  schedule paint on next `requestAnimationFrame` (coalesces input bursts).
- **Undo manager:** stack of inverse-op groups; consecutive typing coalesces into one undo
  step (broken by pauses >1s, selection moves, or style changes — Word behavior).
- State is immutable-by-convention (ops produce new run arrays), enabling cheap dirty
  checking and future time-travel/collab.

## 6. Accessibility (`frontend/src/a11y/`)

Canvas text is invisible to assistive tech. Mitigation is non-negotiable:

- The IME proxy is upgraded to an **a11y mirror**: it holds the plain text of the
  paragraph(s) around the caret with a real DOM selection kept in sync, so screen readers
  announce what's being read/edited. (Google Docs ships a variant of this.)
- ARIA live region for editor announcements ("Bold on", "Page 3 of 12").
- Full-document export to honest DOM stays available (print preview / reader mode).

---

## Repository layout

An npm-workspace monorepo. The editor layers above live in the `frontend` workspace; the
model and OT primitives live in `shared` so the backend reuses them.

```
shared/    src/model/ (document, ops, position, stylesheet, text, tableGrid, lists)
           src/ (change, transform, replay, ids)   ← OT collaboration primitives
           src/persist/ (serialize, media)
frontend/  src/layout/  src/paint/  src/input/  src/editor/  src/a11y/
           src/import/docx/   ← .docx import (IMPORT.md)
           src/export/        ← .docx + PDF export, DOM-free measure host (EXPORT.md)
           src/sync/          ← live-collaboration client
           src/media/  src/fonts/  src/ui/  src/app/  src/model/ (sample/stress docs)
           src/wordcanvas.ts  ← @forevka/wordcanvas library entry
           src/editorApp.ts  src/main.ts  ← composition root + demo chrome
backend/   src/ (server, db, store/ChangeStore, export, import, admin, auth, webhooks, openapi)
dashboard/ admin panel (Vite)
examples/  embed-offline, embed-live   web/  Caddyfile (edge)
```

See the **Workspaces** and **Editor layer map** tables in [README.md](./README.md) for the
per-directory breakdown.

### Collaboration & backend (the OT seam, realized)

The invertible-op seam from §1 is built. `shared/` holds change/transform/replay
primitives; the editor's `sync/` records local edits and streams them over a WebSocket; the
Node `backend/` transforms and broadcasts them against a Postgres-backed `ChangeStore`, and
runs the same import/export pipelines server-side (render to PDF/DOCX without a browser).
The server's log is the only truth: a client keeps the document that log defines, rebases
its unconfirmed edits onto each incoming change with the same `transform` the server will
use, and shows the two combined. Clients therefore agree by construction; `transform.ts`
decides how well an edit keeps its intent. An op whose target is gone does nothing, for
everyone (`replay.ts`). `backend/integration/convergence.test.ts` checks this with random
edits, dropped connections and restarts. Who may do what is decided by a signed token from
the host app ([AUTH.md](./AUTH.md)). Identity, presence, and attribution ride the same channel; `dashboard/` and integration
tokens sit on top.

## Build order (delivered)

Milestones 1–6 shipped in order; the editor then closed out the [ROADMAP.md](./ROADMAP.md)
feature plan and grew the collaboration backend, export pipelines, and distribution layer
above. Full delivery log: the **Implementation history** table in [README.md](./README.md).

1. **Read-only renderer** — model → pretext layout → single-page canvas paint. Proves the
   pretext integration and prepare-cache before any editing complexity.
2. **Pagination + virtualized scroll** — multi-page, widow/orphan rules, 1000-page perf check.
3. **Selection + caret** — hit-testing, mouse/keyboard selection, caret overlay. Still read-only.
4. **Editing** — ops, transactions, undo, plain typing through the IME proxy (ASCII first,
   then composition/IME).
5. **Rich text** — char/para styles, toolbar, clipboard HTML in/out.
6. **Word furniture** — tables, images, headers/footers, find/replace, .docx import/export.

## Key risks & mitigations

| Risk | Mitigation |
|---|---|
| IME edge cases (CJK, dead keys, Android GBoard) | Proxy pattern from day one; test matrix early (milestone 4, not 6) |
| Font availability mismatch (layout vs paint) | `document.fonts.load()` before first layout; re-layout on `fonts.ready` |
| pretext API churn (young library) | All pretext calls confined to `frontend/src/layout/` — one adapter module |
| A11y debt | Mirror built in milestone 4 alongside typing, not bolted on |
| Float/decimal coordinate blur | Round paint coords to device pixels; keep layout in float CSS px |
