# Export (PDF + DOCX)

The editor exports the document model to **PDF** (page-accurate) and **DOCX**
(hand-rolled OOXML). Both run **isomorphically**: the same pure pipeline executes
in a browser Web Worker *and* on a Node backend (no DOM), tested under vitest.
The feature is additive under `frontend/src/export/`, plus one small seam in
`frontend/src/layout/metrics.ts`.

```
exportDocument(doc, "pdf"|"docx")   main thread: resolve image bytes, post to worker
  └─ worker.ts ─ runExport()        pure, DOM-free (also the Node entry)
       ├─ pdf/renderPdf.ts          layout engine → LayoutTree → pdfkit
       └─ docx/writeDocx.ts         model → OOXML parts → fflate zip
```

## PDF — page-accurate, by reusing the layout engine

PDF is **not** a reflow. `renderPdf` runs the editor's own
`createLayoutEngine().layout(doc)` to get the `LayoutTree` (absolute page
geometry), then `pdf/paintBlock.ts` draws each page with pdfkit — a
constant-for-constant inverse of `frontend/src/paint/renderer.ts` (same baseline
formula, sub/super shifts, underline/strike offsets, default grid color,
footnote-rule width, leader dashes). A PDF page matches the canvas
pixel-for-pixel (modulo metric-clone glyph shapes). The model is CSS px (96dpi);
each PDF page is sized in points and scaled by 72/96, so the painter keeps
drawing in document px.

**Custom blocks** (`registerBlockType`) render too: their `paint(ctx, box, data)`
is replayed through a **Canvas2D→pdfkit vector shim** (`pdf/canvasToPdf.ts`) that
implements the common Canvas2D surface and forwards each call to pdfkit as vector
ops — pure JS, so it runs headlessly (Node backend, ClearScript) with no native
canvas. It needs the block type registered in the export context: true for the
headless hosts (they register in-process); the browser editor's worker export has
no registry, so a doc with a registered custom block is exported **inline on the
main thread** instead (`exportDocument.ts`). `paint` runs clipped to the box and
save/restore-balanced, so a plugin bug can't leak state onto the page.

### Running the layout engine without a DOM (the crux)

The engine measures text through a 2D canvas in two spots: `metrics.ts` and
`@chenglou/pretext` (`getMeasureContext`). `shared/measureHost.ts` makes both
DOM-free by routing them through a **fontkit-backed shim** (`shared/fontkitContext.ts`)
over the bundled fonts — the **same** path in the browser worker and on Node, so an
exported PDF is identical across environments (no system fonts anywhere). It also
loads the bundled faces for pdfkit to embed.

The editor renders the **same bundled fonts** (`charStyleToFont` maps families to
clones, `shared/editorFonts.ts` loads them as `FontFace`s), and **line heights
come from the baked numbers of the font that the document names**
(`naturalHeights.ts`) rather than the live canvas/fontkit context, so the editor, the browser export, and the Node export all
paginate identically. See `FONTS.md` ("Pagination parity") for the why and how.

### pdfkit JPEG colorspace fix

pdfkit 0.19's JPEG parser reads the first component's *id* instead of the
component *count*, tagging every standard color JPEG `DeviceGray` (renders grayed
and garbled). `pdf/paintBlock.ts` parses the real SOF component count and
overrides `colorSpace` (via pdfkit's `openImage`) before placing the image.

### Fonts

`shared/fonts/` ships the bundled faces (each R/B/I/BI): Carlito↔Calibri,
Caladea↔Cambria, Gelasio↔Georgia, Arimo↔Arial, Cousine↔Courier New, plus the
**genuine Times New Roman** (bundled on request — proprietary; see `FONTS.md` and
`fonts/LICENSES.md`). The family→clone map and substitution live in
`frontend/src/fonts/clones.ts` (`cloneFamilyFor`), shared with the editor; `Arimo` is the
fallback (emits a `font-substituted` warning). `shared/fontRegistry.ts` loads/
resolves them via fontkit. Node reads the files with `fs`; the browser worker
`fetch`es them (Vite emits them as assets). **Full rationale: `FONTS.md`.**

## DOCX — hand-rolled OOXML, the inverse of the importer

`writeDocx` emits `document.xml`, `styles.xml`, `numbering.xml`, `footnotes.xml`,
`settings.xml`, header/footer parts, `[Content_Types].xml`, and `.rels`, then zips
with `fflate`. Unit inverses live in `frontend/src/export/units.ts` (px→twips ×15,
→half-pt ×1.5, →EMU ×9525, border →eighth-pt ×6). The writer gives
runs and paragraphs their full look (every toggle explicit on/off), and `ownLook.ts` then takes out what
`w:docDefaults` and the chain of styles say anyway, so that a style changed in Word changes its text. A property
stays where that isn't certain: what the style of a table says, a toggle that two levels switch on, what nothing says
and programs take differently, unknown styles and suggested ones. `exportReview` does it after writing the suggestions. Row spans re-synthesize the
`w:vMerge="continue"` cells the importer drops; list ids are remapped to integer
`numId`s shared between `numbering.xml` and `w:numPr`.

**Correctness oracle:** the round-trip `writeDocx → runImport → compare`. The real
report re-imports to the **exact same block count** (1031 → 1031).

## Performance (real 8.9MB, 81-page report, Node)

import ~220ms · PDF ~1.2s (9.5MB, 81pp) · DOCX ~0.4s (9.1MB) · docx re-import 1031→1031 blocks.

## Saving from an embedder (route exports to your own pipeline)

An embedder who wants a **Save** button that ships the file to their own backend
has two entry points on the `WordCanvas` package API. Both reuse the in-worker
pipeline above (no extra bundle, no `installMeasureHost()` dance).

`exportDocx({ tracked })` says what becomes of suggestions: `"reject"` (the default) gives
the original without them, `"accept"` the text with all of them, and `"keep"` writes them
and the comments as Word's own. The toolbar's DOCX button keeps them in what it
downloads; what `onSave` gets is up to `saveTracked`. A few can't be written:
in generated tables of contents, in a page number or another field, in paragraphs with content controls
other than form fields, and some to tables, breaks and links. Such changes are saved as accepted. The export's `warnings`
say so, which `onSave` receives. A PDF shows the original:

- **`exportDocx()` / `exportPdf()`** on the instance (and its `EditorHandle`) each
  resolve to a `Blob`. Wire your own button and `POST` the result anywhere. These
  work even when the ribbon is hidden (`view.toolbar: false` / `readonly`).

  ```ts
  const ed = new WordCanvas({ container });
  saveBtn.onclick = async () => {
    const blob = await ed.exportDocx();
    await fetch("/api/documents", { method: "POST", body: blob });
  };
  ```

- **`exportText("html" | "md" | "txt")`** (also File ▸ Export ▸ More) resolves to a `Blob` with the text as it is without
  suggestions. All three have the numbers of lists and put footnotes and endnotes at the end; none has headers, footers or
  page breaks. The web page is one file: CSS, pictures as `data:` addresses and equations as MathML are in it, and it asks
  for nothing. Markdown is CommonMark with tables, `[^1]` notes and `$…$`; underline, sub- and superscript are HTML tags in
  it, merged cells become empty ones, and of a picture only its description is written, because Markdown can only point at
  files. Plain text has tabs between cells and a byte order mark. Text boxes are written where they are anchored, and other
  shapes, charts and custom blocks are left out. The download from the menu doesn't go to `onSave`.

- **`print()`** (also File ▸ Print and Ctrl+P, in read-only mode too) makes the PDF and opens the browser's
  print dialog on it, in a hidden frame. Firefox and Safari don't allow that, so there the PDF opens in a new
  tab: call `print()` straight from a click, or the browser blocks the tab. A Content-Security-Policy needs
  `frame-src blob:` for the frame; without it the tab is used. `view.print: false` removes the button and the
  shortcut.

- **Outdated contents.** If a heading or caption has changed since the table of contents or a list of captions was
  updated, the editor's own PDF and Print buttons ask first: "Update" or "Leave as it is". Somebody who can only read gets
  a note instead. It asks once for each state. In a list that came with a .docx only what has changed since counts, because
  such a list may differ from the headings on purpose. `exportPdf()` and `print()` don't ask.

- **`onSave`** constructor option. When set, the toolbar's **Export (PDF / DOCX)**
  buttons hand the produced file to your callback (`SaveEvent`: `blob`, raw
  `bytes`, `format`, export `warnings`) instead of triggering a browser download.
  Return a promise to keep the UI responsive while you upload. The file is without comments
  and suggestions unless you set `saveTracked: "keep"`.

  ```ts
  new WordCanvas({
    container,
    onSave: async ({ blob, format }) => {
      await fetch(`/api/documents?format=${format}`, { method: "POST", body: blob });
    },
  });
  ```

Both sit on top of `exportDocument(doc, format)`; `getDocument()` (the raw model
snapshot) and the headless `@forevka/wordcanvas/export` `runExport()` remain
available for fully custom flows.

To **hide the built-in buttons** entirely (an embedder driving export from its own
UI), set `view.exportPdf: false` and/or `view.exportDocx: false` — the Export group
disappears when both are off, while `exportDocx()` / `exportPdf()` / `exportText()` keep
working. `view.exportText` shows or hides "More" on its own.

### What a PDF says about itself

The title, author, subject and keywords are those of the Word file the document came from (`docProps/core.xml`). Without a
title there, it is the first paragraph with the Title style, or else the first heading, and viewers show it in place of
the file's name. The language is the one most of the text is in. Headings are the outline, links and the entries of a table
of contents can be clicked, and text is written in reading order, so it can be selected and copied. The PDF has no
structure tags (it is not PDF/UA).

## Bundling

The export worker is an **ES-format** worker (`vite.config.ts` `worker.format`)
so it can code-split the shared engine. pdfkit wants Node builtins, polyfilled for
the **production browser build only** (`nodePolyfills`, `command === "build"`) —
never on Node (a faked global `Buffer` breaks pdfkit). `font: false` on the
`PDFDocument` skips pdfkit's eager `Helvetica.afm` `fs` read, the one remaining
Node-only dependency, so the browser worker never touches `fs`.

## Lossy / known limitations

- **CJK & complex scripts**: only Latin fonts are bundled, so CJK renders as tofu
  in the PDF (same east-asian-fonts gap as the importer; real reports are Latin).
- **Pagination parity**: editor, browser export, and Node export paginate
  identically — they share `charStyleToFont` + baked line heights over the same
  bundled fonts (see `FONTS.md`). Not byte-identical: the browser and Node PDF
  *bytes* still differ slightly (pdfkit timestamp + zlib implementation), but the
  layout/page count is the same.
- **Symbol/decorative fonts** (e.g. Symbol, Wingdings) fall back → `font-substituted`. In a PDF the common characters
  of Symbol, Wingdings and Wingdings 2 are drawn as those of Unicode that look like them (`fonts/symbolFonts.ts`).
- **Characters that a font lacks** come from its stand-ins, in the order of `standInsFor` in `fonts/clones.ts`. The canvas gets
  the same list, so lines break alike. What no font has is drawn as □ → `character-missing`, whose `detail` lists the characters.
- **Pictures in a PDF** are PNGs and JPEGs. In the browser, others that it can show (GIF, WebP, AVIF, BMP) are made into
  those first, a moving one as its first picture. Node has nothing that reads them. A picture that can't be drawn is a box
  → `image-format-unsupported`; one whose bytes aren't there → `image-unresolved`. The editor says so before the file is saved or printed.
- **Letter spacing of joined letters** (Arabic) and of letters with marks: the letters are not moved apart; the text is
  stretched to the width that the spacing gives it.
- **Watermarks** are written as Word's own, into every header (one is added where there is none), so "Remove Watermark"
  in Word finds them. A header that says the same as the previous section's is left out, which Word reads as linked to it.
- **Browser PDF runtime** is verified end-to-end via Playwright (loads the editor,
  exports, checks page count & image colorspaces); the Node path is fully
  test-covered. DOCX is pure-JS and identical in both.

### One page

`exportPage(doc, page, { images })` gives one page as a PDF of its own, looking as it does in the whole one. The
layout stops after that page (`LayoutOptions.upTo`), so "of N" can say "…", and only the pictures on the page are asked
for. The server draws its pictures of pages from it (`backend/src/isolate/picture.ts`).
