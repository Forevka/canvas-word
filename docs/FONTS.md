# Fonts: why we render & embed metric clones (not system fonts)

**If you touch anything font-related, read this first.**

## TL;DR

The editor and both exporters (PDF, DOCX) render, measure, and embed a fixed set of
bundled, freely-redistributable metric-clone fonts in place of the proprietary
Windows/Office originals:

| Original (model keeps this name) | Clone we actually use | License |
|---|---|---|
| Calibri | Carlito | OFL |
| Cambria | Caladea | OFL |
| Georgia | Gelasio | OFL |
| Arial / Helvetica / Verdana / Tahoma / Segoe UI / Trebuchet MS | Arimo | Apache-2.0 |
| Times New Roman / Times / Garamond | **Times New Roman (genuine)** | ⚠ proprietary (Microsoft) |
| Courier New / Consolas / Monaco | Cousine | Apache-2.0 |
| (anything unmapped) | Arimo (fallback) | — |

> **Times New Roman is the real Microsoft font**, bundled at the project owner's request
> in place of the OFL "Tinos" clone (`frontend/src/export/shared/fonts/TimesNewRoman-*.ttf`,
> from <https://github.com/misuchiru03/font-times-new-roman>). Unlike the other faces it is
> **not** freely redistributable — see `fonts/LICENSES.md`. To restore a fully-redistributable
> build, swap it back for Tinos (Apache-2.0).

Single source of truth: **`frontend/src/fonts/clones.ts`** (`CLONE_OF`, `FONT_FILES`,
`TOOLBAR_FONTS`). Font files + licenses: `frontend/src/export/shared/fonts/`.

## Why

1. **Deterministic, cross-platform layout.** This editor is *page-accurate*: on-screen
   pagination must reproduce in the browser **and** on a Node backend (server-side export).
   System fonts like Calibri exist only on Windows/Office machines — unusable server-side, and
   their metrics vary across browsers/OSes. Bundled fonts make layout reproducible everywhere.

2. **Legal redistribution.** We can't ship Microsoft's fonts. Carlito/Caladea/Gelasio (OFL) and
   Arimo/Tinos/Cousine (Apache-2.0) are freely redistributable and **metric-compatible** (same
   advance widths and line metrics) with Calibri/Cambria/Georgia/Arial/Times New Roman/Courier New.

3. **Measurement must equal embedding.** The PDF exporter measures with the same font it embeds
   (both via fontkit), so painted glyphs land where the layout engine broke the lines. Measuring
   with a system font but embedding a clone would desync text positions.

## How it's wired (the model never changes — only rendering does)

The document model keeps the **original** family name (`"Calibri, serif"`). Substitution happens
only at render/measure/embed time:

- **`frontend/src/layout/metrics.ts` → `charStyleToFont`** maps the family to its clone, so every
  canvas font string the engine builds uses the clone. The one place editor measurement & painting
  pick up the clone.
- **`frontend/src/fonts/naturalHeights.ts`** says how high a line of the named font is (see below).
  `fontMetrics` in `layout/metrics.ts`, with the per-clone ratios of `CLONE_METRICS`, is only used for
  the letters of equations and watermarks.
- **`frontend/src/export/shared/editorFonts.ts` → `loadEditorFonts`** loads the clone TTFs as
  `FontFace`s (under their clone names) on the main thread **before the first layout** (`main.ts`).
- **`frontend/src/export/shared/measureHost.ts` + `fontkitContext.ts`** measure with fontkit over
  the same clones — in the export worker and on Node.
- **`frontend/src/export/shared/fontRegistry.ts` + `pdf/renderPdf.ts`** embed the clone faces into
  the PDF (pdfkit, subset-embedded).
- **DOCX (`frontend/src/export/docx/…`)** writes the **original** family name (`w:rFonts w:ascii`),
  so a `.docx` reopened in Word uses the real Calibri. The clone is a rendering/measuring concern,
  never stored in the document.

## Toolbar labelling

The font dropdown shows **"Original (Clone)"** — e.g. `Calibri (Carlito)` — so a user sees the
on-screen text is a metric-compatible substitute. Defined in `TOOLBAR_FONTS`
(`frontend/src/fonts/clones.ts`). The selected *value* is still the original family (stored in the model).

## Pagination parity: editor === browser export === Node export

The editor measures through the browser's **2D canvas**; the exporters through **fontkit** (pure JS,
runs on Node with no DOM). The two halves stay in lock-step so a document paginates identically:

- **Widths / line breaking** — canvas and fontkit, over the *same* clone files, agree to sub-pixel
  (`"The quick brown fox"` measures 134.63 in both), so line breaks match with no extra work.
- **Line heights** — come from one table, `frontend/src/fonts/naturalHeights.ts`, and never from the
  canvas or from fontkit, which report slightly different numbers for the same font. It says how high
  **Word** makes a line of the font that the document **names**: Verdana is drawn with Arimo here, but
  its lines are as high as Verdana's. The engine (`textExtent`, `lineBoxOf` in `layout/engine.ts`)
  applies the line spacing to that as Word does. A font that isn't in the table is as high as Calibri,
  which Word takes for most fonts it doesn't have. To add one: usWinAscent + what hhea's lineGap leaves
  over, and usWinDescent, over unitsPerEm (the typo numbers if the font has USE_TYPO_METRICS); East
  Asian fonts are 1.3 times as high. `lineHeight.test.ts` holds the numbers measured in Word.

Verified on the 8.9 MB sample report: **editor = browser export = Node export = 80 pages.** If you
change `naturalHeights.ts` or `charStyleToFont`, re-verify this parity (lay the same doc out in the editor
and via `runExport`, compare page counts) — they must stay equal. See `EXPORT.md`.

## Custom fonts (embedder-supplied, at runtime)

Embedders add their own fonts via the `fonts` constructor option without touching the bundle:

```ts
new WordCanvas({
  fonts: {
    disableBuiltin: ["Calibri"],          // hide built-ins from the TOOLBAR only
    fonts: [{
      family: "Inter",                     // model + toolbar + render name
      faces: { regular: "https://…/Inter-Regular.ttf", bold: "https://…/Inter-Bold.ttf" },
      sizing: { ascent: 0.95, descent: 0.24 },   // REQUIRED — how high its lines are, see naturalHeights.ts
    }],
  },
})
```

How it threads through (mirrors the clone path, so parity holds):

- **`frontend/src/fonts/customRegistry.ts`** is a global, additive overlay. The `clones.ts` resolvers
  consult it: `cloneFamilyFor` returns a custom family **as itself** (`substituted: false`, no Arimo
  fallback — it shadows a built-in of the same name), and `naturalHeight` and `metricsFor` return the
  caller's `sizing` instead of their own numbers. So a custom family renders/measures/embeds as itself with its supplied
  vertical metrics — the knob that keeps editor and both exporters paginating identically. **`sizing`
  is required for exactly this reason.**
- **Editor:** `editorFonts.ts` loads each face as a `FontFace` under the custom family name (missing
  bold/italic reuse the regular bytes — matching export).
- **Export:** the main thread fetches face bytes and passes them in the worker message
  (`ToExportWorker.fonts`); `runExport` calls `registerCustomFonts` + `registerCustomFontBytes` before
  layout; `resolveFont` keys custom faces by a synthetic `__custom__<family>-<Style>.ttf` name (both the
  fontkit-registry key and the pdfkit registration key). DOCX writes the custom family name verbatim
  (`w:rFonts w:ascii`).
- **Backend:** `backend/src/export/fontCache.ts` fetches + disk-caches faces by URL hash; `serverExport`
  reads the doc's saved config (`ChangeStore.getFontsConfig`, set at `POST /docs` time) or, for
  `/render.pdf`, a `fonts` multipart part.

Constraints (documented behavior, not bugs):

- **TTF/OTF only** — WOFF and WOFF2 are compressed SFNT wrappers (zlib / Brotli), but the export pipeline
  feeds the SAME raw bytes to fontkit (measure widths) and to pdfkit (subset-embed), both needing an
  uncompressed TTF/OTF. `.woff` and `.woff2` are rejected at registration with a warning — convert first.
- **Missing bold/italic/boldItalic → regular** in BOTH editor and export (deterministic parity over
  faux-synthesis).
- The custom-font registry is **per-instance**: each `WordCanvas` mount and each export job owns its own
  `CustomFontRegistry`, asserted active for the duration of every (synchronous) layout/paint span and
  threaded onto the export call — so two instances with different fonts (even the same family name with
  different faces/sizing) don't clobber each other, and a later export can't inherit an earlier one's
  fonts. Within a single registry, redefining one family with different faces/sizing warns and takes the
  latest. (Browser `FontFace` registration via `document.fonts` stays document-global, but is keyed by
  family+source so concurrent loads are harmless.)
- Font hosts must allow **CORS** (editor `FontFace.load` + main-thread fetch). A URL that fails to load
  warns and falls back to a clone rather than hard-failing.

## Adding or changing a *bundled* font

1. Drop the four faces (`Family-Regular/Bold/Italic/BoldItalic.ttf`) into
   `frontend/src/export/shared/fonts/`. **Only ship OFL/Apache (or otherwise redistributable) fonts**
   and add them to `fonts/LICENSES.md`.
2. Update `CLONE_FAMILIES`, `CLONE_OF`, and `TOOLBAR_FONTS` in `frontend/src/fonts/clones.ts`.
   `FONT_FILES` derives automatically; the editor loader, fontkit measure host, and pdfkit embedder all
   read from there.
3. Run the export tests (`npx vitest run src/export/`, from `frontend/`) — the measure-host test asserts
   fontkit widths match pdfkit's embedded-font widths.
4. Run `frontend/scripts/build-symbol-font.py` if one of the stand-ins changed (`standInsFor` in
   `clones.ts`). It makes `DejaVuSymbols`, which has the symbols that the others lack.
