# canvas-word — .docx Import Design

A TypeScript docx importer running in a Web Worker. No Rust/WASM: docx import is data-dense
and compute-light, so marshaling a large object graph across the WASM boundary would eat any
parsing win, and the hard part (OOXML semantics → our model) iterates fastest in TS next to
`shared/src/model/document.ts`. The worker keeps import perceptually free regardless of
duration; opening a 70-page document is dominated by our own cold layout pass, not XML
parsing.

`DOMParser` is unavailable in Web Workers (window-only DOM API), so we use a pure-JS XML
parser. That also keeps the importer DOM-free and runnable under vitest in Node with zero
browser setup.

## Dependencies

- **`fflate`** — zip inflation (tiny, zero-dep, fast).
- **`txml`** — XML → ordered node tree (`{tagName, attributes, children}`), ~5KB, fast.
  Order preservation is non-negotiable for `document.xml` (run order *is* the text). Avoid
  `fast-xml-parser`'s default mode — it groups children by tag name and destroys ordering;
  its `preserveOrder` mode works but produces a clumsier shape.

## Module structure

```
frontend/src/import/docx/
  importDocx.ts       ← main-thread API (the only file the app imports)
  worker.ts           ← worker entry: message protocol only, no logic
  pipeline.ts         ← orchestrates the stages below (pure, no worker refs)
  zip.ts              ← fflate wrapper: bytes → Map<partName, Uint8Array>
  xml.ts              ← txml helpers: parse, el(), attr(), children(), w: namespace
  contentTypes.ts     ← [Content_Types].xml → main part lookup
  relationships.ts    ← *.rels → Map<rId, {type, target}>
  styles.ts           ← styles.xml → StyleResolver (cascade, memoized)
  theme.ts            ← theme1.xml → {majorFont, minorFont, colorScheme}
  units.ts            ← twips/half-pt/EMU/ST_LineRule → px conversions
  documentParser.ts   ← document.xml body walk → IR (intermediate rep)
  mapToModel.ts       ← IR + resolved styles → canvas-word Document
  media.ts            ← image parts → Blob URLs + intrinsic sizes
  types.ts            ← IR types, ImportWarning, ImportResult
```

Everything except `importDocx.ts`/`worker.ts` is pure functions over `Uint8Array`/parsed
XML — testable headless, same philosophy as the command layer.

## Tracked changes that couldn't be kept

With `tracked`, a warning `changes-accepted` says how many were accepted instead, and where: `count`, `places`
(`[{ place: "text-box", count: 3 }]`) and a `message` for people, which says only what happened. The file itself still
has them until somebody saves over it: the editor adds that for a file that was chosen in its toolbar, and a host says
what is true for it. The editor shows the message until it is closed, and the host of whoever opened the file gets all
warnings with the event `imported`. When none could be read (`whole-file`), this warning stands for `tracked-changes`
and `comments` too.

## Main-thread API

```ts
// importDocx.ts
export interface ImportResult {
  doc: Document;              // our model — pure data, structured-clone-safe by design
  warnings: ImportWarning[];  // every lossy decision, surfaced not swallowed
  mediaUrls: string[];        // blob: URLs to revoke when the doc is discarded
}

export async function importDocx(
  file: File | ArrayBuffer,
  opts?: { onProgress?: (phase: ImportPhase, pct: number) => void },
): Promise<ImportResult>;
```

- Worker created Vite-natively: `new Worker(new URL("./worker.ts", import.meta.url), { type:
  "module" })` — no build config needed.
- The file's `ArrayBuffer` is **transferred** (zero-copy), not cloned.
- Lazy singleton worker, terminated after ~30s idle. Concurrent imports queue (rare; not
  worth a pool).
- `URL.createObjectURL` is available in workers and the URLs are valid on the main thread
  (same origin), so images become blob URLs worker-side and arrive in `ImageBlock.src` as
  plain strings. Caller revokes via `mediaUrls` on document close.

### Worker protocol

```ts
type ToWorker   = { id: number; buf: ArrayBuffer };                        // transferred
type FromWorker =
  | { id: number; type: "progress"; phase: ImportPhase; pct: number }
  | { id: number; type: "done"; result: ImportResult }                     // structured clone
  | { id: number; type: "error"; code: ImportErrorCode; message: string };

type ImportErrorCode = "NOT_ZIP" | "ENCRYPTED" | "NO_DOCUMENT_PART" | "MALFORMED_XML" | "TOO_LARGE";
```

`ENCRYPTED` detection: a password-protected docx is an OLE compound file, not a zip — sniff
the `D0 CF 11 E0` magic and report "password-protected files not supported" instead of
"invalid zip".

`TOO_LARGE`: a few kilobytes can unpack to gigabytes, so `zip.ts` counts what comes out of the zip, whatever the zip says
about its sizes: at most 1.5 GB in all, 500 MB for one part, and 50,000 parts. Elements need far more memory than text, so
before XML is parsed `heapFor` in `xml.ts` guesses what it will take, and at most 2 GB are allowed. `limits` in the
options of `runImport` sets other limits; the server does. Pictures of more than 268 million pixels are left out, with the
warning `media-too-large` (`media/imageSize.ts`).

## Pipeline stages

```
buf ─► unzip ─► contentTypes ─► rels ─► styles+theme ─► parse document.xml ─► IR
                                                              │
        media parts ─► Blob URLs ◄────── drawing rIds ────────┘
                                                              ▼
                                              mapToModel ─► Document + warnings
```

1. **Unzip** (`fflate.unzipSync` — sync is correct in a worker). Skip inflating
   `word/media/*` until referenced — wrap entries lazily.
2. **Locate parts**: `[Content_Types].xml` → main document part (don't hardcode
   `word/document.xml`); `word/_rels/document.xml.rels` → styles, numbering, theme,
   headers/footers, images.
3. **StyleResolver** — where docx fidelity lives or dies:

   ```ts
   resolveRun(pStyleId, rStyleId, directRpr): CharStyle
   resolvePara(pStyleId, directPpr): ParaStyle
   ```

   Resolution order per spec, simplified to what our model can express: `docDefaults` →
   paragraph-style `basedOn` chain (root-first) → character-style chain → direct formatting.
   Toggle properties (bold/italic) use **XOR semantics** across style layers — the #1 source
   of "everything is bold" bugs, so get it right. Theme indirections resolve here: `w:rFonts
   w:asciiTheme="minorHAnsi"` → theme minor latin font; `w:themeColor` → color-scheme hex.
   Memoize by `(pStyleId, rStyleId)` — 70 pages reuse a handful of styles.
4. **Body walk** (`documentParser.ts`), recursive over body children:
   - `w:p` → paragraph IR: `pPr` (style ref, `jc`, `spacing`, `ind`, numbering ref) + inline
     walk: `w:r` (rPr + `w:t`/`w:tab`/`w:br`/`w:drawing`), `w:hyperlink` (unwrap, apply
     `Hyperlink` char style), `w:fldSimple`/field codes (take cached result text), `w:sdt`
     inline (mapped to a first-class content control — `sdtPr` captured into a shared sdt
     registry, see below), `w:bookmarkStart/End` (recorded as character-range bookmarks)
   - `w:tbl` → rows → `w:tc` → nested block walk (cells hold paragraphs — matches
     `TableCell.blocks: Block[]`); `gridSpan` → `TableCell.colSpan` and `vMerge` →
     `TableCell.rowSpan` (the span-aware table grid holds both)
   - `w:sdt` block-level → unwrap to its content (block-level content controls aren't
     modelled; a warning is emitted)
   - body-level `w:sectPr` → page size/margins/header-footer refs
5. **Media**: `w:drawing` → `a:blip r:embed` rId → media part → `Blob` → object URL. Size
   from `wp:extent` (EMUs); if absent, `createImageBitmap` (worker-available) for intrinsic
   size.
6. **mapToModel**: IR → our `Document`. Fresh ids with an import-distinct prefix (`i0`,
   `i1`… — `freshBlockId` in commands.ts uses `n…`, `sampleDoc` uses `b…`; no collisions).
   Run normalization (merge adjacent equal-styled runs), the same invariant the ops
   maintain, applied once at the end. `revision: 0` everywhere.

## Unit conversions (`units.ts`, all pure, all unit-tested)

| OOXML unit | Used for | → px (96dpi) |
|---|---|---|
| twips (1/20 pt) | margins, indents, spacing | `tw / 15` |
| half-points | font size (`w:sz`) | `hp * 2 / 3` |
| EMU (914400/inch) | image extents | `emu / 9525` |
| `w:line` @ `lineRule="auto"` | line height | multiplier = `line / 240` |
| `w:line` @ `exact`/`atLeast` | line height | twips → px, kept as fixed spacing (`ParaStyle.lineRule` + `lineHeightPx`) |

> For an element-by-element inventory of what the pipeline covers vs drops, see
> [OOXML_COVERAGE.md](OOXML_COVERAGE.md) — the tree that this table's policies summarize.

## Lossy mappings — explicit decisions, all emitting `ImportWarning`

The model can't hold everything in a rich docx. Each gap gets a deliberate policy, never a
silent drop:

| docx feature | Model gap | Policy (phase 1) |
|---|---|---|
| Headers/footers (rich) | `SectionProps.header?: Block[]` — full block stories with `{page}`/`{pages}` tokens in run text | Default variant mapped as a block story (own rels for images); `PAGE`/`NUMPAGES` fields → `{page}`/`{pages}` tokens. All other fields stay fields, with their last result where we don't work them out; one that spans paragraphs, or has a picture or a line break in it, becomes text. First/even variants ignored with warning |
| Images and shapes in a line of text (`wp:inline`) | `ImageBlock`, `ShapeBlock` | A block of their own, so the paragraph becomes several. `carried["w:r"]` of each says that it was one with the block before or after it, and export writes them as one paragraph again while they are still side by side and look alike |
| Images in table cells | — | Faithful: `TableCell.blocks: Block[]` holds images and nested tables |
| Floating images (`wp:anchor`) | `ImageBlock.wrap` | Square/tight wrap → `wrap: "square"` float with `positionH` alignment; overlap/top-and-bottom wraps demote to block flow with warning |
| Linked (external) images | — | http(s) targets pass through by URL; `file:` targets skipped with warning |
| Numbering/lists | — | Faithful: `numbering.xml` → `Document.lists` (`ListDefinition`) + `ParaStyle.list`; markers render paint-only. Level indent is de-duplicated against the paragraph indent (engine adds them); bullet glyphs normalized from Symbol/Wingdings code points |
| Hyperlinks | `CharStyle.link` | Faithful: external `r:id` → URL (via the part's rels), `w:anchor` → `#bookmark`; warns if a target rel is missing |
| Highlight | `CharStyle.highlightColor` | Faithful: 16 named colors → hex |
| Super/subscript | `CharStyle.verticalAlign` | Faithful: `w:vertAlign` → `"super"`/`"sub"` |
| Footnotes | `Document.footnotes` + `CharStyle.footnoteRef` | Faithful: `footnotes.xml` bodies (own rels) keyed `fn<id>`; ref runs numbered sequentially in document order; separator/continuation pseudo-notes skipped; tables-in-notes dropped (warning) |
| `w:keepLines` | `ParaStyle.keepLinesTogether` | Faithful |
| Newspaper columns | `SectionProps.columns` / `SectionPatch.columns` | Faithful: `w:cols` (count > 1) with px gap (0.5in default), per section |
| Page-number restart | `SectionProps.pageNumberStart` / `SectionPatch` | Faithful: `w:pgNumType/@w:start`, per section |
| Page-number format | `SectionProps.pageNumberFormat` / `SectionPatch` | `w:pgNumType/@w:fmt` for roman numbers and letters, per section; a `PAGE` field with a format of its own keeps that. Other formats are carried and shown as 1, 2, 3 |
| Pictures of kinds that browsers can't show (EMF, WMF, TIFF, JPEG XR) | — | An `ImageBlock` like any other, with the bytes as they were, which export writes back. The page and the PDF have a labelled box in its place |
| Embedded objects of other programs (`w:object`: MathType, Excel, …) | — | A formula run whose `object` has its size, and the id of the entry in `Document.sdts` that holds the original, which export writes back. The page and the PDF have a labelled box (`embedded-kept`). Linked ones, and those beyond 2 MB in total, are only their picture (`embedded-skipped`). Addresses of pictures, links and fields in the XML around it that lead out of the document are removed (`embedded-address-removed`) |
| Charts, SmartArt | — | A labelled box of the same size (`CustomBlock` of type `docx:object`) with the original inside, which export writes back |
| Properties, custom XML and settings the model doesn't know | `carried`, `Document.parts` | Kept as they were and written back; see 📦 in [OOXML_COVERAGE.md](./OOXML_COVERAGE.md) and [FIDELITY.md](./FIDELITY.md) |
| Header/footer variants | `SectionProps.headerFirst/headerEven/footerFirst/footerEven` | Faithful: `first` gated by `w:titlePg`, `even` by settings `w:evenAndOddHeaders` |
| Watermarks | `Document.watermark` | Word's text and picture watermarks, found in the headers by name (`PowerPlusWaterMarkObject…`, `WordPictureWatermark…`), or unnamed but centred on the margins behind the text. They are taken out of the header. The document has one: when sections differ or some have none, that of the last section with one is used everywhere (`watermark-everywhere` warning) |
| Column breaks | `ParaStyle.columnBreakBefore` | Faithful: `w:br type="column"` |
| `w:br`, `w:cr` (line break) | `"\v"` in the text of a run | Faithful, but for `w:clear`. Beside an image, which is a block here, the break is the end of the block |
| `w:tab` / `w:tabs` | `ParaStyle.tabStops` | Faithful: `\t` preserved (laid out at stops); `w:tabs` → per-stop posPx/align/leader (clear/bar skipped) |
| `gridSpan` | — | Faithful: maps to `TableCell.colSpan` (and `w:tblGrid` → `colFractions`) |
| Table borders | `TableCell.borders` | Faithful: cascade table style → `w:tblBorders` → `w:tcBorders` collapsed per-edge (inside/outside selection; first-definition-wins, `nil` suppresses). A table without lines has none in print and in saved files; the screen marks its cells dotted |
| Table/cell shading | `TableCell.shading` | Faithful: `w:shd[@w:fill]` (cell over table over style); pattern shading approximated by its color |
| `vMerge` | `TableCell.rowSpan` | Faithful: continuation cells dropped, the restart cell's `rowSpan` bumped (HTML semantics); `colFractions` always emitted so the layout keeps the column count |
| Explicit page breaks (`w:br type="page"`, `w:pageBreakBefore`) | — | Faithful: map to `ParaStyle.pageBreakBefore` (inline breaks split the paragraph; the follower carries the break) |
| Multiple sections | `ParaStyle.sectionBreak` (`SectionPatch`) | Every section becomes a `sectionBreak` on the paragraph that ends it, with how it starts (`w:type` belongs to the section it is in, not to the next one), its page size, margins, columns, borders, line numbers, page numbers, headers and footers. What it leaves out is Word's default, except headers and footers, which are those of the section before; where a different first page or different even pages are asked for and the file has no header for them, they have none. `nextColumn` is laid out as a next page and written back. An empty paragraph that only holds the break in front of a continuous section is left out, for Word gives it no room; the paragraph before it ends the section then. |
| Inline content controls (`w:sdt`) | `CharStyle.sdtId` + `Document.sdts` | Faithful: `sdtPr` mirrored losslessly (alias, tag, type, list items, date format, checkbox state, locks, placeholder flag); contiguous runs share an `sdtId`. Block-level `w:sdt` still unwraps to its content (warning) |
| Bookmarks (`w:bookmarkStart/End`) | `Document.bookmarks` | Faithful: name → character range (body, cell, or band); zero-width anchors kept (`start === end`). Powers TOC/cross-reference targets and the Bookmarks panel |
| Hidden text (`w:vanish`) | `CharStyle.hidden` | Faithful: preserved through round-trips but never laid out or painted (matches Word's bookmark-anchor paragraphs that generated reports hide) |

This table doubles as the **model-evolution backlog**: when the model later gains lists or
rich headers, the importer seam already collects the data (the IR keeps it; only
`mapToModel` discards).

## Testing

- All stages are DOM-free → plain **vitest in Node**. Fixtures: a handful of small real
  `.docx` files in `frontend/src/import/docx/__fixtures__/` (Word-generated, covering styles
  cascade, tables, images, sdt, headers).
- Unit level: `units.test.ts` (pure math), `styles.test.ts` (cascade + toggle-XOR against
  minimal `styles.xml` snippets), `relationships.test.ts`.
- Golden level: fixture → full pipeline → snapshot of the resulting `Document` JSON +
  warnings list.
- Perf probe: extend the existing `?stress=` pattern — a `?docx=` URL param in `main.ts`
  that imports a file and logs phase timings, confirming on a real 70-pager that parse ≪
  layout.

## Build order

1. ✅ **Skeleton + happy path** — zip → document.xml → paragraphs/runs, worker wiring,
   `?docx=` dev hook + 📂 toolbar button. Tables, sectPr, hyperlink/field unwrapping, hidden
   text (`w:vanish`) landed here too. 8.9 MB real report: ~160ms.
2. ✅ **StyleResolver + theme** — docDefaults, `basedOn` chains (cycle-guarded), toggle-XOR
   (§17.7.3), `w:default` paragraph style, theme fonts (`asciiTheme`) and colors
   (`themeColor`), memoized per (pStyle, rStyle). Parts located via real relationship parsing
   (`relationships.ts`), conventional names as fallback.
3. ✅ **Images + headers/footers** — DrawingML (`wp:inline`/`wp:anchor` via
   `mc:AlternateContent` unwrapping — how Word actually ships drawings) and legacy VML
   (`w:pict`); media parts → Blob URLs created lazily (media zip entries aren't inflated
   unless referenced); external (`TargetMode="External"`) rels kept — linked http(s) images
   pass through by URL. Header/footer parts → `Block[]` stories with their own rels;
   complex/simple `PAGE`/`NUMPAGES` fields → `{page}`/`{pages}` tokens (header/footer only —
   body fields keep their cached result text). A field that Word doesn't have, such as a citation
   of Zotero (`ADDIN …`), stays a field everywhere: its runs carry `CharStyle.fieldId`, and if it
   takes several paragraphs, their blocks `Block.fieldId` as well. The saved field goes from its first
   to its last text, with what somebody wrote between, which the program it belongs to replaces.
4. ✅ **Numbering, hyperlinks, highlight, super/subscript** — `numbering.xml` →
   `Document.lists` + `ParaStyle.list` (real list model, paint-only markers, indent
   de-duplication, Symbol/Wingdings bullet normalization); external/anchor hyperlinks →
   `CharStyle.link` (resolved through each part's rels); `w:highlight` → `highlightColor`;
   `w:vertAlign` → `verticalAlign`.
5. ✅ **Footnotes, keepLines, columns, page-number restart, table borders & shading** —
   `footnotes.xml` → `Document.footnotes` + `footnoteRef`; `w:keepLines` →
   `keepLinesTogether`; `w:cols` → `SectionProps.columns`; `w:pgNumType` → `pageNumberStart`, `pageNumberFormat`;
   table border/shading cascade → `TableCell.borders`/`shading`.
6. ✅ **Content controls, bookmarks, vertical cell merge** — inline `w:sdt` →
   `CharStyle.sdtId` + `Document.sdts` (full `sdtPr`); `w:bookmarkStart/End` →
   `Document.bookmarks` (character ranges); `vMerge` → `TableCell.rowSpan` on the span-aware
   grid.

Still on the backlog: table-style *conditional* formatting (firstRow/banding via
`w:tblStylePr`), per-section header/footer **bands** on geometry-preserving flowed section
breaks, east-asian/complex-script fonts, OMML math, a warnings-summary UI toast.
