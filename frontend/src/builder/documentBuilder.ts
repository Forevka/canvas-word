// Root of the fluent document-builder API. Composes the shared block-scope
// surface (body content, via StoryBuilder) with document-level concerns:
// page setup, header/footer bands, named-style registration, and build().
//
// The builder is a thin layer that mints plain model data — the same
// Document the editor, exporter, and collaboration layer consume. There is
// deliberately no hidden state: build() returns a deep clone, and the builder
// stays usable afterwards (rebuild-on-data-change just calls the author's
// function again with fresh data).

import type { BandContainer, Block, CitationOrder, CitationStyleId, Document, HeadingNumbering, LineNumbering, ListLevel, ListNumberFormat, NamedStyle, PageNumFmt, SectionBreakType, SectionPatch, SectionProps, Source, Stylesheet, TableStyle, TextWatermark, TocOptions, TocSwitches } from "@cw/shared";
import { BAND_CONTAINERS, buildCaptionList, buildTocInstruction, bulletListDefinition, citedTags, cleanSource, defaultStylesheet, deriveCitations, everyBlock, generateTocIntoDoc, HEADING_LIST_ID, keepTocBreaks, makeTag, multilevelListDefinition, newBibliography, numberListDefinition, paragraphsOf, parseSources, plainText, resolveReferences, sourcesOf, styleById, withNumberedHeadings, WORD_COMPAT } from "@cw/shared";
import { PLAIN_WATERMARK } from "../layout/watermark";
import { BuilderContext, type BuilderWarning } from "./blockFactory";
import { StoryBuilder } from "./storyBuilder";
import type { TableStylePreset } from "./tableStyles";
import { prepareTemplate } from "./template";
import { bytesToDataUrl } from "./media";
import { PAGE_SIZES, type PageSize, type PageSizeName } from "./units";

/** A watermark: text (as Word's "DRAFT" unless told otherwise: grey Calibri, diagonal,
 *  semi-transparent, as large as fits), or a picture (washed out unless `washout: false`). */
export type WatermarkOptions =
  | ({ text: string } & Partial<Omit<TextWatermark, "kind" | "text">>)
  | { src: string | { data: Uint8Array | ArrayBuffer; mime: string }; widthPx: number; heightPx: number; washout?: boolean; notOnFirst?: boolean };

export interface PageSetup {
  pageSize?: PageSizeName | PageSize;
  /** Swaps width/height of the effective page size when needed. */
  orientation?: "portrait" | "landscape";
  /** Per-side margins, px; omitted sides keep their current value. */
  margins?: Partial<SectionProps["marginPx"]>;
  /** Newspaper columns (gapPx defaults to 48 ≈ Word's 0.5in). */
  columns?: { count: number; gapPx?: number };
  headerDistancePx?: number;
  footerDistancePx?: number;
  pageNumberStart?: number;
  /** How the section's page numbers look. Default 1, 2, 3. */
  pageNumberFormat?: PageNumFmt;
  /** Line numbering in the margin (w:lnNumType) for the document section. */
  lineNumbering?: LineNumbering;
  /** How the final (body) section starts: "nextPage" (default), even/odd parity, or
   *  "continuous", right below the section before it. */
  breakType?: SectionBreakType;
}

export interface CreateOptions {
  pageSize?: PageSizeName | PageSize;
  margins?: Partial<SectionProps["marginPx"]>;
  /** Start from a custom stylesheet (default: the editor's default gallery). */
  stylesheet?: Stylesheet;
  /** Deterministic id namespace (tests); default is a random per-builder seed. */
  idSeed?: string;
}

export interface TemplateOptions {
  /** Keep the template's body content and append after it (default: the body
   *  is discarded — the template contributes styles, lists, page setup, bands). */
  keepBody?: boolean;
  idSeed?: string;
}

export interface BandOptions {
  /** Which page band variant: default (all pages), first page, or even pages. */
  variant?: "default" | "first" | "even";
}

/** The section that a break ends, as overrides of the document's. Geometry resolves like
 *  pageSetup; band callbacks compile to the section's own header/footer stories. */
export interface SectionBreakOptions {
  pageSize?: PageSizeName | PageSize;
  orientation?: "portrait" | "landscape";
  margins?: Partial<SectionProps["marginPx"]>;
  /** Newspaper columns; null = single column. */
  columns?: { count: number; gapPx?: number } | null;
  pageNumberStart?: number;
  /** How the section's page numbers look. Default 1, 2, 3. */
  pageNumberFormat?: PageNumFmt;
  /** How this section begins: "nextPage" (default); its first page forced onto an
   *  even/odd page number ("evenPage"/"oddPage", a blank filler page is inserted when
   *  the running parity is wrong); or "continuous", right below the section before it.
   *  The last section's is `pageSetup({ breakType })`. */
  breakType?: SectionBreakType;
  /** Line numbering in the margin (w:lnNumType) for the section. */
  lineNumbering?: LineNumbering;
  header?: (s: StoryBuilder) => void;
  footer?: (s: StoryBuilder) => void;
  headerFirst?: (s: StoryBuilder) => void;
  footerFirst?: (s: StoryBuilder) => void;
  headerEven?: (s: StoryBuilder) => void;
  footerEven?: (s: StoryBuilder) => void;
}

export interface CitationStyleOptions {
  /** How a numbered style numbers (default "cited"). "alphabet": Ukrainian sources first, then others
   *  in Cyrillic letters, then those in Latin ones. */
  order?: CitationOrder;
}

export interface BibliographyOptions {
  /** Also list the sources that nothing cites. */
  all?: boolean;
  /** Its text; false for none. Default: "References", "Works cited"…, as the style has it. */
  heading?: string | false;
}

/** How to build a custom list definition for .listDefinition(id, spec). */
export type ListDefinitionSpec =
  | { kind: "bullet"; char: string }
  | { kind: "number"; format: ListNumberFormat; suffix?: string }
  | { kind: "multilevel" }
  | { levels: ListLevel[] };

const DEFAULT_MARGIN = 96; // 1in @96dpi

function resolvePageSize(size: PageSizeName | PageSize): PageSize {
  return typeof size === "string" ? PAGE_SIZES[size] : size;
}

export class DocumentBuilder extends StoryBuilder {
  /** Start from a blank document (default stylesheet, US Letter, 1in margins). */
  static create(opts: CreateOptions = {}): DocumentBuilder {
    const size = resolvePageSize(opts.pageSize ?? "Letter");
    const doc: Document = {
      section: {
        pageWidthPx: size.pageWidthPx,
        pageHeightPx: size.pageHeightPx,
        marginPx: { top: DEFAULT_MARGIN, right: DEFAULT_MARGIN, bottom: DEFAULT_MARGIN, left: DEFAULT_MARGIN, ...opts.margins },
      },
      blocks: [],
      stylesheet: opts.stylesheet ?? defaultStylesheet(),
      compatSettings: WORD_COMPAT,
    };
    return new DocumentBuilder(new BuilderContext(doc, opts.idSeed));
  }

  /** Start from a .docx template: its stylesheet, list definitions, page setup,
   *  and header/footer bands carry over (body content is discarded unless
   *  keepBody). Import warnings surface on `builder.warnings`. */
  static async fromTemplate(docx: ArrayBuffer | Uint8Array, opts: TemplateOptions = {}): Promise<DocumentBuilder> {
    const { doc, warnings } = prepareTemplate(docx, opts.keepBody ?? false);
    const builder = new DocumentBuilder(new BuilderContext(doc, opts.idSeed));
    for (const w of warnings) builder.ctx.warn(w.code, w.message);
    return builder;
  }

  /** Set when .tableOfContents() ran — build() splices entries at the anchor. */
  private tocRequested = false;
  /** By `tocId`, the lists of captions to fill in at build(). */
  private readonly captionLists = new Map<string, TocOptions>();
  private tocOpts: TocOptions = {};

  private constructor(ctx: BuilderContext) {
    super(ctx, ctx.doc.blocks);
  }

  /** Lossy decisions made while building (unknown style ids, template import
   *  warnings, …) — surfaced, not swallowed. */
  get warnings(): readonly BuilderWarning[] {
    return this.ctx.warnings;
  }

  /** Compose a header band. Replaces the variant's existing story (including
   *  one carried over from the template). */
  header(build: (s: StoryBuilder) => void, opts: BandOptions = {}): this {
    return this.band("header", build, opts);
  }

  /** Compose a footer band. Same variant semantics as header(). */
  footer(build: (s: StoryBuilder) => void, opts: BandOptions = {}): this {
    return this.band("footer", build, opts);
  }

  private band(kind: "header" | "footer", build: (s: StoryBuilder) => void, opts: BandOptions): this {
    const variant = opts.variant ?? "default";
    const container: BandContainer =
      variant === "default" ? kind : (`${kind}${variant === "first" ? "First" : "Even"}` as BandContainer);
    this.ctx.doc.section[container] = this.compileBand(build);
    return this;
  }

  /** Build one band story from its callback; an empty story gets a placeholder
   *  paragraph. Shared by header()/footer() and sectionBreak()'s band options. */
  private compileBand(build: (s: StoryBuilder) => void): Block[] {
    const blocks: Block[] = [];
    build(new StoryBuilder(this.ctx, blocks));
    if (blocks.length === 0) blocks.push(this.ctx.paragraph([]));
    return blocks;
  }

  /** Merge page geometry onto the section (template values are the base). */
  pageSetup(setup: PageSetup): this {
    const section = this.ctx.doc.section;
    if (setup.pageSize !== undefined) {
      const size = resolvePageSize(setup.pageSize);
      section.pageWidthPx = size.pageWidthPx;
      section.pageHeightPx = size.pageHeightPx;
    }
    if (setup.orientation !== undefined) {
      const landscape = setup.orientation === "landscape";
      const [w, h] = [section.pageWidthPx, section.pageHeightPx];
      if (landscape !== w > h) {
        section.pageWidthPx = h;
        section.pageHeightPx = w;
      }
    }
    if (setup.margins !== undefined) section.marginPx = { ...section.marginPx, ...setup.margins };
    if (setup.columns !== undefined) section.columns = { count: setup.columns.count, gapPx: setup.columns.gapPx ?? 48 };
    if (setup.headerDistancePx !== undefined) section.headerDistancePx = setup.headerDistancePx;
    if (setup.footerDistancePx !== undefined) section.footerDistancePx = setup.footerDistancePx;
    if (setup.pageNumberStart !== undefined) section.pageNumberStart = setup.pageNumberStart;
    if (setup.pageNumberFormat !== undefined) section.pageNumberFormat = setup.pageNumberFormat;
    if (setup.lineNumbering !== undefined) section.lineNumbering = setup.lineNumbering;
    if (setup.breakType !== undefined) section.breakType = setup.breakType;
    return this;
  }

  /** Put text or a picture behind the text of every page. */
  watermark(content: string | WatermarkOptions): this {
    const w = typeof content === "string" ? { text: content } : content;
    if ("text" in w ? w.text.trim() === "" : !(w.widthPx > 0 && w.heightPx > 0)) {
      this.ctx.warn("watermark-invalid", ".watermark() needs a text, or a picture with positive widthPx and heightPx; watermark skipped.");
      return this;
    }
    this.ctx.doc.watermark =
      "text" in w
        ? { kind: "text", ...PLAIN_WATERMARK, ...w }
        : { kind: "picture", washout: true, ...w, src: typeof w.src === "string" ? w.src : bytesToDataUrl(w.src.data, w.src.mime) };
    return this;
  }

  /** Set the document's default tab interval in px (OOXML settings.xml
   *  w:defaultTabStop). A `\t` running past the last explicit tab stop advances to
   *  the next multiple of this. Non-positive values are ignored. */
  defaultTabStop(px: number): this {
    if (px > 0) this.ctx.doc.defaultTabStopPx = px;
    return this;
  }

  /** Set how many words the document should get; the editor shows it next to the word
   *  count. Non-positive values are ignored. */
  wordGoal(words: number): this {
    if (words > 0) this.ctx.doc.wordGoal = Math.round(words);
    return this;
  }

  /** Register (or override) a named style. Register BEFORE applying it —
   *  withStyle() resolves at call time, not at build(). */
  style(def: NamedStyle): this {
    const sheet = this.ctx.stylesheet();
    const i = sheet.styles.findIndex((s) => s.id === def.id);
    if (i >= 0) sheet.styles[i] = def;
    else sheet.styles.push(def);
    return this;
  }

  /** Make `id` the document's default style and refresh the run/paragraph
   *  defaults from it. Call EARLY — only content added afterwards inherits it. */
  defaultStyle(id: string): this {
    const sheet = this.ctx.stylesheet();
    if (!styleById(sheet, id)) {
      // Distinct code from lookupStyle's `style-missing:${id}` — warn() dedupes by
      // code, and these are different diagnostics (a missing DEFAULT vs a missing
      // applied style); sharing the code silently swallowed the second one.
      this.ctx.warn(`default-style-missing:${id}`, `.defaultStyle("${id}") — no such style in the stylesheet; default unchanged.`);
      return this;
    }
    sheet.defaultStyleId = id;
    this.ctx.refreshDefaults();
    return this;
  }

  /** Register a custom list definition; reference it via .list(items,{listId:id}). */
  listDefinition(id: string, spec: ListDefinitionSpec): this {
    const lists = (this.ctx.doc.lists ??= {});
    if ("levels" in spec) lists[id] = { id, levels: spec.levels };
    else if (spec.kind === "bullet") lists[id] = bulletListDefinition(id, spec.char);
    else if (spec.kind === "number") lists[id] = numberListDefinition(id, spec.format, spec.suffix ?? ".");
    else lists[id] = { ...multilevelListDefinition(), id };
    return this;
  }

  /** Register (or override) a builder-only table-style preset — reusable cell
   *  formatting applied via .table(rows, { style: name }). Resolved to concrete
   *  cell properties at build time; nothing style-id-like enters the model. */
  tableStylePreset(name: string, preset: TableStylePreset): this {
    this.ctx.tableStyles.set(name, preset);
    return this;
  }

  /** Register (or override) a REAL table style (OOXML w:style[type=table]) in
   *  Document.tableStyles — conditional bands (wholeTable/firstRow/band1Horz/…),
   *  banding sizes, basedOn. Reference it from .table(rows, { styleId: def.id });
   *  the docx export emits the style and tables keep their w:tblStyle reference.
   *
   *  Register BEFORE referencing it: .table({ styleId }) resolves and bakes the
   *  style at call time, so re-registering or overriding a style afterwards does
   *  NOT rebake already-built tables (same call-order contract as .style() /
   *  .withStyle() and .listDefinition()). */
  tableStyle(def: TableStyle): this {
    const styles = (this.ctx.doc.tableStyles ??= {});
    styles[def.id] = def;
    return this;
  }

  /** Insert a table of contents, built from the document's headings at build()
   *  time (so headings added AFTER this call are still included). Pushes a
   *  placeholder anchor now; build() replaces it with the entries. */
  tableOfContents(opts: TocOptions = {}): this {
    this.tocRequested = true;
    this.tocOpts = opts;
    const sw: TocSwitches = {
      useOutlineLevels: true,
      hyperlinks: opts.hyperlink ?? true,
      hideInWeb: true,
      outlineRange: { from: 1, to: opts.maxLevel ?? 3 },
    };
    this.ctx.doc.tocInstruction = buildTocInstruction(sw);
    const anchor = this.ctx.paragraph([]);
    this.push(anchor);
    this.ctx.doc.tocAnchorBlockId = anchor.id;
    return this;
  }

  /** Add sources that .citation() refers to by their tag. Text is read as BibTeX, RIS or
   *  CSL-JSON, as reference managers export it. A source without a tag gets one ("Smith2020"). */
  sources(sources: Source | readonly Source[] | string): this {
    const all = (this.ctx.doc.sources ??= {});
    const used = { has: (tag: string): boolean => Object.prototype.hasOwnProperty.call(all, tag) };
    for (const s of typeof sources === "string" ? parseSources(sources) : Array.isArray(sources) ? (sources as readonly Source[]) : [sources as Source]) {
      const source = cleanSource(s);
      if (!source) this.ctx.warn("source-empty", ".sources() — a source without a title, an author or an address was left out.");
      else {
        const tag = source.tag || makeTag(source, used);
        all[tag] = { ...source, tag };
      }
    }
    return this;
  }

  /** How sources are cited and listed (default "apa"). A numbered style numbers them as they are
   *  cited, or with `order: "alphabet"` by the alphabet. */
  citationStyle(style: CitationStyleId, opts?: CitationStyleOptions): this {
    this.ctx.doc.citationSettings = { style, ...(opts?.order === "alphabet" ? { order: opts.order } : {}) };
    return this;
  }

  /** Insert the list of sources, under a heading in the document's language. It lists what is
   *  cited, also after this call, and follows when that changes. Set .citationStyle() first,
   *  since the heading goes by it. The heading has no number, also where headings are numbered. */
  bibliography(opts: BibliographyOptions = {}): this {
    const { stylesheet, heading, list } = newBibliography(this.ctx.doc, opts.all ?? false, () => this.ctx.ids.next());
    if (stylesheet) this.ctx.doc.stylesheet = stylesheet;
    if (typeof opts.heading === "string") heading.runs[0]!.text = opts.heading;
    if (opts.heading !== false) this.push(heading);
    this.push(list);
    return this;
  }

  /** Insert a list of the captions with this label (a "list of figures"), with their page
   *  numbers. Like tableOfContents() it is filled in at build(), and there can be one of
   *  each label. Of `opts`, those about levels other than 1 have no effect. */
  listOfCaptions(label = "Figure", opts: TocOptions = {}): this {
    const tocId = this.ctx.ids.next();
    const instruction = buildTocInstruction({
      useOutlineLevels: false, hyperlinks: opts.hyperlink ?? true, hideInWeb: true, captions: { label: this.ctx.sequence(label) },
    });
    (this.ctx.doc.tocs ??= {})[tocId] = { instruction };
    this.captionLists.set(tocId, opts);
    this.push(this.ctx.paragraph([], { tocEntry: { targetId: "", level: 1, tocId } }));
    return this;
  }

  /** Number the heading styles as a multilevel list: "decimal" is 1, 1.1, 1.1.1; "outline"
   *  is I., A., 1.; "chapter" is Chapter 1, 1.1. Call BEFORE adding headings — as with
   *  .style(), withStyle() takes the style as it is at that time. */
  numberHeadings(kind: HeadingNumbering = "decimal"): this {
    const { doc } = this.ctx;
    const { sheet, def } = withNumberedHeadings({ ...doc, stylesheet: this.ctx.stylesheet() }, kind);
    doc.stylesheet = sheet;
    if (def) (doc.lists ??= {})[HEADING_LIST_ID] = def;
    return this;
  }

  /** End the current section here: `opts` say how it began and what sets it apart from
   *  the document's page setup (page size/orientation/margins, newspaper columns,
   *  page-number restart, and its own header/footer bands). */
  sectionBreak(opts: SectionBreakOptions = {}): this {
    const patch = this.compileSectionPatch(opts);
    const type: SectionBreakType = opts.breakType ?? "nextPage";
    const blocks = this.ctx.doc.blocks;
    const last = blocks[blocks.length - 1];
    if (last && last.kind === "paragraph") last.style.sectionBreak = { type, props: patch };
    else blocks.push(this.ctx.paragraph([], { sectionBreak: { type, props: patch } }));
    return this;
  }

  private compileSectionPatch(opts: SectionBreakOptions): SectionPatch {
    const patch: SectionPatch = {};
    const section = this.ctx.doc.section;
    if (opts.pageSize !== undefined || opts.orientation !== undefined) {
      let w = section.pageWidthPx;
      let h = section.pageHeightPx;
      if (opts.pageSize !== undefined) {
        const s = resolvePageSize(opts.pageSize);
        w = s.pageWidthPx;
        h = s.pageHeightPx;
      }
      if (opts.orientation !== undefined && (opts.orientation === "landscape") !== w > h) [w, h] = [h, w];
      patch.pageWidthPx = w;
      patch.pageHeightPx = h;
    }
    if (opts.margins !== undefined) patch.marginPx = { ...section.marginPx, ...opts.margins };
    if (opts.columns !== undefined) patch.columns = opts.columns === null ? null : { count: opts.columns.count, gapPx: opts.columns.gapPx ?? 48 };
    if (opts.pageNumberStart !== undefined) patch.pageNumberStart = opts.pageNumberStart;
    if (opts.pageNumberFormat !== undefined) patch.pageNumberFormat = opts.pageNumberFormat;
    // Line numbering is non-inheriting in the engine, so a new section without its
    // own w:lnNumType would silently lose numbering the current section has. Carry
    // the document section's setting forward by default; an explicit option wins.
    if (opts.lineNumbering !== undefined) patch.lineNumbering = { ...opts.lineNumbering };
    else if (section.lineNumbering !== undefined) patch.lineNumbering = { ...section.lineNumbering };
    const bands = ["header", "footer", "headerFirst", "footerFirst", "headerEven", "footerEven"] as const;
    for (const key of bands) {
      const cb = opts[key];
      if (cb) patch[key] = this.compileBand(cb);
    }
    return patch;
  }

  /** Snapshot the document: deep clone, guaranteed at least one paragraph.
   *  The builder remains usable (and unaffected by mutations of the result). */
  build(): Document {
    this.flushPendingPageBreak();
    let doc = structuredClone(this.ctx.doc);
    // What citations say is worked out when they are shown; whoever reads the text finds it too.
    const cited = deriveCitations(doc);
    for (const p of doc.fields ? paragraphsOf(doc) : []) {
      for (const r of p.runs) {
        const says = r.style.fieldId ? cited.citation(r.style.fieldId) : undefined;
        if (says) r.text = plainText(says);
      }
    }
    for (const tag of citedTags(doc)) {
      if (!sourcesOf(doc).has(tag)) this.ctx.warn(`source-missing:${tag}`, `.citation("${tag}") — there is no source with this tag.`);
    }
    // Resolve a requested TOC against the FINAL set of headings (splices entries
    // at the anchor + replaces it). Runs on the clone, so the live doc keeps the
    // anchor and a second build() regenerates cleanly (idempotent).
    if (this.tocRequested && doc.tocAnchorBlockId !== undefined) {
      doc = generateTocIntoDoc(doc, this.tocOpts).doc;
    }
    for (const [tocId, opts] of this.captionLists) {
      const entries = buildCaptionList(doc, tocId, doc.tocs![tocId]!.instruction, opts);
      // A new document, as what one shows is remembered (resolveReferences).
      doc = { ...doc, blocks: doc.blocks.flatMap((b) => (b.kind === "paragraph" && b.style.tocEntry?.tocId === tocId ? (keepTocBreaks([b], entries), entries) : [b])) };
    }
    // Likewise the names of chapters.
    const named = new Set(Object.values(doc.fields ?? {}).flatMap((f) => (f.spec?.type === "STYLEREF" && !f.spec.number ? [f.id] : [])));
    if (named.size > 0) {
      const { shown } = resolveReferences({ ...doc });
      for (const b of everyBlock([...doc.blocks, ...BAND_CONTAINERS.flatMap((k) => doc.section[k] ?? [])])) {
        if (b.kind === "paragraph") for (const r of b.runs) if (named.has(r.style.fieldId ?? "")) r.text = shown.get(r.style.fieldId!) || r.text;
      }
    }
    // The caret-home guard goes on the SNAPSHOT — building an empty document
    // must not leave a stray paragraph in the builder's live block list.
    if (doc.blocks.length === 0) doc.blocks.push(this.ctx.paragraph([]));
    return doc;
  }
}
