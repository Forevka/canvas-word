// Block-scope base for the fluent builder: anything that holds a Block story —
// the document body (DocumentBuilder extends this), header/footer bands, and
// table cells — shares this surface. Methods append eagerly and return `this`
// (or a ParagraphBuilder that delegates back), so chains never need a seal step.

import type { Block, CharStyle, EquationBlock, Paragraph, ParaStyle, SdtProps, ShapeBlock, ShapeFill, ShapePath, ShapePreset, ShapeStroke } from "@cw/shared";
import { captionNumberSpec, captionTextAfterNumber, DEFAULT_CAPTION_SEPARATORS, DEFAULT_BULLET_LIST_ID, DEFAULT_NUMBER_LIST_ID, defaultListDefinition, numberedEquation, textOfRuns, withCaptionStyle } from "@cw/shared";
import type { BuilderContext, ShapeGroupChildInput } from "./blockFactory";
import { equationFromLatex, equationFromMathml } from "./mathInput";
import { bytesToDataUrl } from "./media";
import { ParagraphBuilder } from "./paragraphBuilder";
import { TableBuilder, type CellContent, type TableOptions } from "./tableBuilder";

export interface ImageOptions {
  /** Intrinsic display size — required: the builder runs in Node too, where
   *  there is no DOM to measure an image (auto-measure is on the roadmap). */
  widthPx: number;
  heightPx: number;
  align?: "left" | "center" | "right";
  /** 'block' (default): own line. 'square': floats per align, text wraps. */
  wrap?: "block" | "square";
  /** Crop insets (OOXML a:srcRect), each a 0..1 fraction trimmed off that edge —
   *  so widthPx/heightPx describe the cropped box. Absent = no crop. */
  crop?: { left: number; top: number; right: number; bottom: number };
  /** Clockwise rotation in degrees (OOXML a:xfrm@rot); omit for none. */
  rotation?: number;
  /** Linked ("Link to File") image: `src` must be an http(s) URL whose bytes stay
   *  OUTSIDE the document. Export re-emits it as `a:blip r:link` + an External
   *  relationship rather than packing bytes into word/media. Ignored for raw-byte
   *  sources (those are always embedded as data:). */
  linked?: boolean;
}

export interface ShapeOptions {
  /** Box the preset geometry is drawn into (required — no DOM auto-measure). */
  widthPx: number;
  heightPx: number;
  align?: "left" | "center" | "right";
  /** 'block' (default): own line. 'square': floats per align, text wraps beside it
   *  (issue #217). Mutually exclusive with `anchor`. */
  wrap?: "block" | "square";
  /** Absolute float anchor (OOXML `wp:anchor` + `wp:wrapNone`) — position the shape at
   *  `offset{X,Y}Px` from the `relFrom{H,V}` origin, BEHIND (`behind:true`) or in front
   *  of the text, with an optional `z` stacking order (higher paints on top). Unlike
   *  `wrap` it does NOT reflow surrounding text. Mutually exclusive with `wrap`; an
   *  anchor wins if both are set (issue #217). */
  anchor?: ShapeBlock["anchor"];
  /** Solid fill (CSS hex) or explicit no-fill; omit for the theme-neutral default. */
  fill?: ShapeFill;
  /** Solid outline (CSS hex + point width, optional `dash`) or explicit no-outline;
   *  omit for the default outline. */
  stroke?: ShapeStroke;
  /** Clockwise rotation in degrees (a:xfrm@rot); omit for none. */
  rotation?: number;
  /** Raw a:avLst adjust guides (name → number) for parametric presets; omit for the
   *  preset's default handles. */
  adjust?: Record<string, number>;
  /** Text box body — one paragraph per string, rendered read-only inside the
   *  shape box (OOXML wps:txbx). Omit for a shape with no text. */
  text?: string[];
  /** Freeform custom geometry (OOXML a:custGeom) — a path of segments in normalized
   *  box coordinates (0–1). When present it replaces the preset (which is ignored,
   *  kept only as a schema fallback). Omit for an ordinary preset shape. */
  path?: ShapePath["segments"];
}

export interface ShapeGroupOptions {
  /** The group box (the single resize lever). Members are authored in this box's
   *  pixels and scale with it. */
  widthPx: number;
  heightPx: number;
  align?: "left" | "center" | "right";
  /** 'block' (default): own line. 'square': floats per align, text wraps beside it. */
  wrap?: "block" | "square";
  /** The member shapes (≥1), each at its local rect within the group box. */
  children: ShapeGroupChildInput[];
}

export interface ListItem {
  text: string;
  /** Nesting level 0..8 (default 0, or ListOptions.level). */
  level?: number;
  style?: Partial<CharStyle>;
}

export interface ListOptions {
  kind?: "bullet" | "number";
  /** Reference an existing list definition (e.g. one carried by the template). */
  listId?: string;
  /** Default nesting level for all items (per-item `level` overrides). */
  level?: number;
}

export interface EquationOptions {
  /** Horizontal placement of the display equation (default "center"). */
  align?: EquationBlock["align"];
  /** Uniform size multiplier (drag-to-resize), default 1. Clamped to [0.25, 4]. */
  scale?: number;
  /** Put "(1)" at the right margin, counted through the document (default false). */
  numbered?: boolean;
  /** With `numbered`: a name for the number, for .crossReference(name) to show. */
  bookmark?: string;
}

export interface CaptionOptions {
  /** The caption stands above what comes next, as is usual for tables, and stays on its
   *  page. Default: it belongs to what came before. */
  above?: boolean;
  /** Put the number of the last heading of this level (1–9) before the caption's:
   *  "Figure 2-1". The headings must be numbered, see .numberHeadings(). */
  chapterLevel?: number;
  /** What stands between the chapter's number and its own: "Figure 2-1" (default) or "Figure 2.1". */
  numberSeparator?: "-" | ".";
  /** What stands before the text, unless the text begins with its own: "Figure 1: Text" (default),
   *  "Figure 1. Text" or "Figure 1 – Text". */
  titleSeparator?: ": " | ". " | " – ";
  /** A name for the label and number, for .crossReference(name) to show: "Figure 1". */
  bookmark?: string;
  /** The text after the number is a placeholder: one click selects it, without the number, and
   *  typing replaces it. */
  placeholder?: boolean;
}

export class StoryBuilder {
  protected readonly ctx: BuilderContext;
  protected readonly blocks: Block[];
  private pendingPageBreak = false;
  private pendingColumnBreak = false;

  constructor(ctx: BuilderContext, blocks: Block[]) {
    this.ctx = ctx;
    this.blocks = blocks;
  }

  /** Append a block, honoring a pending page/column break(). Only paragraphs
   *  carry the break flag, so a break before a table/image lands on an injected
   *  empty paragraph (same trick as the docx import mapper). */
  protected push(block: Block): void {
    if (this.pendingPageBreak || this.pendingColumnBreak) {
      if (block.kind === "paragraph") {
        if (this.pendingPageBreak) block.style.pageBreakBefore = true;
        if (this.pendingColumnBreak) block.style.columnBreakBefore = true;
      } else {
        const patch: Partial<ParaStyle> = {};
        if (this.pendingPageBreak) patch.pageBreakBefore = true;
        if (this.pendingColumnBreak) patch.columnBreakBefore = true;
        this.blocks.push(this.ctx.paragraph([], patch));
      }
      this.pendingPageBreak = false;
      this.pendingColumnBreak = false;
    }
    this.blocks.push(block);
  }

  /** Start a paragraph. The returned scope styles THIS paragraph and delegates
   *  block-starting calls back here, so the chain continues seamlessly. */
  paragraph(text?: string, style?: Partial<CharStyle>): ParagraphBuilder<this> {
    const runs = text !== undefined ? [this.ctx.run(text, style ?? {})] : [];
    const para = this.ctx.paragraph(runs);
    this.push(para);
    return new ParagraphBuilder(this, this.ctx, para);
  }

  /** Data-driven table: 2D array of cell text/specs (the common case). */
  table(rows: CellContent[][], opts?: TableOptions): this;
  /** Structural table: callback scope for spans, nested blocks, full control. */
  table(build: (t: TableBuilder) => void, opts?: TableOptions): this;
  table(arg: CellContent[][] | ((t: TableBuilder) => void), opts?: TableOptions): this {
    const t = new TableBuilder(this.ctx, opts);
    if (typeof arg === "function") arg(t);
    else t.rows(arg);
    this.push(t.toBlock());
    return this;
  }

  /** Insert an image from a URL (https:/data:) or raw bytes (inlined as data:). */
  image(src: string | { data: Uint8Array | ArrayBuffer; mime: string }, opts: ImageOptions): this {
    if (!Number.isFinite(opts?.widthPx) || !Number.isFinite(opts?.heightPx) || opts.widthPx <= 0 || opts.heightPx <= 0) {
      // Warn-and-skip (not throw) — the builder's uniform invalid-input contract:
      // a fluent chain keeps going and the problem lands in .warnings.
      this.ctx.warn("image-size-invalid", ".image() requires positive widthPx and heightPx (no DOM to auto-measure in Node); image skipped.");
      return this;
    }
    const url = typeof src === "string" ? src : bytesToDataUrl(src.data, src.mime);
    // Linked only makes sense for an external URL source (raw bytes are embedded).
    const externalSrc = opts.linked && typeof src === "string" ? url : undefined;
    this.push(this.ctx.image(url, opts.widthPx, opts.heightPx, opts.align ?? "left", opts.wrap, opts.crop, externalSrc, opts.rotation));
    return this;
  }

  /** Insert a drawing shape (a preset geometry: rect/roundRect/ellipse/triangle/
   *  diamond/right|leftArrow/line, or a freeform `path` custom geometry) with an
   *  optional fill, outline (with dash), rotation, adjust handles, a wrap or absolute
   *  float `anchor`, and an editable text box body. Like `.image()`, the size is
   *  required (the builder runs in Node too, with no DOM). */
  shape(preset: ShapePreset, opts: ShapeOptions): this {
    if (!Number.isFinite(opts?.widthPx) || !Number.isFinite(opts?.heightPx) || opts.widthPx <= 0 || opts.heightPx <= 0) {
      this.ctx.warn("shape-size-invalid", ".shape() requires positive widthPx and heightPx; shape skipped.");
      return this;
    }
    this.push(this.ctx.shape(preset, opts.widthPx, opts.heightPx, opts.align ?? "left", opts.fill, opts.stroke, opts.rotation, opts.adjust, opts.text, opts.wrap, opts.path, opts.anchor));
    return this;
  }

  /** Insert a grouped-shapes container (OOXML wpg:wgp): a box holding member shapes
   *  that move and scale together as one selectable object. Members are positioned by
   *  their local rect within the group box (`children[].xPx/yPx/widthPx/heightPx`). */
  shapeGroup(opts: ShapeGroupOptions): this {
    if (!Number.isFinite(opts?.widthPx) || !Number.isFinite(opts?.heightPx) || opts.widthPx <= 0 || opts.heightPx <= 0) {
      this.ctx.warn("shape-group-size-invalid", ".shapeGroup() requires positive widthPx and heightPx; group skipped.");
      return this;
    }
    if (!opts.children || opts.children.length === 0) {
      this.ctx.warn("shape-group-empty", ".shapeGroup() requires at least one child shape; group skipped.");
      return this;
    }
    this.push(this.ctx.shapeGroup(opts.widthPx, opts.heightPx, opts.align ?? "left", opts.children, opts.wrap));
    return this;
  }

  /** One paragraph per item, marked as list members. Definitions resolve to the
   *  template's (via listId), or the editor-default bullet/number definitions
   *  registered on demand. */
  list(items: (string | ListItem)[], opts: ListOptions = {}): this {
    const kind = opts.kind ?? "bullet";
    const lists = (this.ctx.doc.lists ??= {});
    let listId = opts.listId;
    if (listId !== undefined) {
      if (!lists[listId]) {
        this.ctx.warn(
          `list-missing:${listId}`,
          `List definition "${listId}" is not in the document — a default ${kind} definition was registered under that id.`,
        );
        lists[listId] = { ...defaultListDefinition(kind === "number" ? "decimal" : "bullet"), id: listId };
      }
    } else {
      listId = kind === "number" ? DEFAULT_NUMBER_LIST_ID : DEFAULT_BULLET_LIST_ID;
      if (!lists[listId]) lists[listId] = defaultListDefinition(kind === "number" ? "decimal" : "bullet");
    }
    for (const item of items) {
      const it = typeof item === "string" ? { text: item } : item;
      const level = Math.max(0, Math.min(8, it.level ?? opts.level ?? 0));
      this.push(this.ctx.paragraph([this.ctx.run(it.text, it.style ?? {})], { list: { listId, level } }));
    }
    return this;
  }

  /** A display (block) equation from a LaTeX source (e.g. `\frac{a}{b}`) — its own
   *  centered line. Uses the same LaTeX→math parser as the visual editor. */
  equation(latex: string, opts: EquationOptions = {}): this {
    return this.pushEquation(this.ctx.equation(equationFromLatex(latex, true), opts.align, opts.scale), opts);
  }

  /** A display (block) equation from a presentation-MathML string. */
  equationMathml(mathml: string, opts: EquationOptions = {}): this {
    return this.pushEquation(this.ctx.equation(equationFromMathml(mathml, true), opts.align, opts.scale), opts);
  }

  private pushEquation(equation: EquationBlock, opts: EquationOptions): this {
    if (!opts.numbered) {
      this.push(equation);
      return this;
    }
    const number = this.ctx.paragraph([], { spaceBeforePx: 0, spaceAfterPx: 0 });
    new ParagraphBuilder(this, this.ctx, number).text("(").field(captionNumberSpec("Equation", undefined, this.ctx.sequence("Equation"))).text(")");
    this.nameNumber(opts.bookmark, number);
    this.push(numberedEquation(equation, number, () => this.ctx.ids.next()));
    return this;
  }

  /** Bookmark all of a paragraph as it is now. */
  private nameNumber(name: string | undefined, p: Paragraph): void {
    if (name === undefined) return;
    (this.ctx.doc.bookmarks ??= {})[name] = { start: { blockId: p.id, offset: 0 }, end: { blockId: p.id, offset: textOfRuns(p.runs).length } };
  }

  /** A caption: "Figure 1: A bridge", in the style "Caption". It is numbered with the
   *  others that have its label, wherever they are in the document. */
  caption(label: string, text = "", opts: CaptionOptions = {}): this {
    const sheet = this.ctx.stylesheet();
    const { style } = withCaptionStyle(sheet);
    if (!sheet.styles.includes(style)) sheet.styles.push(style);
    const object = opts.above ? undefined : this.blocks[this.blocks.length - 1];
    const p = this.paragraph(`${label.trim()} `).withStyle(style.id);
    const block = this.blocks[this.blocks.length - 1] as Paragraph;
    if (opts.chapterLevel !== undefined) p.field({ type: "STYLEREF", level: opts.chapterLevel, number: true }).text(opts.numberSeparator ?? DEFAULT_CAPTION_SEPARATORS.numberSeparator);
    p.field(captionNumberSpec(label, opts.chapterLevel, this.ctx.sequence(label)));
    this.nameNumber(opts.bookmark, block);
    const after = captionTextAfterNumber(text, opts.titleSeparator);
    if (after && opts.placeholder && text.trim()) {
      const prompt = text.trim();
      p.text(after.slice(0, after.length - prompt.length)).contentControl({ type: "richText", placeholder: true, temporary: true }, prompt, { color: "#767676" });
    } else if (after) p.text(after);
    if (opts.above) p.keepWithNext();
    if (object?.kind === "image" || object?.kind === "shape" || object?.kind === "equation") p.align(object.align ?? (object.kind === "equation" ? "center" : "left"));
    return this;
  }

  bulletList(items: (string | ListItem)[]): this {
    return this.list(items, { kind: "bullet" });
  }

  numberedList(items: (string | ListItem)[]): this {
    return this.list(items, { kind: "number" });
  }

  /** The NEXT block starts a new page. */
  pageBreak(): this {
    this.pendingPageBreak = true;
    return this;
  }

  /** The NEXT block starts a new newspaper column (Ctrl+Shift+Enter). A trailing
   *  column break with no following block is a no-op, matching Word. */
  columnBreak(): this {
    this.pendingColumnBreak = true;
    return this;
  }

  /** Bookmark everything the callback appends to this story (multi-paragraph
   *  span). For a precise inline span use ParagraphBuilder.bookmark(name, text). */
  bookmarkRange(name: string, build: (s: this) => void): this {
    const startIdx = this.blocks.length;
    build(this);
    const added = this.blocks.slice(startIdx).filter((b): b is Paragraph => b.kind === "paragraph");
    if (added.length === 0) {
      this.ctx.warn(`bookmark-empty:${name}`, `bookmarkRange("${name}") wrapped no paragraphs — no bookmark was recorded.`);
      return this;
    }
    const first = added[0]!;
    const last = added[added.length - 1]!;
    const bookmarks = (this.ctx.doc.bookmarks ??= {});
    bookmarks[name] = {
      start: { blockId: first.id, offset: 0 },
      end: { blockId: last.id, offset: textOfRuns(last.runs).length },
    };
    return this;
  }

  /** Wrap every block the callback appends in a BLOCK-LEVEL content control
   *  (OOXML block-level w:sdt) — the whole-paragraph(s)/table analog of an inline
   *  control. Properties go in Document.sdts; each wrapped block carries the id on
   *  Block.sdtPath (outer→inner, so nesting composes). Used by report scrape /
   *  write-back to tag editable regions. */
  contentControlRange(props: SdtProps, build: (s: this) => void): this {
    const sdts = (this.ctx.doc.sdts ??= {});
    const sid = this.ctx.ids.next();
    sdts[sid] = props;
    const startIdx = this.blocks.length;
    build(this);
    if (this.blocks.length === startIdx) {
      this.ctx.warn(`sdt-range-empty:${sid}`, "contentControlRange() wrapped no blocks — no control was recorded.");
      delete sdts[sid];
      return this;
    }
    // Prepend as the OUTER control: blocks an inner range already stamped keep
    // their inner ids, with this id ahead of them (outer→inner ancestry).
    for (let i = startIdx; i < this.blocks.length; i++) {
      const b = this.blocks[i]!;
      b.sdtPath = b.sdtPath ? [sid, ...b.sdtPath] : [sid];
    }
    return this;
  }

  /** A trailing pageBreak() with no following block still needs to exist —
   *  materialize it as an empty page-broken paragraph (called by build()). A
   *  pending column break alone is dropped (Word ignores a trailing one). */
  protected flushPendingPageBreak(): void {
    if (!this.pendingPageBreak) return;
    this.blocks.push(this.ctx.paragraph([], { pageBreakBefore: true }));
    this.pendingPageBreak = false;
    this.pendingColumnBreak = false;
  }
}
