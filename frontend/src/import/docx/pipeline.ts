// Stage orchestration: bytes → Archive → styles/theme → document.xml (+ header/
// footer parts) → IR → Document. Pure (no worker/DOM references) so the whole
// pipeline runs under vitest in Node; worker.ts is just transport around this.

import type { BibliographyData, Block, BandContainer, Document, FieldDef, Paragraph, SectionProps, TextWatermark, Watermark } from "@cw/shared";
import { BAND_CONTAINERS, DEFAULT_CITATION_STYLE, documentLanguage, effectiveSection, EMPTY_LIST, listsOfSources, markImportedTocEntries, paragraphsOf, rememberListed, parseTocInstruction, textOfRuns, TOC_ENTRY_NUMBER } from "@cw/shared";
import { amountBefore, READ_PAGE } from "../../export/docx/wordPages";
import { watermarkSize } from "../../layout/watermark";
import type { Carried } from "@cw/shared";
import { carrySettings, PartReader, readParts, SOURCE_ORDER_VAR, SOURCES_VAR, WORD_GOAL_VAR } from "./carry";
import { VERTICAL_ROOM_VAR } from "./verticalRoom";
import { findMainDocumentPart } from "./contentTypes";
import { parseDocumentXml, parseEndnotesXml, parseFootnotesXml, parseHeaderFooterXml, setDrawingTheme } from "./documentParser";
import { buildStylesheet, buildTableStyles, createMapper, mapSdts, setAutoSpacing, setMarkBeforeBreak, setRunSetsLine, setVerticalRoom, type LinkResolver, type Mapper } from "./mapToModel";
import { createMediaStore, type MediaStore } from "./media";
import { parseNumberingXml, EMPTY_NUMBERING } from "./numbering";
import { findByType, parseRelationships, relsPartFor, type Relationships } from "./relationships";
import { carriedSources, readSources } from "./sources";
import { keepTableWidths } from "./tableWidth";
import { createStyleResolver, createTableLayers, parseStylesXml, resolveTableStyle, styledIndent, EMPTY_STYLES } from "./styles";
import { parseThemeXml, EMPTY_THEME } from "./theme";
import { attr, el, els, numAttr, onOff, parseXml, rootEl } from "./xml";
import { round2, twipsToPx } from "./units";
import { openArchive, type Archive } from "./zip";
import { ImportError, WarningSink, type BandRefs, type ImportMedia, type ImportPhase, type ImportResult, type IRBlock, type IRParaProps, type IRSdtProps, type IRWatermark, type MediaCollector, type RunImportOpts, type SectionBands } from "./types";

export function runImport(
  bytes: Uint8Array,
  onProgress?: (phase: ImportPhase, pct: number) => void,
  opts?: RunImportOpts,
): ImportResult {
  const progress = (phase: ImportPhase, pct: number): void =>
    (opts?.onProgress ?? onProgress)?.(phase, pct);
  const warnings = new WarningSink();

  // Node/backend path: collect raw image bytes instead of minting blob: URLs.
  // Each call returns a synthetic src ("cw-media:N") the mapper stamps on the
  // ImageBlock, so the caller can match bytes → block and swap in a mediaId.
  const mediaRecords: ImportMedia[] = [];
  const collector: MediaCollector | undefined = opts?.collectMediaBytes
    ? {
        add(b, mime) {
          const src = `cw-media:${mediaRecords.length}`;
          mediaRecords.push({ src, bytes: b, mime });
          return src;
        },
      }
    : undefined;

  progress("unzip", 0);
  const archive = openArchive(bytes, opts?.limits);
  progress("unzip", 1);

  const contentTypes = archive.text("[Content_Types].xml");
  const mainPart =
    (contentTypes !== undefined ? findMainDocumentPart(contentTypes) : undefined) ?? "word/document.xml";
  const stored = archive.text(mainPart);
  if (stored === undefined) {
    throw new ImportError("NO_DOCUMENT_PART", `Main document part "${mainPart}" not found in the archive.`);
  }

  const documentXml = opts?.rewrite?.(mainPart, stored) ?? stored;

  // Relationships locate styles/theme/header/footer/media parts; conventional
  // names are the fallback for minimal producers that skip the rels part.
  const rels = relsOf(archive, mainPart);

  progress("styles", 0);
  const stylesXml = partByRelType(archive, rels, "styles") ?? archive.text("word/styles.xml");
  const styles = stylesXml !== undefined ? parseStylesXml(stylesXml, warnings) : EMPTY_STYLES;
  const themeXml = partByRelType(archive, rels, "theme") ?? archive.text("word/theme/theme1.xml");
  const theme = themeXml !== undefined ? parseThemeXml(themeXml) : EMPTY_THEME;
  const numberingXml = partByRelType(archive, rels, "numbering") ?? archive.text("word/numbering.xml");
  const numbering = numberingXml !== undefined ? parseNumberingXml(numberingXml) : EMPTY_NUMBERING;
  progress("styles", 1);

  progress("parse", 0);
  const sources = readSources(archive, rels);
  const settingsXml = partByRelType(archive, rels, "settings") ?? archive.text("word/settings.xml");
  const settings: ParsedSettings = settingsXml !== undefined ? parseSettings(settingsXml) : { evenAndOdd: false };
  setDrawingTheme(theme);
  // Without sources a list can't be worked out, so it stays as it was read, unless it says that it is empty.
  const ir = parseDocumentXml(documentXml, mainPart, warnings, Object.keys(sources.sources).length > 0 || (!!settings.sources && documentXml.includes(EMPTY_LIST)));
  // Notes and bands have citations too, and one registry is for all.
  const fields = ir.fields ?? {};
  progress("parse", 1);

  progress("map", 0);
  setAutoSpacing(!settings.sumParagraphSpacing);
  const mode = Number(settings.compatSettings?.find((c) => c.name === "compatibilityMode")?.val ?? 12);
  setRunSetsLine(mode >= 15);
  setVerticalRoom(settings.verticalRoom);
  setMarkBeforeBreak(!settings.splitPageBreakAndMark || mode >= 15); // since 2013 Word doesn't heed it
  const resolver = createStyleResolver(styles, theme, mode < 15);
  const bands = inheritedBands(ir.blocks, ir.section, settings.evenAndOdd);
  const mapper = createMapper(
    warnings,
    resolver,
    createTableLayers(styles),
    ir.sdts,
    numbering,
    (styleId) => resolveTableStyle(styles, styleId),
    ir.section,
    [...bands.keys()].filter((props) => props !== null),
    (styleId) => styledIndent(styles, styleId),
    mode < 15,
  );
  const partReader = new PartReader(archive);
  const mediaStores: MediaStore[] = [];
  const mediaFor = (partRels: Relationships): MediaStore => {
    const store = createMediaStore(archive, partRels, warnings, collector, partReader);
    mediaStores.push(store);
    return store;
  };

  const blocks = mapper.mapBlocks(ir.blocks, mediaFor(rels), linkResolverFor(rels), true);
  if (blocks.length === 0) blocks.push(mapper.emptyParagraph()); // caret needs a home
  const section = mapper.mapSection(ir.section);
  // w:background is document-global → the body section's page fill.
  if (ir.pageColorHex) section.pageColorHex = `#${ir.pageColorHex}`;

  // Header/footer parts are full block stories with their OWN rels (images and
  // hyperlinks in a header resolve through header1.xml.rels, not the document's).
  // Their content controls join the document's sdt registry. The first/even
  // variants only apply when Word would use them (w:titlePg / settings evenAndOdd).
  const watermarks = new Map<string, Watermark>();
  const story = (relId: string | undefined): Block[] | undefined => {
    const found: Watermark[] = [];
    const story = mapStory(archive, opts, rels, relId, mapper, mediaFor, warnings, ir.sdts, fields, section, found);
    if (!found[0]) return story;
    watermarks.set(relId!, found[0]);
    const [first, ...more] = story ?? [];
    return more.length === 0 && first?.kind === "paragraph" && textOfRuns(first.runs) === "" ? undefined : story;
  };
  for (const [slot, relId] of bands.get(null)!) {
    const blocks = story(relId) ?? (relId === NO_PART ? [] : undefined) ?? (watermarks.has(relId) && section[defaultOf(slot)] ? [mapper.emptyParagraph()] : undefined);
    if (blocks) section[slot] = blocks;
  }
  // A page has the header and footer of the section that starts it; one it doesn't have
  // itself, but the last section does, is written down as having nothing in it, which takes
  // no room, unlike an empty paragraph.
  // Many sections can have the same one. They share what it says: nothing edits it in place,
  // and it is never the last section's, which people type in.
  const shared = new Map<string | undefined, Block[] | undefined>();
  const sharedStory = (relId: string | undefined): Block[] | undefined => {
    if (!shared.has(relId)) shared.set(relId, story(relId));
    return shared.get(relId);
  };
  for (const { props, patch } of mapper.keptSections()) {
    const own = bands.get(props)!;
    for (const slot of BAND_CONTAINERS) {
      const relId = own.get(slot) ?? (/First|Even/.test(slot) ? own.get(defaultOf(slot)) : undefined);
      if (section[slot] ? relId === bands.get(null)!.get(slot) : own.get(slot) === undefined) continue;
      const blocks = sharedStory(relId);
      if (blocks || section[slot] || !watermarks.has(relId!) || (patch[defaultOf(slot)] ?? section[defaultOf(slot)])) patch[slot] = blocks ?? [];
    }
  }

  const watermark = documentWatermark([...mapper.keptSections().map((s) => s.props), null].map((props) => bands.get(props)!), watermarks, warnings);

  // Footnotes: map the bodies of the notes actually referenced (in document
  // order, so numbering matches). Each note's own rels resolve its media/links.
  const footnotePart = partNameByRelType(rels, "footnotes") ?? "word/footnotes.xml";
  const footnoteXml = textOf(archive, footnotePart, opts);
  const footnoteIR = footnoteXml !== undefined ? parseFootnotesXml(footnoteXml, footnotePart, warnings, ir.sdts, fields) : new Map();
  const footnotes: Record<string, Paragraph[]> = {};
  if (footnoteIR.size > 0) {
    const footRels = relsOf(archive, footnotePart);
    const footMedia = mediaFor(footRels);
    const footLink = linkResolverFor(footRels);
    for (const { docxId, noteId } of mapper.footnoteRefs()) {
      const bodyIR = footnoteIR.get(docxId);
      if (!bodyIR) {
        warnings.add("footnote-missing", "A footnote reference had no matching note body.");
        continue;
      }
      const noteBlocks = mapper.mapBlocks(bodyIR, footMedia, footLink);
      const paras = noteBlocks.filter((b): b is Paragraph => b.kind === "paragraph");
      if (paras.length < noteBlocks.length) {
        warnings.add("footnote-tables", "Tables inside footnotes were dropped (footnotes hold paragraphs only).");
      }
      if (paras.length > 0) footnotes[noteId] = paras;
    }
  }

  // Endnotes: same shape as footnotes, but laid out at the document end. Map the
  // bodies of the notes actually referenced (document order, so numbering matches).
  const endnotePart = partNameByRelType(rels, "endnotes") ?? "word/endnotes.xml";
  const endnoteXml = textOf(archive, endnotePart, opts);
  const endnoteIR = endnoteXml !== undefined ? parseEndnotesXml(endnoteXml, endnotePart, warnings, ir.sdts, fields) : new Map();
  // Walk the refs unconditionally so a document with w:endnoteReference markers
  // but no real note bodies (missing part, only pseudo-notes) still surfaces an
  // endnote-missing warning rather than silently dropping doc.endnotes. The note
  // part's rels/media are resolved lazily, only once a body is actually found.
  const endnotes: Record<string, Paragraph[]> = {};
  let endCtx: { media: MediaStore; link: LinkResolver } | undefined;
  for (const { docxId, noteId } of mapper.endnoteRefs()) {
    const bodyIR = endnoteIR.get(docxId);
    if (!bodyIR) {
      warnings.add("endnote-missing", "An endnote reference had no matching note body.");
      continue;
    }
    if (!endCtx) {
      const endRels = relsOf(archive, endnotePart);
      endCtx = { media: mediaFor(endRels), link: linkResolverFor(endRels) };
    }
    const noteBlocks = mapper.mapBlocks(bodyIR, endCtx.media, endCtx.link);
    const paras = noteBlocks.filter((b): b is Paragraph => b.kind === "paragraph");
    if (paras.length < noteBlocks.length) {
      warnings.add("endnote-tables", "Tables inside endnotes were dropped (endnotes hold paragraphs only).");
    }
    if (paras.length > 0) endnotes[noteId] = paras;
  }
  progress("map", 1);

  const doc: ImportResult["doc"] = { section, blocks };
  if (watermark) doc.watermark = watermark;
  // The first section that has a header counts, as when it is written: so it comes last here.
  const stories = [...mapper.keptSections().map(({ patch }) => effectiveSection(section, patch)), section].reverse();
  keepTableWidths(doc, stories.flatMap((s) => BAND_CONTAINERS.flatMap((slot) => (s[slot] ? [[s[slot], s] as const] : []))), mapper.asWideAsColumns);
  if (Object.keys(footnotes).length > 0) doc.footnotes = footnotes;
  if (Object.keys(endnotes).length > 0) doc.endnotes = endnotes;
  const sdts = mapSdts(ir.sdts);
  if (Object.keys(sdts).length > 0) doc.sdts = sdts;
  const lists = mapper.lists();
  if (Object.keys(lists).length > 0) doc.lists = lists;
  const bookmarks = mapper.bookmarks();
  if (Object.keys(bookmarks).length > 0) doc.bookmarks = bookmarks;
  // Style gallery: ALL defined paragraph/character styles (w:name labels) — so
  // authored-but-unapplied styles survive a round-trip (matches Word).
  const stylesheet = buildStylesheet(styles, doc.lists);
  if (stylesheet) doc.stylesheet = stylesheet;
  // All defined table styles → Document.tableStyles.
  const tableStyles = buildTableStyles(styles);
  if (tableStyles) doc.tableStyles = tableStyles;

  // TOC field: capture its instruction (for verbatim re-emit) and mark the
  // flattened entry paragraphs as live tocEntry (stripping their cached numbers)
  // so export round-trips them as a real, F9-refreshable field, not frozen text.
  // When the field has NO entries (e.g. a C# pipeline emitting an empty TOC field),
  // record the field's block (captured at map time, not by ordinal) so a headless
  // render can BUILD the entries in place. Lists of figures and further tables of
  // contents go to `doc.tocs`.
  const tocFields = mapper.tocFields();
  const toc = tocFields.find((t) => !parseTocInstruction(t.instruction).captions);
  const others = tocFields.filter((t) => t !== toc);
  const tocIds = new Map(others.flatMap((t, i) => t.blockIds.map((id) => [id, `toc${i + 1}`] as const)));
  if (others.length > 0) doc.tocs = Object.fromEntries(others.map((t, i) => [`toc${i + 1}`, { instruction: t.instruction }]));
  if (toc) doc.tocInstruction = toc.instruction;
  const pages = new Map(tocFields.length > 0 ? doc.blocks.flatMap((b) => (b.kind === "paragraph" ? [[b.id, TOC_ENTRY_NUMBER.exec(textOfRuns(b.runs))?.[1]] as const] : [])) : []);
  if (tocFields.length > 0) markImportedTocEntries(doc, undefined, tocIds);
  const marked = new Set<string>();
  for (const b of doc.blocks) if (b.kind === "paragraph" && b.style.tocEntry) marked.add(b.id);
  if (marked.size > 0) {
    const before = amountBefore(doc);
    for (const b of doc.blocks) if (b.kind === "paragraph" && marked.has(b.id)) b.style.carried = { ...b.style.carried, [READ_PAGE]: `${pages.get(b.id)} ${before.get(b.style.tocEntry!.targetId) ?? 0}` };
  }
  if (toc && !toc.blockIds.some((id) => marked.has(id))) doc.tocAnchorBlockId = toc.blockIds[0]!;
  const byId = new Map(others.length > 0 ? doc.blocks.map((b) => [b.id, b]) : []);
  for (const { blockIds } of others) {
    // One that had nothing to list says so in a paragraph that is in no way an entry.
    const first = byId.get(blockIds[0]!);
    if (first?.kind !== "paragraph" || blockIds.some((id) => marked.has(id))) continue;
    first.style.tocEntry = { targetId: "", level: 1, tocId: tocIds.get(first.id)! };
  }

  // Custom (non-built-in) fields captured during the body walk — their result
  // blocks already carry the matching fieldId (see mapToModel).
  if (Object.keys(fields).length > 0) doc.fields = fields;
  markRegions(doc);
  if (Object.keys(sources.sources).length > 0) doc.sources = sources.sources;
  if (sources.settings) doc.citationSettings = sources.settings;
  settleReferences(doc);
  if (tocFields.length > 0) rememberListed({ ...doc }); // a copy, because the references of a document are worked out once

  // Document-level settings.xml bits: a non-default tab interval honored at layout,
  // and compat triples round-tripped verbatim.
  if (settings.defaultTabStopPx !== undefined) doc.defaultTabStopPx = settings.defaultTabStopPx;
  if (settings.compatSettings) doc.compatSettings = settings.compatSettings;
  if (settings.sumParagraphSpacing) doc.sumParagraphSpacing = true;
  if (settings.docId) doc.docId = settings.docId;
  if (settings.wordGoal !== undefined) doc.wordGoal = settings.wordGoal;
  if (settings.carried) doc.carried = settings.carried;
  partReader.dropped = false; // a drawing's warning is given where it stands
  const parts = readParts(archive, sources.others, partReader);
  if (parts.length > 0) doc.parts = parts;
  if (settings.sourceOrder || settings.sources) {
    // With no source yet the style is in the list that is carried.
    const cites = doc.citationSettings ?? carriedSources(parts, new Map()).settings;
    doc.citationSettings = { ...(cites ?? { style: DEFAULT_CITATION_STYLE }), ...(settings.sourceOrder ? { order: settings.sourceOrder } : {}) };
  }
  // Locks of ours go with the style, whichever it is now.
  if (settings.sources?.includes("locked")) {
    for (const def of Object.values(doc.fields ?? {})) delete def.locked;
    for (const list of listsOfSources(doc.blocks)) delete (list.data as BibliographyData).locked;
  }
  if (settings.sources?.includes("uk") && doc.citationSettings?.style === "dstu" && /^en\b/i.test(documentLanguage(doc) ?? "")) doc.citationSettings = { ...doc.citationSettings, language: "uk" };
  if (partReader.dropped) warnings.add("parts-dropped", "Some of the document's properties or custom XML could not be kept, because they are too large or refer to something that is missing.");

  return {
    doc,
    warnings: warnings.list,
    mediaUrls: mediaStores.flatMap((s) => s.urls()),
    media: mediaRecords,
  };
}

/** A paragraph with a part of a field of blocks is one of those blocks. */
function markRegions(doc: Document): void {
  if (!Object.values(doc.fields ?? {}).some((f) => f.kind === "custom")) return;
  for (const p of paragraphsOf(doc)) {
    const id = p.runs.find((r) => r.style.fieldId !== undefined && doc.fields?.[r.style.fieldId]?.kind === "custom")?.style.fieldId;
    if (id !== undefined) p.fieldId = id;
  }
}

/** Cross-references as Word leaves them. It doesn't look at them before it is asked to
 *  update: one whose target is gone keeps its text, and so it does here. And a bookmark
 *  around all of a heading or caption means what is there, also when that grows. */
function settleReferences(doc: Document): void {
  for (const f of Object.values(doc.fields ?? {})) {
    if (f.spec && "bookmark" in f.spec && !doc.bookmarks?.[f.spec.bookmark]) delete f.spec;
  }
  const paragraphs = new Map(paragraphsOf(doc).map((p) => [p.id, p]));
  for (const [name, range] of Object.entries(doc.bookmarks ?? {})) {
    const p = paragraphs.get(range.start.blockId);
    if (!p || !/^_Ref\d+$/.test(name) || range.start.offset > 0 || range.end.blockId !== p.id || range.end.offset < textOfRuns(p.runs).length) continue;
    // A caption that is nothing but its number: that is what the bookmark is for.
    const last = p.runs[p.runs.length - 1]!.style.fieldId;
    if (range.end.offset > 0 && (last === undefined || doc.fields?.[last]?.spec?.type !== "SEQ")) range.whole = true;
  }
}

/** A part as it is to be read. */
const textOf = (archive: Archive, name: string, opts: RunImportOpts | undefined): string | undefined => {
  const stored = archive.text(name);
  return stored === undefined ? undefined : (opts?.rewrite?.(name, stored) ?? stored);
};

function mapStory(
  archive: Archive,
  opts: RunImportOpts | undefined,
  documentRels: Relationships,
  relId: string | undefined,
  mapper: Mapper,
  mediaFor: (rels: Relationships) => MediaStore,
  warnings: WarningSink,
  sdts: Record<string, IRSdtProps>,
  fields: Record<string, FieldDef>,
  section: SectionProps,
  watermarks: Watermark[],
): Block[] | undefined {
  if (!relId) return undefined;
  const rel = documentRels.get(relId);
  const xml = rel && !rel.external ? textOf(archive, rel.target, opts) : undefined;
  if (rel === undefined || xml === undefined) {
    warnings.add("header-missing", "A referenced header/footer part was missing from the archive.");
    return undefined;
  }
  const partRels = relsOf(archive, rel.target);
  const found: IRWatermark[] = [];
  const ir = parseHeaderFooterXml(xml, rel.target, warnings, sdts, found, fields);
  const media = mediaFor(partRels);
  const blocks = mapper.mapBlocks(ir, media, linkResolverFor(partRels));
  for (const w of found) {
    const mapped = mapWatermark(w, section, media);
    if (mapped) watermarks.push(mapped);
  }
  return blocks.length > 0 ? blocks : undefined;
}

const defaultOf = (slot: BandContainer): BandContainer => slot.replace(/First|Even/, "") as BandContainer;

const emuToPx = (emu: number): number => Math.round((emu / 9525) * 100) / 100;

function mapWatermark(w: IRWatermark, section: SectionProps, media: MediaStore): Watermark | undefined {
  const [widthPx, heightPx] = [emuToPx(w.widthEmu), emuToPx(w.heightEmu)];
  if (w.kind === "picture") {
    const src = media.resolve(w.relId);
    return src ? { kind: "picture", src, widthPx, heightPx, ...(w.washout ? { washout: true } : {}) } : undefined;
  }
  const out: TextWatermark = {
    kind: "text",
    text: w.text,
    fontFamily: w.fontFamily ?? "Calibri",
    color: w.color ?? "#c0c0c0",
    ...(w.bold ? { bold: true } : {}),
    ...(w.italic ? { italic: true } : {}),
    // Word writes 1pt for a text that is as large as fits.
    ...(w.fontSizeEmu && w.fontSizeEmu > 12700 ? { fontSizePx: emuToPx(w.fontSizeEmu) } : {}),
    ...(w.rotated ? { diagonal: true } : {}),
    ...(w.opacity < 1 ? { semitransparent: true } : {}),
  };
  const usual = watermarkSize(out, section);
  const near = (a: number, b: number): boolean => Math.abs(a - b) <= 0.04 * b;
  return !widthPx || !heightPx || (near(widthPx, usual.width) && near(heightPx, usual.height)) ? out : { ...out, widthPx, heightPx };
}

/** The document's watermark, from those of its headers (`sections`: the header parts of each
 *  section). */
function documentWatermark(sections: Map<BandContainer, string>[], found: Map<string, Watermark>, warnings: WarningSink): Watermark | undefined {
  const of = (slots: Map<BandContainer, string>, slot: BandContainer): Watermark | undefined => found.get(slots.get(slot) ?? "");
  const all = [...sections].reverse().flatMap((s) => (["header", "headerEven", "headerFirst"] as const).map((slot) => of(s, slot)));
  const watermark = all.find((w) => w);
  if (!watermark) return undefined;
  if (sections.some((s) => !of(s, "header"))) {
    warnings.add("watermark-everywhere", "A watermark that was on some pages only is shown on every page.");
  }
  const first = sections.filter((s) => s.has("headerFirst"));
  return first.length > 0 && first.every((s) => !of(s, "headerFirst")) ? { ...watermark, notOnFirst: true } : watermark;
}

/** In place of a part: the pages of this slot have no header or footer. */
const NO_PART = "";

/** Every section's header and footer parts by slot, keyed by the props of the paragraph that
 *  ends it (null: the last one). A reference that is left out is the one of the section
 *  before. First applies only with w:titlePg; even only with settings evenAndOdd — matching
 *  when Word actually renders them. When one applies and the file has none, Word shows nothing. */
function inheritedBands(blocks: IRBlock[], last: SectionBands | null, evenAndOdd: boolean): Map<IRParaProps | null, Map<BandContainer, string>> {
  const out = new Map<IRParaProps | null, Map<BandContainer, string>>();
  let header: BandRefs = {};
  let footer: BandRefs = {};
  const add = (key: IRParaProps | null, own: SectionBands): void => {
    header = { ...header, ...own.headerRefs };
    footer = { ...footer, ...own.footerRefs };
    const slots = new Map<BandContainer, string>();
    for (const [kind, refs] of [["header", header], ["footer", footer]] as const) {
      if (refs.default) slots.set(kind, refs.default);
      if (own.titlePg && refs.first !== refs.default) slots.set(`${kind}First`, refs.first ?? NO_PART);
      if (evenAndOdd && refs.even !== refs.default) slots.set(`${kind}Even`, refs.even ?? NO_PART);
    }
    out.set(key, slots);
  };
  for (const b of blocks) if (b.kind === "paragraph" && b.props.sectionBreak) add(b.props, b.props.sectionBands ?? {});
  add(null, last ?? {});
  return out;
}

interface ParsedSettings {
  /** What the model doesn't know (see carry.ts). */
  carried?: Carried;
  /** w:evenAndOddHeaders — even-page bands only apply when on. (Our own files had another
   *  name for it once.) */
  evenAndOdd: boolean;
  /** w:defaultTabStop (twips) → px — the layout's tab interval past the last stop. */
  defaultTabStopPx?: number;
  /** w:compat/w:compatSetting triples, round-tripped verbatim. */
  compatSettings?: { name: string; uri: string; val: string }[];
  /** w:compat/w:doNotUseHTMLParagraphAutoSpacing. */
  sumParagraphSpacing?: boolean;
  /** w:compat/w:splitPgBreakAndParaMark. */
  splitPageBreakAndMark?: boolean;
  /** The document's persistent id: w15:docId, or w14:docId. */
  docId?: string;
  /** Our own document variable, for `Document.wordGoal`. */
  wordGoal?: number;
  /** Another, for `order` of `Document.citationSettings`. */
  sourceOrder?: "alphabet";
  /** Another, see SOURCES_VAR. */
  sources?: string[];
  /** Another, see VERTICAL_ROOM_VAR. */
  verticalRoom?: string;
}

/** Decode the document-level settings.xml bits the model cares about. */
function parseSettings(settingsXml: string): ParsedSettings {
  const root = rootEl(parseXml(settingsXml, "settings.xml"), "w:settings");
  if (!root) return { evenAndOdd: false };
  const out: ParsedSettings = { evenAndOdd: !!onOff(el(root, "w:evenAndOddHeaders") ?? el(root, "w:evenAndOddHeadersAndFooters")) };
  const vars = el(root, "w:docVars");
  const [goal, room, order, sources] = [WORD_GOAL_VAR, VERTICAL_ROOM_VAR, SOURCE_ORDER_VAR, SOURCES_VAR].map((name) => vars && els(vars, "w:docVar").find((v) => attr(v, "w:name") === name));
  if (vars && (goal || room || order || sources)) {
    const words = numAttr(goal, "w:val");
    if (words !== undefined && words > 0) out.wordGoal = Math.round(words);
    if (room) out.verticalRoom = attr(room, "w:val") ?? "";
    if (order && attr(order, "w:val") === "alphabet") out.sourceOrder = "alphabet";
    if (sources) out.sources = (attr(sources, "w:val") ?? "").split(" ");
    vars.children = vars.children.filter((c) => c !== goal && c !== room && c !== order && c !== sources); // the rest is carried
    if (vars.children.length === 0) root.children = root.children.filter((c) => c !== vars);
  }
  const twips = numAttr(el(root, "w:defaultTabStop"), "w:val");
  // Word's own default is 720 twips; only carry an explicit, non-default value so a
  // plain document keeps the engine's fallback constant (no needless model field).
  if (twips !== undefined && twips > 0 && twips !== 720) out.defaultTabStopPx = round2(twipsToPx(twips));
  const compat = el(root, "w:compat");
  if (compat) {
    const settings = els(compat, "w:compatSetting")
      .map((c) => ({ name: attr(c, "w:name") ?? "", uri: attr(c, "w:uri") ?? "", val: attr(c, "w:val") ?? "" }))
      .filter((c) => c.name !== "");
    if (settings.length > 0) out.compatSettings = settings;
    if (onOff(el(compat, "w:doNotUseHTMLParagraphAutoSpacing"))) out.sumParagraphSpacing = true;
    if (onOff(el(compat, "w:splitPgBreakAndParaMark"))) out.splitPageBreakAndMark = true;
  }
  const carried = carrySettings(root);
  if (carried) out.carried = carried;
  // Word keeps it across edits: a GUID in w15:docId (Office 2013+), 8 hex digits in w14:docId.
  const docId15 = el(root, "w15:docId");
  const docId14 = el(root, "w14:docId");
  const docId = (docId15 && attr(docId15, "w15:val")) ?? (docId14 && attr(docId14, "w14:val"));
  if (docId) out.docId = docId;
  return out;
}

function relsOf(archive: Archive, partName: string): Relationships {
  const relsXml = archive.text(relsPartFor(partName));
  return relsXml !== undefined ? parseRelationships(relsXml, partName) : new Map();
}

/** Hyperlink r:id → URL. External rels carry the raw URL as target. */
function linkResolverFor(rels: Relationships): LinkResolver {
  return (relId) => {
    const rel = rels.get(relId);
    return rel?.external ? rel.target : undefined;
  };
}

function partByRelType(archive: Archive, rels: Relationships, kind: string): string | undefined {
  const rel = findByType(rels, kind);
  return rel && !rel.external ? archive.text(rel.target) : undefined;
}

/** Part NAME for a relationship type (footnotes need their rels resolved separately). */
function partNameByRelType(rels: Relationships, kind: string): string | undefined {
  const rel = findByType(rels, kind);
  return rel && !rel.external ? rel.target : undefined;
}
