// Document model -> .docx (OOXML zip). The inverse of the importer; pure and
// DOM-free, so it runs in the worker and on Node. Image bytes are supplied by the
// caller (blob: URLs resolve only on the main thread).

import { fontSchemeId } from "../../import/docx/theme";
import { BODY } from "../../import/docx/verticalRoom";
import { strFromU8, strToU8, zipSync, type Zippable } from "fflate";
import { deriveCitations, fullPageToken, hasOwnLocks, lockedForWord, isCaptionStyle, partMarks, resolveReferences, soundDocument, textOfRuns, withPageNumbers, type Block, type Document, type StruckText, noteFromFile, actsOnOpening, parseFieldInstruction, bodyParagraphs, isCounted, noteRefsIn, withOneReference } from "@cw/shared";
import type { ExportResult, ImageBytes } from "../types";
import { WarningSink } from "../warnings";
import { soundWatermark, watermarkSize } from "../../layout/watermark";
import { watermarkRunXml } from "./watermarkXml";
import { OwnLook } from "./ownLook";
import { buildDocumentXml, type AddBandPart, type ExportBookmarkMark, type PartCtx, type VerticalRoom } from "./documentXml";
import { contentTypesXml, CT } from "./contentTypes";
import { footnotesXml } from "./footnotesXml";
import { endnotesXml } from "./endnotesXml";
import { noteNumbers } from "./noteNumber";
import { headerFooterXml } from "./headerFooterXml";
import { MediaManager } from "./mediaPack";
import { numberingXml } from "./numberingXml";
import { REL, RelManager, relsXml } from "./relationships";
import { settingsXml } from "./settingsXml";
import { partsWithSources } from "./sourcesXml";
import { stylesKern, stylesXml } from "./stylesXml";
import { OWN_PARTS, PartWriter } from "./carry";
import { setAutoIgnored } from "./styleProps";
import { pagesInWord } from "./wordPages";
import { isTocBookmark, tocBookmarkNames } from "./tocBookmarks";
import { bodyRoom, eachTable, hasOwnWidth, textWidth } from "../../import/docx/tableWidth";

/** See SOURCES_VAR. Where somebody else locked a field, its lock can't be told from ours later, so all stay. */
function saidOfSources(doc: Document): string {
  const { style, language } = deriveCitations(doc);
  return [...(hasOwnLocks(doc) ? [] : ["locked"]), ...(style === "dstu" && !/^en\b/i.test(language ?? "") ? ["uk"] : [])].join(" ");
}

export function writeDocx(
  model: Document,
  images: ImageBytes = {},
  tocPages?: Map<string, string>,
  /** How wide the column is that a table stands in, where columns differ. In px, by its id. */
  columnOfTable?: ReadonlyMap<string, number>,
  /** The room that vertical text has, by the id of the table. */
  verticalRoom?: ReadonlyMap<string, VerticalRoom>,
  /** What is suggested to go: what refers to it leaves it out, as Word does. */
  struck?: StruckText,
  /** Everything says all of its look, whatever its style says (see ownLook.ts). */
  wholeLook = false,
): ExportResult {
  // What captions, cross-references and lists read now becomes the result of their fields.
  const pageOf = pagesInWord(soundDocument(model), tocPages);
  let doc = withPageNumbers(withOneReference(resolveReferences(partMarks(model), struck).doc), pageOf);
  setAutoIgnored(doc.sumParagraphSpacing === true);
  const warnings = new WarningSink();
  const parts: Record<string, string | Uint8Array> = {};
  const overrides: [string, string][] = [["/word/document.xml", CT.document]];

  let idCounter = 1;
  const nextId = (): number => idCounter++;

  // Word-valid integer numIds for every list, shared between document & numbering.
  const listIdMap = new Map<string, number>();
  let nextNumId = 1;
  for (const listId of Object.keys(doc.lists ?? {})) listIdMap.set(listId, nextNumId++);

  // blockId -> bookmark start/end markers. Keyed by block id, so band (header/
  // footer) blocks resolve when the same map is handed to the band parts. A
  // shared integer id pairs each start with its end.
  const bookmarksByBlock = new Map<string, ExportBookmarkMark[]>();
  let bmId = 0;
  const pushMark = (blockId: string, mark: ExportBookmarkMark): void => {
    const list = bookmarksByBlock.get(blockId) ?? [];
    list.push(mark);
    bookmarksByBlock.set(blockId, list);
  };

  // TOC export: each entry's PAGEREF needs a bookmark on its target heading. Reuse
  // an existing _Toc one (Word deletes what entries point to, so no other) or synthesize
  // a point bookmark — but only for headings that actually exist (dangling entries skip).
  const paraIds = new Map<string, number>(); // and how long they are
  const collectIds = (blocks: Block[]): void => {
    for (const b of blocks) {
      if (b.kind === "paragraph") paraIds.set(b.id, textOfRuns(b.runs).length);
      else if (b.kind === "table") for (const r of b.rows) for (const c of r.cells) collectIds(c.blocks);
    }
  };
  collectIds(doc.blocks);
  const orderOf = new Map([...paraIds.keys()].map((id, i) => [id, i]));
  const bmNameByBlock = new Map<string, string>();
  for (const [name, range] of Object.entries(doc.bookmarks ?? {})) {
    let start = range.whole ? { ...range.start, offset: 0 } : range.start;
    let end = range.whole ? { ...range.start, offset: paraIds.get(range.start.blockId) ?? 0 } : range.end;
    const [from, to] = [orderOf.get(start.blockId), orderOf.get(end.blockId)];
    // Word has no use for half a bookmark. One turned around, as by moving paragraphs, is turned back.
    if ((from === undefined) !== (to === undefined)) continue;
    if (start.blockId === end.blockId ? start.offset > end.offset : from! > to!) [start, end] = [end, start];
    const id = bmId++;
    const point = start.blockId === end.blockId && start.offset === end.offset;
    pushMark(start.blockId, { id, name, kind: "start", offset: start.offset });
    pushMark(end.blockId, { id, kind: "end", offset: end.offset, point });
    if (!bmNameByBlock.has(start.blockId) && isTocBookmark(name)) bmNameByBlock.set(start.blockId, name);
  }
  const targets = new Set(paraIds.keys());
  const entries: string[] = []; // what they lead to
  const collectBoxes = (blocks: Block[]): void => {
    for (const b of blocks) {
      if (b.kind === "paragraph" && b.style.tocEntry) entries.push(b.style.tocEntry.targetId);
      else if (b.kind === "shape") for (const p of b.text?.blocks ?? []) targets.add(p.id);
      else if (b.kind === "table") for (const r of b.rows) for (const c of r.cells) collectBoxes(c.blocks);
    }
  };
  collectBoxes(doc.blocks);
  const freshTocBookmark = tocBookmarkNames(Object.keys(doc.bookmarks ?? {}));
  const ensureTocBookmark = (blockId: string): string | undefined => {
    if (!targets.has(blockId)) return undefined; // dangling target
    const existing = bmNameByBlock.get(blockId);
    if (existing) return existing;
    const name = freshTocBookmark();
    bmNameByBlock.set(blockId, name);
    const id = bmId++;
    pushMark(blockId, { id, name, kind: "start", offset: 0 });
    pushMark(blockId, { id, kind: "end", offset: 0, point: true });
    return name;
  };
  // Now, as a list can come after what it lists, which is written by then.
  for (const targetId of entries) ensureTocBookmark(targetId);
  doc = withOwnTargets(doc, ensureTocBookmark);

  const acting = Object.values(doc.fields ?? {}).filter((def) => actsOnOpening(def?.instruction));
  for (const { instruction } of acting) warnings.warn("field-as-text", parseFieldInstruction(instruction).name);
  const fields = acting.length > 0 ? Object.fromEntries(Object.entries(doc.fields!).filter(([, def]) => !acting.includes(def))) : doc.fields;
  const isToc = (instr: string | undefined): boolean => typeof instr === "string" && parseFieldInstruction(instr).name === "TOC";
  const tocInstruction = isToc(doc.tocInstruction) ? doc.tocInstruction : undefined;

  const sdts = doc.sdts ?? {};
  const bodyRels = new RelManager();
  // Pictures of the body, of each header, and those that came with a chart share one folder.
  const placed = new Set<string>();
  const place = (path: (n: number) => string): string => {
    for (let n = 1; ; n++) {
      const name = `word/${path(n)}`;
      if (name in parts || placed.has(name)) continue;
      placed.add(name);
      return path(n);
    }
  };
  const bodyMedia = new MediaManager(images, place);
  const carriedParts = new PartWriter(parts, overrides, (path) => OWN_PARTS.has(path) || placed.has(path));
  // Shared across body + all header/footer parts — paraIds/drawing ids are unique per document.
  const seenParaIds = new Set<string>();
  const seenDrawingIds = new Set<string>();
  const rooms: string[] = [];
  const citing = { doc, derived: deriveCitations(doc) };
  const evenAndOdd = sectionsHaveEvenBands(doc);
  const endnoteIds = Object.keys(doc.endnotes ?? {});
  const said = doc.compatSettings?.find((c) => c.name === "compatibilityMode")?.val;
  const mode = { value: Number(said ?? 12), said: said !== undefined };
  const kerned = stylesKern(doc.stylesheet);
  const themeXml = doc.parts?.find((part) => /(^|\/)theme\d*\.xml$/.test(part.path))?.text;
  const theme = themeXml === undefined ? undefined : fontSchemeId(themeXml);
  const room = bodyRoom(doc);
  const emptyToc = tocInstruction !== undefined && !doc.blocks.some((b) => b.kind === "paragraph" && b.style.tocEntry && b.style.tocEntry.tocId === undefined)
    ? doc.blocks.find((b) => b.kind === "paragraph" && b.id === doc.tocAnchorBlockId)
    : undefined;
  const bodyCtx: PartCtx = {
    rels: bodyRels,
    media: bodyMedia,
    warn: (c, d) => warnings.warn(c, d),
    sdts,
    nextId,
    bookmarksByBlock,
    listIdMap,
    seenParaIds,
    seenDrawingIds,
    pageOf,
    ...(emptyToc ? { emptyToc } : {}),
    ...(tocInstruction ? { tocInstruction } : {}),
    ...(doc.tocs ? { tocs: Object.fromEntries(Object.entries(doc.tocs).filter(([, t]) => isToc(t?.instruction))) } : {}),
    captionStyles: new Set(doc.stylesheet?.styles.filter((s) => isCaptionStyle(doc, s.id)).map((s) => s.id)),
    ...(fields ? { fields } : {}),
    citing,
    ensureTocBookmark,
    noteIds: noteNumbers(doc.footnotes, doc.endnotes),
    ownMarks: new Set((["footnoteRef", "endnoteRef"] as const).flatMap((key) => noteRefsIn(bodyParagraphs(doc), key).filter((r) => !isCounted(r)).map((r) => r.id))),
    parts: carriedParts,
    mode,
    kerned,
    ...(theme !== undefined ? { theme } : {}),
    tableStyles: doc.tableStyles,
    tableRoom: tableRoom(doc.blocks, (i) => (columnOfTable?.get(doc.blocks[i]!.id) ?? 0) * 15 || room(i)),
    ...(verticalRoom ? { verticalRoom } : {}),
    tables: { part: BODY, count: 0, rooms },
    evenAndOdd,
    ownEndnotes: endnoteIds.length > 0 && !endnoteIds.some(noteFromFile),
    ...(doc.watermark ? { watermark: { even: evenAndOdd, notOnFirst: !!doc.watermark.notOnFirst } } : {}),
  };

  // In a header or footer page numbers are written by their tokens, unless those don't say all.
  const bandFields = fields && Object.fromEntries(Object.entries(fields).filter(([, def]) => (def?.spec?.type !== "PAGE" && def?.spec?.type !== "NUMPAGES") || fullPageToken("{page}{pages}", def.spec) !== "{page}{pages}"));

  // Header/footer part factory — each band part gets its own rels + media.
  // Sections that have the same story, but for the ids of its blocks, refer to one part.
  let bandCounter = 0;
  const imageTypes = new Map<string, string>();
  const bandIds = new Map<string, string>();
  const saidBy = new WeakMap<Block[], string>();
  const mark = doc.watermark && soundWatermark(doc.watermark);
  const addBand: AddBandPart = (blocks, kind, section, watermarked) => {
    const says = saidBy.get(blocks) ?? JSON.stringify(blocks, (k, v: unknown) => (k === "revision" || (k === "id" && !bookmarksByBlock.has(v as string)) ? undefined : v));
    saidBy.set(blocks, says);
    const size = watermarked && mark?.kind === "text" ? JSON.stringify(watermarkSize(mark, section)) : watermarked;
    // A table is as wide as the page of its section lets it be, unless its file has said how wide.
    const width = blocks.some((b) => b.kind === "table" && !hasOwnWidth(b)) ? Math.round(textWidth(section)) : "";
    const key = `${kind} ${size} ${width} ${says}`;
    const id = bandIds.get(key) ?? newBand(blocks, kind, section, watermarked);
    bandIds.set(key, id);
    return id;
  };
  /** The links and pictures of a part besides the body. */
  const writeReferences = (file: string, rels: RelManager, media: MediaManager): void => {
    if (!rels.isEmpty()) parts[`word/_rels/${file}.rels`] = relsXml(rels.list());
    for (const [path, bytes] of media.parts()) parts[`word/${path}`] = bytes;
    for (const [ext, type] of media.extensions()) imageTypes.set(ext, type);
  };
  const newBand: AddBandPart = (blocks, kind, section, watermarked) => {
    const idx = ++bandCounter;
    const file = `${kind}${idx}.xml`;
    const bandRels = new RelManager();
    const bandMedia = new MediaManager(images, place);
    const bandCtx: PartCtx = {
      rels: bandRels,
      media: bandMedia,
      warn: (c, d) => warnings.warn(c, d),
      sdts,
      nextId,
      bookmarksByBlock, // same map — band block ids resolve here, so band bookmarks export
      listIdMap,
      seenParaIds, // same set — paraIds are unique across body + bands
      seenDrawingIds, // same set — drawing ids are unique across body + bands
      parts: carriedParts,
      ...(bandFields ? { fields: bandFields } : {}),
      mode,
      kerned,
      ...(theme !== undefined ? { theme } : {}),
      tableStyles: doc.tableStyles,
      tableRoom: tableRoom(blocks, () => textWidth(section)),
      ...(verticalRoom ? { verticalRoom } : {}),
      tables: { part: file.replace(".xml", ""), count: 0, rooms },
      fieldTokens: true, // {page}/{pages} -> live PAGE/NUMPAGES fields in bands
      citing,
    };
    let watermark: string | undefined;
    if (watermarked && mark) {
      const target = mark.kind === "picture" ? bandMedia.resolve(mark.src) : null;
      if (mark.kind === "picture" && !target) warnings.warn("image-unresolved", mark.src);
      else watermark = watermarkRunXml(mark, section, idx, target ? bandRels.add(REL.image, target) : undefined);
    }
    parts[`word/${file}`] = headerFooterXml(blocks, kind, bandCtx, watermark);
    overrides.push([`/word/${file}`, kind === "header" ? CT.header : CT.footer]);
    writeReferences(file, bandRels, bandMedia);
    return bodyRels.add(kind === "header" ? REL.header : REL.footer, file);
  };

  // Body — also resolves mid-document section bands (writes their parts too).
  parts["word/document.xml"] = buildDocumentXml(doc.blocks, doc.section, bodyCtx, addBand);

  // styles.xml — paragraph/character styles plus table styles. Also without any, for the defaults.
  parts["word/styles.xml"] = stylesXml(doc.stylesheet, doc.tableStyles, doc.lists, listIdMap);
  overrides.push(["/word/styles.xml", CT.styles]);
  bodyRels.add(REL.styles, "styles.xml");

  // numbering.xml
  if (doc.lists && Object.keys(doc.lists).length > 0) {
    parts["word/numbering.xml"] = numberingXml(doc.lists, listIdMap, doc.stylesheet);
    overrides.push(["/word/numbering.xml", CT.numbering]);
    bodyRels.add(REL.numbering, "numbering.xml");
  }

  // footnotes.xml and endnotes.xml
  for (const [kind, notesXml] of [["footnotes", footnotesXml], ["endnotes", endnotesXml]] as const) {
    const notes = doc[kind];
    if (!notes || Object.keys(notes).length === 0) continue;
    const [rels, media] = [new RelManager(), new MediaManager(images, place)];
    parts[`word/${kind}.xml`] = notesXml(notes, { ...bodyCtx, rels, media });
    writeReferences(`${kind}.xml`, rels, media);
    overrides.push([`/word/${kind}.xml`, CT[kind]]);
    bodyRels.add(REL[kind], `${kind}.xml`);
  }

  // settings.xml (always — carries the even/odd flag, background-display flag, a
  // non-default tab interval, and any round-tripped compat settings).
  parts["word/settings.xml"] = settingsXml({
    evenAndOdd,
    displayBackgroundShape: doc.section.pageColorHex !== undefined,
    ...(doc.defaultTabStopPx !== undefined ? { defaultTabStopPx: doc.defaultTabStopPx } : {}),
    ...(doc.compatSettings ? { compatSettings: doc.compatSettings } : {}),
    ...(doc.sumParagraphSpacing ? { sumParagraphSpacing: true } : {}),
    ...(doc.docId ? { docId: doc.docId } : {}),
    ...(doc.wordGoal !== undefined ? { wordGoal: doc.wordGoal } : {}),
    ...(doc.citationSettings?.order ? { sourceOrder: doc.citationSettings.order } : {}),
    ...(lockedForWord(doc.citationSettings) ? { sources: saidOfSources(doc) } : {}),
    verticalRoom: rooms,
    ...(doc.carried ? { carried: doc.carried } : {}),
  });
  overrides.push(["/word/settings.xml", CT.settings]);
  bodyRels.add(REL.settings, "settings.xml");

  // What the document had besides: its properties and the panes of add-ins belong to the
  // package, the rest to it.
  const packageRels = new RelManager();
  packageRels.add(REL.officeDocument, "word/document.xml");
  for (const part of partsWithSources(doc)) {
    const path = carriedParts.add(part);
    if (path) (path.startsWith("docProps/") || /\/webextensiontaskpanes$/.test(part.relType) ? packageRels : bodyRels).add(part.relType, `/${path}`);
    else warnings.warn("part-dropped", part.path);
  }

  // Body media + rels (after all rels are registered).
  for (const [path, bytes] of bodyMedia.parts()) parts[`word/${path}`] = bytes;
  parts["word/_rels/document.xml.rels"] = relsXml(bodyRels.list());

  // Package-level parts.
  parts["[Content_Types].xml"] = contentTypesXml(overrides, [...new Map([...bodyMedia.extensions(), ...imageTypes])]);
  parts["_rels/.rels"] = relsXml(packageRels.list());

  if (!wholeLook) leaveOutStyled(parts);

  const zippable: Zippable = {};
  for (const [name, content] of Object.entries(parts)) {
    const data = typeof content === "string" ? strToU8(content) : content;
    // Media bytes (JPEG/PNG/…) are already entropy-coded — deflating them burns
    // CPU for ~0% size gain (Word stores media essentially uncompressed too).
    // Store them at level 0; the XML parts (the compressible bulk) keep the
    // default compression.
    zippable[name] = name.startsWith("word/media/") ? [data, { level: 0 }] : data;
  }
  const bytes = zipSync(zippable);
  return { bytes, warnings: warnings.list() };
}

/** Takes out of the parts with text what the styles say anyway. */
export function leaveOutStyled(parts: Record<string, string | Uint8Array>): void {
  const text = (name: string): string => (typeof parts[name] === "string" ? parts[name] : strFromU8(parts[name]!));
  const theme = Object.keys(parts).find((name) => /(^|\/)theme\d*\.xml$/.test(name));
  const look = new OwnLook(text("word/styles.xml"), theme && text(theme), text("word/document.xml").includes("<w:background "));
  for (const name of Object.keys(parts)) if (/^word\/(?:document|header\d+|footer\d+|footnotes|endnotes)\.xml$/.test(name)) parts[name] = look.apply(text(name));
}

/** What stands in the field of a table of contents or list as it was read, such as an entry with no page number,
 *  points to bookmarks by their names: a link, or a page number of the form 2-12. Word deletes those too. */
function withOwnTargets(doc: Document, bookmarkOf: (blockId: string) => string | undefined): Document {
  const listed = doc.blocks.some((b) => b.kind === "paragraph" && b.style.tocEntry && b.style.tocEntry.tocId === undefined);
  const fields: NonNullable<Document["fields"]> = {};
  /** The bookmark to use for the one of this name. One in a header stays, and one that is gone means the entry's target. */
  const own = (name: string, targetId: string | undefined): string | undefined => {
    const at = doc.bookmarks?.[name]?.start.blockId ?? targetId;
    const now = at ? bookmarkOf(at) : undefined;
    return now === name ? undefined : now;
  };
  const copies = new Map<string, string>();
  const copyOf = (id: string): string => {
    let copy = copies.get(id);
    for (let n = 1; copy === undefined; n++) {
      const name = `${id}:listed${n}`;
      if (!doc.fields?.[name]) copies.set(id, (copy = name));
    }
    return copy;
  };
  const blocks = doc.blocks.map((b): Block => {
    if (b.kind !== "paragraph" || !(b.style.tocEntry || (!listed && b.id === doc.tocAnchorBlockId))) return b;
    const targetId = b.style.tocEntry?.targetId;
    return { ...b, runs: b.runs.map((run) => {
      let r = run;
      const def = r.style.fieldId !== undefined ? doc.fields?.[r.style.fieldId] : undefined;
      if (def?.name === "PAGEREF") {
        const name = own(parseFieldInstruction(def.instruction).args[0] ?? "", targetId);
        // As a field of its own: a copy of it elsewhere stays as it is.
        if (name) {
          const id = copyOf(def.id);
          r = { ...r, style: { ...r.style, fieldId: id } };
          fields[id] = {
            ...def, id, instruction: def.instruction.replace(/(\bPAGEREF\s+)("[^"]*"|\S+)/i, (_, start: string) => start + name),
            ...(def.spec?.type === "PAGEREF" ? { spec: { ...def.spec, bookmark: name } } : {}),
          };
        }
      }
      const name = r.style.link?.startsWith("#") ? own(r.style.link.slice(1), targetId) : undefined;
      return name ? { ...r, style: { ...r.style, link: `#${name}` } } : r;
    }) };
  });
  return { ...doc, blocks, ...(doc.fields ? { fields: { ...doc.fields, ...fields } } : {}) };
}

function tableRoom(blocks: Block[], room: (index: number) => number): Map<string, number> {
  const out = new Map<string, number>();
  eachTable(blocks, room, (t, twips) => out.set(t.id, twips));
  return out;
}

function sectionsHaveEvenBands(doc: Document): boolean {
  const s = doc.section;
  if (s.headerEven || s.footerEven) return true;
  for (const b of doc.blocks) {
    if (b.kind === "paragraph" && b.style.sectionBreak) {
      const p = b.style.sectionBreak.props;
      if (p.headerEven || p.footerEven) return true;
    }
  }
  return false;
}
